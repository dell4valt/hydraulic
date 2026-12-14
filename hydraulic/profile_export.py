"""Масштабные чертежи профилей. Координаты модели DXF — миллиметры бумаги."""

from dataclasses import dataclass, replace
from functools import lru_cache
from io import BytesIO, StringIO
from itertools import groupby
from math import ceil, isfinite
from pathlib import Path as FilePath

import ezdxf
import numpy as np
from ezdxf.enums import MTextEntityAlignment, TextEntityAlignment
from ezdxf.tools.text import MTextEditor
from ezdxf.fonts import fonts
from ezdxf.addons.drawing import Frontend, RenderContext
from ezdxf.addons.drawing.config import BackgroundPolicy, ColorPolicy, Configuration
from ezdxf.addons.drawing.matplotlib import MatplotlibBackend
from gostdxf.frames import GOSTType3Frame, GOSTType5Frame, GOSTType6Frame
from gostdxf.frame_gen import Anchor
from gostdxf.layers import init_layers
from gostdxf.page_formats import PageFormat
from gostdxf.page_gen import Page
from gostdxf.text import FrameText, annot_authors_date, annot_authors_job, annot_authors_name, annot_shifr
from matplotlib.backend_bases import RendererBase
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.collections import LineCollection
from matplotlib.figure import Figure
from matplotlib.font_manager import FontProperties
from matplotlib.mathtext import MathTextParser
from matplotlib.path import Path
from matplotlib.text import Text
from matplotlib.ticker import AutoMinorLocator, FixedLocator, FuncFormatter, MaxNLocator
from matplotlib.transforms import Bbox

from hydraulic import config as style
from hydraulic.precision import station_label

MM = 25.4 / 72
MAIN_MM = 0.50
AUX_MM = 0.30
TEXT_MM = 2.5
TEXT_PT = TEXT_MM / (MM * 0.73)
INDEX_SHIFT_MM = 0.5
GROUND_PITCH = TEXT_MM + 0.8
GROUND_ROW_MM = 15


def _print_width(points):
    # В графиках основные линии начинаются с 1,8 пт, разделители и выноски тоньше.
    return (MAIN_MM if points >= 1.5 else AUX_MM) / MM if points else 0


def _set_print_widths(figure):
    """Переводит толщины копии графика в типографские пункты для печати."""
    for ax in figure.axes:
        for spine in ax.spines.values():
            spine.set_linewidth(MAIN_MM / MM)
        ax.tick_params(which="both", width=AUX_MM / MM, grid_linewidth=AUX_MM / MM)
        for line in ax.lines:
            line.set_linewidth(_print_width(line.get_linewidth()))
            if line.get_markeredgewidth():
                line.set_markeredgewidth(AUX_MM / MM)
        for collection in ax.collections:
            collection.set_linewidth([_print_width(w) for w in collection.get_linewidths()])
        for patch in ax.patches:
            patch.set_linewidth(_print_width(patch.get_linewidth()))



@dataclass(frozen=True)
class Drawing:
    width: int
    height: int
    dxf: bytes
    pdf: bytes
    multiplier: int


class SheetHeightError(ValueError):
    """Профилю не хватает места по вертикали."""

    def __init__(self, message, index=None):
        super().__init__(message)
        self.index = index


def sheet_format(width, height, base):
    """Единый лист из целого числа базовых форматов, без изменения масштаба."""
    w, h = style.EXPORT_SHEET_FORMATS[base]
    if height > h:
        raise SheetHeightError(f"Для чертежа нужно {ceil(height)} мм по высоте, на листе {h} мм. "
                         "Увеличьте знаменатель вертикального масштаба или выберите более высокий лист.")
    multiplier = max(1, ceil(width / w))
    if multiplier * w > 5080:
        raise ValueError("Ширина листа превышает 5080 мм. Увеличьте знаменатель горизонтального масштаба.")
    return PageFormat(base.split(",")[0], w, h, "album" if w > h else "portrait"), multiplier


class ProfileRenderer(RendererBase):
    """Переносит векторные примитивы Matplotlib при 72 dpi в пространство модели."""

    def __init__(self, doc):
        super().__init__()
        self.model = doc.modelspace()
        self.offset_y = 0
        self.math_parser = MathTextParser("path")
        self.footer_texts = set()
        self.linetypes = {}
        self.layer = "П-ПРОФИЛЬ"
        for layer in (self.layer, "П-ТЕКСТ", "П-ЗАЛИВКА"):
            doc.layers.add(layer)
        doc.styles.add("Profile", font=annot_shifr.font)

    def flipy(self):
        return False

    @staticmethod
    def _color(rgba):
        return ezdxf.colors.rgb2int(tuple(round(c * 255) for c in rgba[:3]))

    def draw_text(self, gc, x, y, s, prop, angle, ismath=False, mtext=None):
        if not s.strip():
            return
        attrs = {
            "layer": "П-ТЕКСТ", "style": "Profile", "rotation": angle,
            "true_color": self._color(gc.get_rgb()), "insert": (x * MM, self.offset_y + y * MM),
        }
        size = prop.get_size_in_points()
        height = size * MM * 0.73
        attachment = MTextEntityAlignment.BOTTOM_LEFT
        align = None
        if mtext in self.footer_texts and "\n" not in mtext.get_text():
            # Используем точку привязки ячейки вместо базовой линии шрифта Matplotlib.
            tx, ty = mtext.get_transform().transform(mtext.get_unitless_position())
            shift = INDEX_SHIFT_MM if s.startswith(("$V_{ср}", "$H_{ср}")) else 0
            attrs["insert"] = (tx * MM, self.offset_y + ty * MM - shift)
            if mtext.get_ha() == "left":
                align = TextEntityAlignment.MIDDLE_LEFT
                attachment = MTextEntityAlignment.MIDDLE_LEFT
            else:
                align = TextEntityAlignment.MIDDLE_CENTER
                attachment = MTextEntityAlignment.MIDDLE_CENTER
        if mtext is not None and (mtext.get_gid() or "").startswith("water_reference_"):
            anchor_x = mtext.get_transform().transform(mtext.get_unitless_position())[0]
            attrs["insert"] = (anchor_x * MM, attrs["insert"][1])
            if mtext.get_ha() == "right":
                attachment = MTextEntityAlignment.BOTTOM_RIGHT
        if s.startswith("▼") and "ППР" in s:
            # В ISOCPEUR нет U+25BC. Вершина маркера лежит на отметке размыва.
            left, tip = attrs["insert"]
            if mtext is not None:
                anchor = mtext.get_transform().transform(mtext.get_unitless_position())
                tip = self.offset_y + anchor[1] * MM
            width = height * 1.15
            self.model.add_solid(
                [(left, tip + height), (left + width, tip + height), (left + width / 2, tip)],
                dxfattribs={"layer": self.layer, "true_color": attrs["true_color"]},
            )
            attrs["insert"] = (left + width + 0.5, attrs["insert"][1])
            s = s[1:].lstrip()
        if not ismath:
            entity = self.model.add_text(s, dxfattribs={**attrs, "height": height})
            if align is not None:
                entity.set_placement(attrs["insert"], align=align)
            return

        # Одна редактируемая строка с индексами без дробной черты.
        glyphs = self.math_parser.parse(s, dpi=72, prop=prop).glyphs
        if not glyphs:
            return
        baseline = max(glyphs, key=lambda g: g[1])[-1]
        editor = MTextEditor()
        for (points, y_pos), run in groupby(glyphs, key=lambda g: (g[1], g[-1])):
            text = "".join(chr(g[2]) for g in run)
            text = text.replace("\\", "\\\\").replace("{", r"\{").replace("}", r"\}")
            if points < size and y_pos != baseline:
                index = MTextEditor().scale_height(points / size)
                if y_pos < baseline:
                    index.stack("", text)
                else:
                    index.stack(text, "")
                editor.group(index.text)
            else:
                editor.append(text)
        self.model.add_mtext(editor.text, dxfattribs={
            **attrs, "char_height": height, "attachment_point": attachment,
        })

    def draw_path(self, gc, path, transform, rgbFace=None):
        stroke = gc.get_rgb()
        width = gc.get_linewidth()
        outline = width > 0 and stroke[3] > 0
        fill = rgbFace is not None and rgbFace[3] > 0
        if not (outline or fill):
            return
        path = transform.transform_path(path)
        clip = gc.get_clip_rectangle()
        if clip is not None and fill:
            path = path.clip_to_bbox(clip)
        if fill:
            hatch = self.model.add_hatch(dxfattribs={"layer": "П-ЗАЛИВКА"})
            hatch.dxf.true_color = self._color(rgbFace)
            hatch.transparency = 1 - rgbFace[3]
            for polygon in path.to_polygons():
                if len(polygon) >= 3:
                    hatch.paths.add_polyline_path(polygon * MM + (0, self.offset_y), is_closed=True)
            if not hatch.paths:
                self.model.delete_entity(hatch)
        if not outline:
            return
        attrs = {
            "layer": self.layer, "true_color": self._color(stroke),
            "lineweight": round(100 * (MAIN_MM if width * MM >= 0.4 else AUX_MM)),
        }
        _, dashes = gc.get_dashes()
        if dashes:
            pattern = tuple(length * MM * (-1 if i % 2 else 1) for i, length in enumerate(dashes))
            if pattern not in self.linetypes:
                name = f"PROFILE_{len(self.linetypes) + 1}"
                self.model.doc.linetypes.add(name, pattern=[sum(map(abs, pattern)), *pattern])
                self.linetypes[pattern] = name
            attrs["linetype"] = self.linetypes[pattern]
        points = []

        def flush():
            if len(points) > 1:
                line = self.model.add_lwpolyline(points, dxfattribs=attrs)
                line.transparency = 1 - stroke[3]
            points.clear()

        for vertices, code in path.iter_segments(curves=False, simplify=False,
                                                  clip=clip.extents if clip is not None else None):
            if code == Path.MOVETO:
                flush()
            if code == Path.CLOSEPOLY:
                if points:
                    points.append(points[0])
            else:
                points.append(vertices * MM + (0, self.offset_y))
        flush()


def _picket(value, _position=None):
    whole, remainder = divmod(round(abs(value)), 100)
    sign = "-" if value < -0.5 else ""
    return f"{sign}{whole}+{remainder:02d}"


def _standardize_footer(figure, axis, overlay, renderer, form):
    """Переводит границы строк и содержимое ячеек в миллиметры листа."""
    renderer.footer_texts.clear()
    plot = axis.get_position()
    axes = [ax for ax in figure.axes if ax is not axis and ax.get_position().y1 <= plot.y0 + 1e-8]
    if not axes:
        return
    if overlay is not None:
        edges = sorted({*overlay.get_ylim(), *(y for line in overlay.lines for y in line.get_ydata())})
        # Строки идут снизу вверх, от ситуации до пикетажа.
        heights = [15, 7, 7, 7, 7, 7, GROUND_ROW_MM, 10]
    else:
        labels = min(axes, key=lambda ax: ax.get_position().x0)
        edges = sorted({seg[0, 1] for lines in labels.collections if isinstance(lines, LineCollection)
                        for seg in lines.get_segments() if len(seg) == 2 and seg[0, 1] == seg[1, 1]})
        heights = []
        for lo, hi in zip(edges, edges[1:]):
            cells = [t for ax in axes for t in ax.texts if lo <= t.get_position()[1] < hi]
            vertical = any(t.get_rotation() == 90 for t in cells)
            lanes = len({t.get_position()[1] for t in cells if t.axes is not labels})
            lines = max((t.get_text().count("\n") + 1 for t in cells), default=1)
            heights.append(20 if vertical else min(20, max(7, 5 * max(lines, lanes))))
    if not heights or len(edges) != len(heights) + 1:
        return
    if overlay is not None:
        # Пикетаж принадлежит верхней строке, а не отступу меток делений оси.
        middle = (edges[-1] + edges[-2]) / 2
        ticks = axis.get_xticks()
        labels = axis.xaxis.get_major_formatter().format_ticks(ticks)
        left, right = axis.get_xlim()
        for x, label in zip(ticks, labels):
            if left <= x <= right and label:
                overlay.text(x, middle, label, ha="center", va="center", color=style.COLOR["bottom_text"])
        axis.tick_params(axis="x", labelbottom=False)
    target = np.r_[0, np.cumsum(heights)]
    height = target[-1] / (figure.get_figheight() * 25.4)
    sheet_mm = figure.get_figheight() * 25.4
    bottom, top_margin = _vertical_margins(form)
    shift = max(0, bottom / sheet_mm + height - plot.y0)
    if shift:
        top = max(ax.get_tightbbox(RendererBase()).y1 for ax in figure.axes if ax not in axes)
        if top * MM + shift * sheet_mm > sheet_mm - top_margin:
            raise SheetHeightError("Для стандартного подвала нужен более высокий лист или меньший вертикальный масштаб.")
        for ax in figure.axes:
            if ax not in axes:
                ax.set_position(ax.get_position().translated(0, shift))
        plot = axis.get_position()
    for ax in axes:
        pos = ax.get_position()
        ax.set_position((pos.x0, plot.y0 - height, pos.width, height))
        ax.set_yscale("function", functions=(lambda y: np.interp(y, edges, target),
                                             lambda y: np.interp(y, target, edges)))
        ax.set_yticks([])
        for text in ax.texts:
            renderer.footer_texts.add(text)
            text.set_va("center")
            tag = text.get_gid() or ""
            if tag.startswith("dxf_ground:"):
                text.set_visible(True)
            if tag.startswith(("dxf_elevation:", "dxf_ground:")):
                text.set_text(tag.split(":", 1)[1])


def _dxf_footer(figure, axis, overlay):
    plot = axis.get_position()
    if overlay is not None:
        # Используем целые метры, пока в пределах профиля есть хотя бы два пикета.
        left, right = axis.get_xlim()
        start, end = overlay.dataLim.intervalx
        if end - start >= 1 and int(right // 1) - ceil(left) >= 1:
            bins = max(2, min(12, int(plot.width * figure.get_figwidth() * 25.4 / 26)))
            ticks = MaxNLocator(nbins=bins, integer=True, steps=[1, 2, 5, 10]).tick_values(left, right)
            ticks = [v for v in ticks if left <= v <= right and float(v).is_integer()]
            if len(ticks) < 2:
                ticks = [ceil(left), int(right // 1)]
            axis.xaxis.set_major_locator(FixedLocator(ticks))
            axis.xaxis.set_major_formatter(FuncFormatter(_picket))
    for ax in figure.axes:
        pos = ax.get_position()
        if ax is axis or pos.y1 > plot.y0 + 1e-8:
            continue
        # Верхняя граница обеих осей подвала точно совпадает с осью X.
        ax.set_position((pos.x0, plot.y0 - pos.height, pos.width, pos.height))
        if overlay is not None:
            ax.set_xlim(axis.get_xlim())
        if ax is overlay:
            for line in ax.lines:
                if line.get_alpha() != 0:
                    line.set_xdata(axis.get_xlim())
        for line in ax.lines:
            if line.get_gid() == "dxf_ground_tick":
                line.set_visible(True)
            xs = line.get_xdata()
            if len(xs) >= 2 and min(xs) == max(xs) and line.get_alpha() != 0:
                line.set_alpha(1)
        for collection in ax.collections:
            if isinstance(collection, LineCollection) and collection.get_alpha() != 0:
                segments = collection.get_segments()
                if all(len(seg) == 2 and seg[0, 0] == seg[1, 0] for seg in segments):
                    collection.set_alpha(1)
        stations = [t for t in ax.texts if t.get_gid() == "profile_station"]
        values = [t.get_position()[0] for t in stations]
        if values and max(values) - min(values) >= 1 and len(set(map(round, values))) == len(values):
            for text, value in zip(stations, values):
                text.set_text(_picket(value))


def _boxed_labels(figure, footer, width, sheet_width):
    """Продлевает границы строк подвала влево, включая верхнюю строку пикетажа."""
    if not width:
        return
    pos = footer.get_position()
    column = figure.add_axes((pos.x0 - width / sheet_width, pos.y0, width / sheet_width, pos.height))
    column.set_axis_off()
    column.set_xlim(0, 1)
    column.set_ylim(footer.get_ylim())
    boundaries = set(footer.get_ylim())
    for line in footer.lines:
        boundaries.update(line.get_ydata())
    border = dict(color=style.COLOR["border"], linewidth=MAIN_MM / MM, clip_on=False)
    column.hlines(sorted(boundaries), 0, 1, **border)
    column.vlines([0, 1], *footer.get_ylim(), **border)
    for label in footer.texts:
        column.text(0.05, label.get_position()[1], label.get_text().strip(), va="center",
                    fontsize=style.FONT_SIZE["bottom_medium"], color=style.COLOR["bottom_text"])
        label.set_visible(False)


class _ProfileForm5(GOSTType5Frame):
    """Заполняет пустые ячейки формы 5 в текущей версии gostdxf."""

    def _build_frame(self):
        super()._build_frame()
        t = self.t
        location = ", ".join(filter(None, (t.city, t.year)))
        fields = {
            (0, 25, 120): t.shifr,
            (-50, 0, 70): r"\P".join(filter(None, (t.project_name, t.document_type, t.document_name))),
            (-35, 15, 15): t.stage,
            (-20, 15, 15): t.page,
            (0, 15, 20): t.pages_total,
            (0, 0, 50): r"\P".join(filter(None, (t.organization, location))),
        }
        columns = (-165, -145, -130, -120)
        for cell in self.cells:
            if cell.page_anchor != Anchor.RIGHT_BOTTOM or cell.text:
                continue
            key = (cell.x, cell.y, cell.width)
            if key in fields:
                if key == (0, 25, 120):
                    cell.text_config = annot_shifr
                if key == (0, 15, 20) and cell.height == 10:
                    # Оставляем верхние 5 мм для заголовка «Листов».
                    cell.height = 5
                    cell.coords = cell.get_coords()
                cell.set_text(str(fields[key] or ""))
            elif cell.x in columns and cell.height == 5 and 0 <= cell.y < 25:
                # В форме 5 пять строк исполнителей вместо шести в форме 3.
                author = t.authors_table.get(int(cell.y / 5) + 2)
                if author:
                    column = columns.index(cell.x)
                    cell.text_config = (annot_authors_job, annot_authors_name, cell.text_config, annot_authors_date)[column]
                    cell.set_text(author[column])


def _vertical_margins(form):
    if form == 5:
        return GOSTType5Frame.MARGIN_BOTTOM + 40 + 8, 12
    if form == 6:
        # Штамп 15 мм, равные зазоры над штампом и под верхней рамкой.
        return GOSTType6Frame.MARGIN_BOTTOM + 15 + 7, GOSTType6Frame.MARGIN_TOP + 7
    return 68, 12


def _layout(figure, axis, horizontal, vertical, label_width, base, form=3, *, width_only=False):
    """Оставляет таблице исходную высоту, осям данных задаёт физический масштаб."""
    if not all(isfinite(n) and n > 0 for n in (horizontal, vertical)):
        raise ValueError("Знаменатели масштабов должны быть положительными.")
    if label_width:
        # Крайние пикеты должны помещаться между вертикальными границами подвала.
        left, right = axis.get_xlim()
        padding = max(0, 12 * horizontal / 1000 - (axis.dataLim.x0 - left))
        for ax in figure.axes:
            if ax.get_xlim() == (left, right):
                ax.set_xlim(left - padding, right + padding)
    width = axis.viewLim.width * 1000 / horizontal
    height = axis.viewLim.height * 1000 / vertical
    if label_width:
        # Сохраняем масштаб и резервируем место над рельефом для таблицы уровней.
        table_height = max((t.get_window_extent(RendererBase()).height * MM
                            for t in axis.texts if t.get_text().count("\n") >= 2), default=0)
        if height < table_height + 5:
            height = table_height + 5
            bottom = axis.get_ylim()[0]
            axis.set_ylim(bottom, bottom + height * vertical / 1000)
        _dxf_elevation_ticks(axis, vertical, True)
        height = axis.viewLim.height * 1000 / vertical
        axis.xaxis.set_major_locator(MaxNLocator(nbins=max(1, min(12, int(width / 26)))))
        axis.xaxis.set_major_formatter(FuncFormatter(lambda x, _: station_label(x)))
        if axis.get_title():
            axis.title.set_y(1 + max(0.1, 13 / height))
    if width_only:
        if width > style.EXPORT_SHEET_FORMATS[base][0]:
            return False
    else:
        sheet_format(width, height, base)
    figure.set_dpi(72)
    figure.patch.set_visible(False)
    original = axis.get_position()
    old_w, old_h = figure.get_size_inches() * 25.4
    boxes = []
    for ax in figure.axes:
        ax.patch.set_visible(False)
        pos = ax.get_position()
        left = (pos.x0 - original.x0) * old_w
        bottom = (pos.y0 - original.y0) * old_h
        if pos.y0 >= original.y1:
            bottom += height - original.height * old_h
        boxes.append((left, bottom, width if pos.x0 == original.x0 else pos.width * old_w,
                      height if ax is axis else pos.height * old_h))

    def place(w, h, dx, dy):
        figure.set_size_inches(w / 25.4, h / 25.4, forward=False)
        for ax, (x, y, aw, ah) in zip(figure.axes, boxes):
            ax.set_position(((x + dx) / w, (y + dy) / h, aw / w, ah / h))

    place(width, height, 0, 0)
    renderer = RendererBase()
    bounds = Bbox.union([ax.get_tightbbox(renderer) for ax in figure.axes])
    content_w, content_h = bounds.size * MM
    extra_left = max(0, label_width + bounds.x0 * MM)
    content_w += extra_left
    # Отступы в миллиметрах с учётом боковых граф, основной надписи и номера листа.
    left, right = 35, 20
    bottom, top = _vertical_margins(form)
    if width_only:
        return content_w + left + right <= style.EXPORT_SHEET_FORMATS[base][0]
    sheet, multiplier = sheet_format(content_w + left + right, content_h + bottom + top, base)
    sheet_width = sheet.width * multiplier
    x = left + (sheet_width - content_w - left - right) / 2
    y = bottom + (sheet.height - content_h - bottom - top) / 2
    place(sheet_width, sheet.height, x + extra_left - bounds.x0 * MM, y - bounds.y0 * MM)
    if not label_width:
        figure.text(35 / sheet_width, (15 if form == 6 else 22) / sheet.height,
                    f"Масштаб по горизонтали 1:{horizontal}\nМасштаб по вертикали 1:{vertical}",
                    fontsize=11, linespacing=1.5)
    return sheet, multiplier


def _space_ground_labels(labels, renderer):
    """Раздвигает подписи в координатах листа, сохраняя порядок пикетов."""
    if not labels:
        return
    labels.sort(key=lambda label: label.get_position()[0])
    ax = labels[0].axes
    left, right = ax.bbox.intervalx * MM
    original = np.array([ax.transData.transform(t.get_position())[0] * MM for t in labels])
    gap = GROUND_PITCH
    margin = gap / 2
    if len(labels) * gap > right - left:
        raise ValueError("Для размещения всех отметок земли уменьшите знаменатель горизонтального масштаба.")

    # Усредняем только пересекающиеся группы, минимизируя сдвиг их центров.
    offsets = np.arange(len(labels)) * gap
    groups = []
    for value in original - offsets:
        groups.append((value, 1))
        while len(groups) > 1 and groups[-2][0] > groups[-1][0]:
            b, nb = groups.pop()
            a, na = groups.pop()
            groups.append(((a * na + b * nb) / (na + nb), na + nb))
    centers = np.repeat([a for a, _ in groups], [n for _, n in groups])
    centers = np.clip(centers, left + margin, right - margin - offsets[-1]) + offsets
    inverse = ax.transData.inverted()
    for label, x, center in zip(labels, original, centers):
        moved = abs(center - x) > 1e-5
        available = GROUND_ROW_MM - (5 if moved else 3)
        length = label.get_window_extent(renderer).height * MM
        if length > available:
            label.set_fontsize(TEXT_PT * available / length)
        if not moved:
            continue
        y = ax.transData.transform(label.get_position())[1] * MM
        label.set_position(inverse.transform((center / MM, y / MM)))
        # Наклонные отрезки остаются в полосах между засечками и текстом.
        for side in (-1, 1):
            start = y + side * (GROUND_ROW_MM / 2 - GROUND_ROW_MM / 13)
            end = y + side * (available / 2 + 0.25)
            points = inverse.transform(np.array([[x, start], [center, end]]) / MM)
            ax.plot(*points.T, color=style.COLOR["border"], linewidth=AUX_MM / MM,
                    solid_capstyle="butt", scalex=False, scaley=False)


@lru_cache(maxsize=512)
def water_label_width(label):
    """Ширина подписи вместе с индексами в миллиметрах листа."""
    _register_frame_font()
    properties = FontProperties(size=TEXT_PT)
    glyphs = MathTextParser("path").parse(label, dpi=72, prop=properties).glyphs
    length = 0.0
    for points, run in groupby(glyphs, key=lambda glyph: glyph[1]):
        font = fonts.make_font(annot_shifr.font + ".ttf", cap_height=points * MM * 0.73)
        length += font.text_width("".join(chr(glyph[2]) for glyph in run))
    return length


def _fit_water_references(axis):
    labels = {text.get_gid(): text for text in axis.texts
              if (text.get_gid() or "").startswith("water_reference_")}
    for line in axis.lines:
        label = labels.get(line.get_gid())
        if label is None:
            continue
        length = water_label_width(label.get_text())
        start = line.get_xdata()[0]
        direction = -1 if label.get_ha() == "right" else 1
        end = start + direction * length * axis.viewLim.width / (axis.bbox.width * MM)
        line.set_xdata([start, start, end])
        line.set_markersize(1)
        line.set_markeredgewidth(0.35)
        line.set_alpha(1.0)


def _dxf_elevation_ticks(axis, vertical, hide_bottom):
    low, high = sorted(axis.get_ylim())
    bins = max(2, min(20, int((high - low) * 1000 / vertical / 10)))
    if hide_bottom:
        # Округляем только верх оси. Физическая высота пересчитывается в _layout.
        locator = MaxNLocator(nbins=bins, integer=True, steps=[1, 2, 5, 10], min_n_ticks=2)
        major = locator.tick_values(low, high)
        step = major[1] - major[0]
        if high // 1 >= ceil(low) + 1 and step < 1:
            step = 1.0
        minor = step / 5
        high = ceil(high / minor - 1e-9) * minor
        axis.set_ylim(low, high)
        start = ceil(low / step - 1e-9)
        stop = int(round(high / minor)) // 5
        axis.yaxis.set_major_locator(FixedLocator(np.arange(start, stop + 1) * step))
        minor_indices = range(ceil(low / minor - 1e-9), round(high / minor) + 1)
        axis.yaxis.set_minor_locator(FixedLocator([n * minor for n in minor_indices if n % 5]))
        axis.yaxis.set_major_formatter(FuncFormatter(
            lambda value, _: "" if abs(value - low) < 1e-8 else f"{value:.12g}"
        ))
        axis.tick_params(axis="y", which="major", pad=2)
        return

    def visible(value):
        return low <= value <= high

    ticks = [v for v in MaxNLocator(nbins=bins, integer=True, min_n_ticks=1,
                                   steps=[1, 2, 5, 10]).tick_values(low, high)
             if visible(v) and float(v).is_integer()]
    if len(ticks) < 2:
        ticks = [v for v in range(ceil(low), int(high // 1) + 1) if visible(v)]
    if len(ticks) < 2:
        ticks = [v for v in MaxNLocator(nbins=bins).tick_values(low, high) if visible(v)]
    axis.yaxis.set_major_locator(FixedLocator(ticks))
    axis.yaxis.set_major_formatter(FuncFormatter(lambda value, _: f"{value:.12g}"))
    axis.yaxis.set_minor_locator(AutoMinorLocator(5))
    for tick in axis.yaxis.get_major_ticks():
        tick.label1.set_visible(True)


def _label_width(footer):
    if footer is None or not footer.texts:
        return 0
    measured = max(label.get_window_extent(RendererBase()).width for label in footer.texts) * MM
    return max(52, measured + 6)


def _sheet_layout(figure, axis, horizontal, vertical, footer, base, form):
    label_width = _label_width(footer)
    sheet, multiplier = _layout(figure, axis, horizontal, vertical, label_width, base or style.EXPORT_SHEET_FORMAT, form)
    return sheet, multiplier, label_width


def _position_dxf(renderer, figure, axis, vertical, footer, form, sheet, sheet_width, label_width):
    if not label_width:
        _dxf_elevation_ticks(axis, vertical, False)
    _dxf_footer(figure, axis, footer)
    _boxed_labels(figure, footer, label_width, sheet_width)
    _standardize_footer(figure, axis, footer, renderer, form)
    ground = []
    for text in figure.findobj(Text):
        is_ground = (text.get_gid() or "").startswith("dxf_ground:")
        text.set_fontsize(TEXT_PT)
        if is_ground:
            ground.append(text)
        text.set_path_effects([])
    if form == 6:
        # Центрируем профиль после изменения высоты подвала.
        bounds = Bbox.union([ax.get_tightbbox(renderer) for ax in figure.axes])
        bottom, top = _vertical_margins(form)
        if bounds.height * MM > sheet.height - bottom - top + 1e-6:
            raise SheetHeightError("Для профиля с подвалом нужен более высокий лист или меньший вертикальный масштаб.")
        center = (bottom + sheet.height - top) / 2
        shift = (center - (bounds.y0 + bounds.y1) * MM / 2) / sheet.height
        for ax in figure.axes:
            ax.set_position(ax.get_position().translated(0, shift))
    return ground


def _standard_scales():
    for power in (1, 10, 100, 1000, 10000, 100000):
        for factor in (1, 2, 2.5, 5):
            if power * factor == int(power * factor):
                yield int(power * factor)


def _fits_scale(build, horizontal, vertical, base, form, width_only):
    from matplotlib import pyplot as plt

    figure, axis, footer = build(horizontal, vertical)
    try:
        if width_only:
            return _layout(figure, axis, horizontal, vertical, _label_width(footer), base, form,
                           width_only=True)
        renderer = RendererBase()
        renderer.footer_texts = set()
        sheet, multiplier, labels = _sheet_layout(figure, axis, horizontal, vertical, footer, base, form)
        _position_dxf(renderer, figure, axis, vertical, footer, form, sheet, sheet.width * multiplier, labels)
        return True
    except SheetHeightError:
        return False
    finally:
        plt.close(figure)


def fitting_vertical_scale(build, horizontal, current, base, form):
    """Подбирает масштаб по реальной компоновке без записи файлов."""
    return next((value for value in _standard_scales()
                 if value > current and _fits_scale(build, horizontal, value, base, form, False)), None)


def fit_cross_scale(drawings, horizontal, vertical, base, width_only):
    """Подбирает общий знаменатель для всех створов, сохраняя вторую ось."""
    from matplotlib import pyplot as plt

    width, height = style.EXPORT_SHEET_FORMATS[base]
    minimum = 1
    constraints = []
    for index, (name, build) in enumerate(drawings):
        form = style.EXPORT_NEXT_FORM if index else style.EXPORT_FIRST_FORM
        bottom, top = _vertical_margins(form)
        figure, axis, footer = build(horizontal, vertical)
        try:
            span = axis.viewLim.width if width_only else axis.viewLim.height
            available = width - 55 if width_only else height - bottom - top
            minimum = max(minimum, span * 1000 / available)
            if width_only:
                count = sum((t.get_gid() or "").startswith("dxf_ground:") for t in figure.findobj(Text))
                constraints.append((name, axis.viewLim.width, axis.dataLim.x0 - axis.get_xlim()[0], count))
        finally:
            plt.close(figure)

    for value in _standard_scales():
        if value < minimum:
            continue
        x, y = (value, vertical) if width_only else (horizontal, value)
        for name, span, inset, count in constraints:
            usable = span * 1000 / x + 2 * max(0, 12 - inset * 1000 / x)
            if count * GROUND_PITCH > usable:
                raise ValueError(f"{name} — для отметок земли не хватает ширины одного листа. "
                                 "Выберите более широкий формат или задайте масштаб вручную для составного листа.")
        if all(_fits_scale(build, x, y, base, style.EXPORT_NEXT_FORM if i else style.EXPORT_FIRST_FORM,
                           width_only) for i, (_, build) in enumerate(drawings)):
            return value
    raise ValueError("Для выбранных створов подходящий масштаб не найден. Выберите больший формат листа.")


def _scale_mark(renderer, axis, label_width, horizontal, vertical):
    """Начало блока привязано к левому краю колонки названий подвала."""
    x = axis.bbox.x0 * MM - label_width + 1
    y = axis.bbox.y0 * MM + renderer.offset_y + 2
    for value, dx, dy, height in (
        ("М", 1.5, 0, 6),
        (f"вер. 1:{vertical}", 8, 3.5, 2.5),
        (f"гор. 1:{horizontal}", 8, 0, 2.5),
    ):
        renderer.model.add_text(value, dxfattribs={
            "layer": "П-ТЕКСТ", "style": "Profile", "height": height, "insert": (x + dx, y + dy),
        })


def _add_sheet(renderer, figure, axis, horizontal, vertical, stamp, footer, base, form):
    sheet, multiplier, label_width = _sheet_layout(figure, axis, horizontal, vertical, footer, base, form)
    sheet_width = sheet.width * multiplier
    doc = renderer.model.doc
    start = len(renderer.model)
    page = Page(sheet, doc, doc.modelspace(), x=0, y=renderer.offset_y + sheet.height, multiplier=multiplier)
    # Внутренние границы базовых форматов не должны пересекать профиль.
    page.draw_page_cut_line()
    frame_type = {3: GOSTType3Frame, 5: _ProfileForm5, 6: GOSTType6Frame}[form]
    if form == 6 and not (stamp.shifr or "").strip():
        stamp = replace(stamp, shifr=(stamp.document_name or "").strip() or stamp.project_name)
    frame_type(page=page, text=stamp)
    frame_entities = set(renderer.model[start:])
    stamp_heights = {
        annot_shifr.style: 4.0,
        annot_authors_job.style: 2.0,
        annot_authors_name.style: 2.0,
        annot_authors_date.style: 2.0,
    }
    for line in frame_entities:
        if line.dxftype() == "MTEXT" and line.dxf.style in stamp_heights:
            line.dxf.char_height = stamp_heights[line.dxf.style]
        if line.dxftype() != "LWPOLYLINE":
            continue
        line.dxf.lineweight = round(100 * (MAIN_MM if line.dxf.lineweight >= 50 else AUX_MM))
    _set_print_widths(figure)

    ground = _position_dxf(renderer, figure, axis, vertical, footer, form, sheet, sheet_width, label_width)
    _space_ground_labels(ground, renderer)
    _fit_water_references(axis)
    figure.draw(renderer)
    if label_width:
        _scale_mark(renderer, axis, label_width, horizontal, vertical)
    return sheet_width, sheet.height, multiplier


def _register_frame_font():
    """Подключает ISOCPEUR из ресурсов AutoCAD, если шрифт не установлен системно."""
    manager = fonts.font_manager
    name = annot_shifr.font
    filename = f"{name}.ttf"
    if not manager.has_font(filename):
        root = FilePath("/Applications/Autodesk")
        for path in root.glob(f"AutoCAD*/*.app/Contents/Resources/Fonts/ttf/{name}.TTF"):
            manager.scan_all([str(path.parent)])
            if manager.has_font(filename):
                break
    manager.add_synonyms({filename: name}, reverse=False)


def _pdf_from_dxf(dxf, pages):
    """Печатает объекты готового DXF постранично, без повторного построения профилей."""
    doc = ezdxf.read(StringIO(dxf.decode("utf-8")))
    context = RenderContext(doc)
    context.set_current_layout(doc.modelspace())
    config = Configuration(
        background_policy=BackgroundPolicy.WHITE, color_policy=ColorPolicy.COLOR,
        min_lineweight=0.01, lineweight_scaling=1 / MM,
    )
    output = BytesIO()
    with PdfPages(output) as pdf:
        for name, width, height, bottom, handles in pages:
            figure = Figure(figsize=(width / 25.4, height / 25.4), dpi=72, facecolor="white")
            try:
                axis = figure.add_axes((0, 0, 1, 1))
                backend = MatplotlibBackend(axis, adjust_figure=False)
                frontend = Frontend(context, backend, config=config)
                frontend.set_background("#ffffff")
                entities = [doc.entitydb[handle] for handle in handles]
                for entity in entities:
                    # При печати MTEXT с нижним индексом ezdxf смещает базовую строку вниз.
                    if (entity.dxftype() == "MTEXT" and entity.dxf.layer == "П-ТЕКСТ"
                            and entity.text.startswith(("V{", "H{")) and "ср" in entity.text
                            and "при РУВВ" in entity.text):
                        entity.translate(0, INDEX_SHIFT_MM + 0.2 * entity.dxf.char_height, 0)
                frontend.draw_entities(entities)
                frontend.pipeline.finalize()
                # Границы страницы задаёт рамка, включая пустые поля по краям.
                axis.set_aspect("auto")
                axis.set_xlim(0, width)
                axis.set_ylim(bottom, bottom + height)
                pdf.savefig(figure, bbox_inches=figure.bbox_inches, pad_inches=0)
            except Exception as exc:
                raise ValueError(f"{name} — не удалось перенести лист из DXF в PDF. {exc}") from exc
            finally:
                figure.clear()
    return output.getvalue()


def export_sheets(sheets, horizontal, vertical, base=None, *, vertical_overrides=None):
    """Каждый створ занимает одну страницу PDF и одну рамку в общей модели DXF."""
    # Полный setup включает размерный стиль EZ_M_100_H25_CM с DIMLFAC=100.
    # Геометрия уже задана в миллиметрах листа, включая рамку ГОСТ.
    doc = ezdxf.new(setup=["linetypes", "styles", "visualstyles"], units=ezdxf.units.MM)
    dimensions = doc.dimstyles.get("Standard")
    dimensions.dxf.dimlfac = 1.0
    dimensions.dxf.dimscale = 1.0
    dimensions.copy_to_header(doc)
    init_layers(doc)
    _register_frame_font()
    renderer = ProfileRenderer(doc)
    sizes = []
    pages = []
    for name, figure, axis, footer, stamp in sheets:
        start = len(renderer.model)
        try:
            form = style.EXPORT_NEXT_FORM if sizes else style.EXPORT_FIRST_FORM
            scale = (vertical_overrides or {}).get(len(sizes), vertical)
            size = _add_sheet(renderer, figure, axis, horizontal, scale, stamp, footer, base, form)
        except SheetHeightError as exc:
            raise SheetHeightError(f"{name} — {exc}", len(sizes)) from exc
        except Exception as exc:
            raise ValueError(f"{name} — {exc}") from exc
        handles = tuple(entity.dxf.handle for entity in renderer.model[start:])
        pages.append((name, size[0], size[1], renderer.offset_y, handles))
        sizes.append(size)
        renderer.offset_y -= size[1]
    if not sizes:
        raise ValueError("Выберите хотя бы один створ.")
    width = max(size[0] for size in sizes)
    height = sum(size[1] for size in sizes)
    doc.set_modelspace_vport(max(height, width / 1.5) * 1.05, center=(width / 2, sizes[0][1] - height / 2))
    stream = StringIO()
    doc.write(stream)
    dxf = stream.getvalue().encode("utf-8")
    return sizes, dxf, _pdf_from_dxf(dxf, pages)


def export_profile(figure, axis, horizontal: int, vertical: int, stamp: FrameText, *, footer=None, base=None) -> Drawing:
    """Использует отдельную фигуру для печати, изменяя её компоновку."""
    sheets = [(stamp.document_name, figure, axis, footer, stamp)]
    sizes, dxf, pdf = export_sheets(sheets, horizontal, vertical, base)
    width, height, multiplier = sizes[0]
    return Drawing(width, height, dxf, pdf, multiplier)
