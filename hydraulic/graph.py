from contextlib import contextmanager
from copy import copy
from dataclasses import dataclass, field

import matplotlib
import matplotlib.figure
import matplotlib.patches as patches
import matplotlib.patheffects as path_effects
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import scipy.interpolate as interpolate
from labellines import labelLines
from matplotlib import gridspec
from matplotlib.font_manager import FontProperties
from matplotlib.lines import Line2D
from matplotlib.patches import Rectangle
from matplotlib.textpath import TextToPath

from hydraulic.precision import COLUMNS, display, fmt, spec, plot_station_label
# from hydraulic.profile import Morfostvor
import hydraulic.config as config
from hydraulic.lib import closest_upper_multiple, get_water_sections, text_sanitize
from hydraulic.models import WaterSection


class _CalculatedWaterline(Line2D):
    """Штрихи привязаны к общей оси, а не к разным точкам начала урезов."""

    def __init__(self, *args, order, **kwargs):
        super().__init__(*args, **kwargs)
        self.order = order

    def draw(self, renderer):
        if not self.get_visible() or not self.is_dashed():
            return super().draw(renderer)
        start, end = self.get_xdata()
        if end <= start:
            return super().draw(renderer)
        left, right = self.axes.get_xlim()
        units = abs(right - left) * renderer.points_to_pixels(1) / self.axes.bbox.width
        dash, gap = matplotlib.rcParams["lines.dashed_pattern"]
        period = (dash + gap) * self.get_linewidth() * units
        if period <= 0:
            return
        # Смещение на долю периода без коротких повторов между соседними уровнями.
        origin = left + (self.order * 0.38196601125 % 1) * period
        first = origin + np.floor((start - origin) / period) * period
        starts = np.arange(first, end, period)
        ends = np.minimum(starts + period * dash / (dash + gap), end)
        starts = np.maximum(starts, start)
        valid = ends > starts
        if not valid.any():
            return super().draw(renderer)
        # Отдельные отрезки сохраняют фазу и в DXF, где тип линии не хранит смещение.
        xs = np.column_stack((starts[valid], ends[valid], np.full(valid.sum(), np.nan))).ravel()
        strokes = copy(self)
        strokes.set_data(xs, np.full_like(xs, self.get_ydata()[0]))
        strokes.set_linestyle("-")
        strokes.set_solid_capstyle("butt")
        Line2D.draw(strokes, renderer)


def _water_shelves(references, lengths, left, right, spacing):
    """В координатах направления полок верхняя точка должна быть первой."""
    def layout(sign):
        limit = right if sign == 1 else -left
        bounds = []
        for ((a, b), _, _, _, fraction), length in zip(references, lengths):
            lo, hi = sorted((sign * a, sign * b))
            # Если полка не помещается даже от края уреза, разворачиваем её.
            direction = sign if lo + length <= limit else -sign
            if direction == sign:
                hi = min(hi, limit - length)
            else:
                lo = min(hi, max(lo, (left if sign == 1 else -right) + length))
            bounds.append((lo, hi, lo + (hi - lo) * fraction, direction))

        def positions(step):
            # Ограничиваем каждую точку справа так, чтобы осталось место нижним.
            caps = []
            cap = float("inf")
            for lo, hi, _, _ in reversed(bounds):
                cap = min(hi, cap - step)
                if cap < lo:
                    return None
                caps.append(cap)
            result = []
            previous = -float("inf")
            for (lo, _, preferred, _), cap in zip(bounds, reversed(caps)):
                previous = min(cap, max(lo, previous + step, preferred))
                result.append(previous)
            return result

        for factor in (1, 0.75, 0.5, 0.25, 0.1, 0):
            coords = positions(spacing * factor)
            if coords is not None:
                break
        if coords is None:
            # Раздельные рукава иногда исключают монотонный ряд.
            coords = [item[2] for item in bounds]
        result = []
        overflow = flips = 0
        for coord, length, (_, _, _, direction) in zip(coords, lengths, bounds):
            x = sign * coord
            end = x + direction * length
            overflow += max(0, left - end, end - right)
            flips += direction != sign
            result.append((x, end))
        inversions = sum(a > b for a, b in zip(coords, coords[1:]))
        return (overflow, flips, inversions, -factor), result

    return min((layout(1), layout(-1)), key=lambda item: item[0])[1]


LEGACY_EROSION_LIMIT = "legacy_erosion_limit"
PROFILE_POINT_GUIDE = "profile_point_guide"
EROSION_ELEVATION_TEXT = r"$H_{{\mathrm{{ППР}}}} = {h}$"
EROSION_LIMIT_TEXT = "▼" + EROSION_ELEVATION_TEXT


@dataclass
class Graph:
    _fig_size = (16.5, 9)
    _y_limits: list[float] = field(default_factory=list, init=False, repr=False)

    _x_label_text = ""
    _y_label_text = ""
    _ax_title_text = ""

    morfostvor: object
    # Фигура и оси принадлежат экземпляру графика, а не всему классу.
    # Иначе расчёт следующего створа очищает графики уже сохранённых створов.
    fig: plt.Figure = field(init=False, repr=False)
    ax: plt.subplot = field(init=False, repr=False)

    def _initialize_axes(self):
        """Создаёт независимую фигуру для конкретного экземпляра графика."""
        self.fig = plt.figure(figsize=self._fig_size)
        self.ax = self.fig.add_subplot(111)

    def __post_init__(self):
        self._initialize_axes()
        plt.close(self.fig)
        morfostvor = self.morfostvor

        # Вытягиваем цвета
        self.sector_colors = {}
        for sector in morfostvor.sectors:
            self.sector_colors[sector.name] = sector.color

        # Выполняем отрисовку содержимого
        self.draw()
        self.set_style()

    def draw(self):
        pass

    def set_style(self):
        fig = self.fig
        ax = self.ax

        fig.subplots_adjust(bottom=0.08, left=0.08, right=0.92)

        # Устанавливаем заголовки графиков
        if config.GRAPHICS_TITLES:
            ax.set_title(
                self._ax_title_text,
                color=config.COLOR["title_text"],
                fontsize=config.FONT_SIZE["title"],
                y=1.05,
            )

        # Настраиваем границы и толщину линий границ
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_linewidth(config.LINE_WIDTH["ax_border"])
        ax.spines["bottom"].set_linewidth(config.LINE_WIDTH["ax_border"])

        # Включаем отображение второстепенных засечек на осях
        self.ax.minorticks_on()

        # Устанавливаем параметры засечек на основных осях
        ax.tick_params(
            which="major",
            direction="out",
            width=2,
            length=5,
            pad=config.PADDING["ax_tick_labels"],
            labelcolor=config.COLOR["ax_value_text"],
            labelsize=config.FONT_SIZE["ax_major"],
        )

        ax.tick_params(
            which="minor",
            direction="out",
            width=1.5,
            length=3.5,
            pad=config.PADDING["ax_tick_labels"],
            labelcolor=config.COLOR["ax_value_text"],
            labelsize=config.FONT_SIZE["ax_minor"],
        )

        # Устанавливаем параметры подписей осей
        ax.set_xlabel(
            self._x_label_text,
            color=config.COLOR["ax_label_text"],
            fontsize=config.FONT_SIZE["ax_label"],
            fontstyle="italic",
            weight="normal",
        )
        ax.xaxis.set_label_coords(0.5, -0.06)
        ax.set_ylabel(
            self._y_label_text,
            color=config.COLOR["ax_label_text"],
            fontsize=config.FONT_SIZE["ax_label"],
            fontstyle="italic",
            weight="normal",
        )
        ax.yaxis.set_label_coords(-0.065, 0.5)

        # Настройка параметров отображения сетки
        ax.grid(
            which="major",
            color=config.COLOR["ax_grid"],
            linestyle=":",
            linewidth=1,
            alpha=0.9,
        )
        ax.grid(
            which="minor",
            color=config.COLOR["ax_grid_sub"],
            linestyle=":",
            linewidth=1,
            alpha=0.9,
        )

        # Устанавливаем отступы в графиках
        ax.margins(0.025)

        # Скрыть сетку
        if config.CURVE_HIDE_GRID:
            ax.grid(visible=False, which="Both")

        # Установка параметров полей графика
        self.fig.subplots_adjust(left=0.08, bottom=0.08, right=0.93, top=0.9)

    def clean(self):
        """Очистка осей графика и обнуление связанных переменных"""
        # Очищаем все оси
        plt.close(self.fig)

        for attr in vars(self):
            if attr.startswith("ax"):
                getattr(self, attr).cla()

        # Очистка осей скоростей на совмещенном графике
        if hasattr(self, "ax_secondary"):
            self.ax_secondary.cla()

        # Обнуляем границы y
        self._y_limits = []


@dataclass
class GraphCurve(Graph):
    @property
    def _y_label_text(self):
        return f"H, м {config.ALTITUDE_SYSTEM}"

    def draw_water_levels(self, morfostvor, ax: plt.subplot, x="Q", y="H", y_min=0):
        """Функция выводит на график ax отметку и линии пересечения
           x и y.

        Args:
            morfostvor (Morfostvor): Объект из которого необходимо брать данные.
            ax (plt.subplot): График для нанесения отметок.
            x (str, optional): Ось x. Defaults to 'Q'.
            y (str, optional): Ось y. Defaults to 'H'.
        """
        try:
            if config.HYDRAULIC_CURVE_LEVELS:
                for _, row in morfostvor.levels_result.iterrows():
                    x1, x2 = 0, row[x]
                    y1, y2 = row[y], row[y]

                    # Вывод значений округленных, проверка на содержание значений
                    try:
                        water_level_text = ax.text(
                            0.002,
                            row[y],
                            f"$P_{{{row['P']:.2g}\\%}} = {row[y]:{spec(COLUMNS.get(y, 'elevation'))}}$",
                            color=config.COLOR["water_level_text"],
                            fontsize=config.FONT_SIZE["water_level"],
                            weight="bold",
                            zorder=25,
                            alpha=0.9,
                        )

                        water_level_text.set_path_effects(
                            [
                                path_effects.Stroke(linewidth=3, foreground="white", alpha=0.8),
                                path_effects.Normal(),
                            ]
                        )

                    except ValueError:
                        water_level_text = ax.text(
                            0.002,
                            row[y],
                            f"${row['P']} = {row[y]:{spec(COLUMNS.get(y, 'elevation'))}}$",
                            color=config.COLOR["water_level_text"],
                            fontsize=config.FONT_SIZE["water_level"],
                            weight="bold",
                            zorder=25,
                            alpha=0.9,
                        )

                        water_level_text.set_path_effects(
                            [
                                path_effects.Stroke(linewidth=3, foreground="white", alpha=0.8),
                                path_effects.Normal(),
                            ]
                        )

                    ax.plot(
                        [x1, x2, x2, x2],
                        [y1, y2, y_min, y_min],
                        linestyle="-",
                        color="mediumturquoise",
                        marker="o",
                        linewidth=1,
                        markersize=1,
                    )
        except:
            print("Внимание! Вывод расчётных уровней на график не возможен!")

    def draw_curve(self, morfostvor, ax: plt.subplot, x="Q", y="УВ", smooth=False):
        """Отрисовка кривой на графике по заданным из морфоствора параметрам.

        Args:
            morfostvor (Morfostvor): Объект морфоствора из которого получаем данные
            ax (plt.subplot): Ось на которой строится график
            x (str, optional): Значения по оси x. Defaults to 'Q'.
            y (str, optional): Значения по оси y. Defaults to 'УВ'.
        """

        ax.xaxis.set_major_formatter(matplotlib.ticker.FormatStrFormatter(fmt(COLUMNS[x])))
        ax.yaxis.set_major_formatter(matplotlib.ticker.FormatStrFormatter(fmt(COLUMNS[y])))
        df = morfostvor.hydraulic_table
        df = df.reset_index(level=0)  # Переводим индекс уровня воды в столбец

        sectors = set(df.index)  # Удаляем дублирующиеся записи
        sectors.remove("Сумма")  # Удаляем запись суммирующего участка
        # Подписи размещаются только на сглаженных линиях, чтобы не загромождать график маркерами.
        label_lines = []

        # В режиме сглаживания исходные расчётные значения показываются только бледными маркерами.
        original_style = (
            {
                "marker": "o",
                "linestyle": "None",
                "markersize": 3,
                "alpha": config.HYDRAULIC_CURVE_RAW_POINTS_ALPHA,
                "markeredgewidth": 0,
                "markeredgecolor": "none",
            }
            if smooth
            else {}
        )
        ax.plot(
            df.loc[("Сумма"), x],
            df.loc[("Сумма"), y],
            label="_nolegend_" if smooth else "Общая",
            linewidth=3,
            color="red",
            **original_style,
        )
        if smooth:
            # Общая сглаженная кривая остаётся сплошной и подписывается исходным именем ряда.
            line = self._draw_smoothed_hydraulic_line(morfostvor, ax, "Сумма", x, y, "Общая", "red", 3, linestyle="-")
            if line is not None:
                label_lines.append(line)

        # Отрисовка кривых по участкам
        for sector in sectors:
            # Участки остаются пунктирными; их исходные узлы не создают отдельные элементы легенды.
            ax.plot(
                df.loc[(sector), x],
                df.loc[(sector), y],
                label="_nolegend_" if smooth else sector,
                color=self.sector_colors[sector],
                marker="o" if smooth else None,
                linestyle="None" if smooth else "--",
                markersize=3 if smooth else None,
                alpha=config.HYDRAULIC_CURVE_RAW_POINTS_ALPHA if smooth else 1.0,
                markeredgewidth=0 if smooth else None,
                markeredgecolor="none" if smooth else None,
            )
            if smooth:
                line = self._draw_smoothed_hydraulic_line(
                    morfostvor, ax, sector, x, y, sector, self.sector_colors[sector], 1.5, linestyle="--"
                )
                if line is not None:
                    label_lines.append(line)
        # Подписи на линиях
        try:
            # Маркеры исключены из подписей и легенды: для каждого ряда подписана только сглаженная линия.
            lines_to_label = label_lines if smooth else ax.get_lines()
            labelLines(lines_to_label, zorder=5, fontsize=12, shrink_factor=0.05)
        except:
            print("Внимание! Подписи на линиях не возможны!")

    @staticmethod
    def _draw_smoothed_hydraulic_line(morfostvor, ax, series_name, x, y, label, color, linewidth, linestyle):
        """Рисует сглаженную зависимость из отдельной таблицы без изменения расчётных данных."""
        smooth_table = morfostvor.smoothed_curve_tables.get((series_name.lower(), x, y))
        if smooth_table is None or smooth_table.empty:
            return None
        return ax.plot(
            smooth_table[x],
            smooth_table[y],
            label=label,
            color=color,
            linewidth=linewidth,
            linestyle=linestyle,
            zorder=5,
        )[0]

    def draw_legend(self, ax: plt.subplot):
        # Отрисовка легенды
        ax.legend(loc="lower right", fontsize=config.FONT_SIZE["legend"])


class GraphQWVH(GraphCurve):
    vertical_offset = [0, -0.08, -0.08]

    def __init__(self, morfostvor):
        self.morfostvor = morfostvor
        self._initialize_colors()
        self._initialize_figure()
        self._draw_graphs()

    def _initialize_colors(self):
        """Извлекает цвета секторов из morfostvor."""
        self.sector_colors = {sector.name: sector.color for sector in self.morfostvor.sectors}

    def _initialize_figure(self):
        """Создаёт фигуру и оси для трёх графиков."""
        self.fig, (self.ax1, self.ax2, self.ax3) = plt.subplots(
            1, 3, figsize=(16, 8), sharey=True, gridspec_kw={"wspace": -0.08}
        )
        plt.close(self.fig)
        self.fig.subplots_adjust(left=0.075, bottom=0.10, right=0.97, top=0.95)

    def _draw_graphs(self):
        """Отрисовывает три графика Q(H), W(H) и V(H)."""
        df = self._prepare_dataframe()

        graph_specs = [
            (self.ax1, "Q", "red", r"$Q=f(H), м³/сек$"),
            (self.ax2, "F", "green", r"$F=f(H), м²$"),
            (self.ax3, "V", "blue", r"$V=f(H), м/сек$"),
        ]

        for i, (ax, x, color, label) in enumerate(graph_specs):
            self._draw_graph(ax, df, x, color, label, self.vertical_offset[i])

        self.fig.legend(loc="upper center", ncols=6)

    def _draw_graph(self, ax, df, x, color, label, offset):
        """Отрисовка одного графика графика."""
        self.style_axis(ax, offset, label, color)
        ax.xaxis.set_major_formatter(matplotlib.ticker.FormatStrFormatter(fmt(COLUMNS[x])))

        # Подписи линий
        main_label = f"{x}_{{общ.}}"
        secondary_label = f"{x}_{{русл.}}"
        if ax == self.ax3:
            main_label = f"{x}_{{ср. общ.}}"
            secondary_label = f"{x}_{{ср. русл.}}"

        # Отрисовка линий
        self._plot_graph(ax, df, x, "УВ", "сумма", main_label, color, zorder=10, alpha=0.5)
        self._plot_graph(
            ax,
            df,
            x,
            "УВ",
            "русло",
            secondary_label,
            color,
            linestyle="--",
            linewidth=1,
            zorder=11,
        )

        # Отрисовка линий пересечений и подписей
        self._draw_water_levels_x(self.morfostvor, ax, x, "H", color, offset)
        self._draw_water_vertical_labels(self.morfostvor, ax, x, color, offset)

        if ax == self.ax1:
            self.ax1.set_ylabel(
                f"H, м {config.ALTITUDE_SYSTEM}",
                color="black",
                fontsize=config.FONT_SIZE["ax_label"],
                fontstyle="italic",
                weight="normal",
            )
            # Расположение подписи оси Y
            self.ax1.yaxis.set_label_coords(-0.18, 0.61)
            ax.tick_params(axis="y", which="both", color="black", labelcolor="black")
            ax.spines[["left"]].set_color("black")
            self._draw_water_horizontal_labels(self.morfostvor, ax, "H")

        else:
            ax.spines["left"].set_visible(False)
            ax.tick_params(which="both", axis="y", length=0, labelleft=False)

    def _prepare_dataframe(self):
        """Подготавливает и нормализует таблицу гидравлических данных."""
        df = self.morfostvor.hydraulic_table.reset_index(level=0)
        df.index = df.index.str.lower()
        return df

    def _draw_water_levels_x(
        self,
        morfostvor,
        ax: plt.subplot,
        x="Q",
        y="H",
        color="black",
        x_ax_v_offset=0,
    ):
        x_min = 0
        x_max = ax.get_xlim()[1]
        y_limits = ax.get_ylim()

        # Минимальное значение по оси Y кривых
        min_value = morfostvor.hydraulic_table.index.get_level_values(0).min()

        # Получаем текущие засечки оси y
        yticks = ax.get_yticks()

        # Фильтруем засечки, чтобы оставить только те, которые больше или равны min_value
        new_yticks = yticks[yticks >= min_value]

        # Удаляем первую засечку если она ниже оси X
        if new_yticks[0] < min_value:
            new_yticks = np.delete(new_yticks, 0)

        # Применяем новые основные засечки
        ax.set_yticks(new_yticks)

        # Скрываем все значения на оси y, которые меньше оси x
        ax.set_yticklabels([f"{y_tick:{spec('elevation')}}" if y_tick >= min_value else "" for y_tick in new_yticks])

        # Включаем основные засечки
        ax.minorticks_on()

        # Расстояние между засечками
        minor_tick_dist = (new_yticks[1] - new_yticks[0]) / 5

        # Определяем границы отрисовки засечек
        minor_tick_min_y = closest_upper_multiple(min_value, minor_tick_dist)
        minor_tick_max_y = new_yticks[-1]

        # Включаем вспомогательные засечки
        ax.set_yticks(np.arange(minor_tick_min_y, minor_tick_max_y, minor_tick_dist), minor=True)

        # Вычисляем фактическое положение оси X с учетом смещения
        x_ax_position_on_y = y_limits[0] + (y_limits[1] - y_limits[0]) * x_ax_v_offset

        # Принудительно устанавливаем y_limits так, чтобы ось X не обрезалась
        ax.set_ylim(min(y_limits[0], x_ax_position_on_y), y_limits[1])

        # Сдвигаем ось X выше, чтобы вертикальные линии доходили до неё
        ax.spines["bottom"].set_position(("data", x_ax_position_on_y))

        # Обрезаем линию оси Y ниже оси X
        clip_rect = patches.Rectangle(
            (-1e6, x_ax_position_on_y),  # Координаты (широкий прямоугольник слева)
            2e6,  # Ширина (очень большая, чтобы покрыть всю область)
            1e6,  # Высота (очень большая вверх)
            transform=ax.transData,  # Учитываем систему координат оси
            clip_on=False,  # Обрезаем только элементы оси
        )
        ax.spines["left"].set_clip_path(clip_rect)

        # Отрисовка линий
        for _, row in morfostvor.levels_result.iterrows():
            if x == "V":
                x_max = row[x]

            x1, x2 = x_min, x_max
            y1, y2 = row[y], row[y]

            # Горизонтальная линия
            ax.plot(
                [x1, x2],
                [y1, y2],
                linestyle="-",
                color="lightgray",
                linewidth=1,
                markersize=1,
                zorder=1,
            )

            # Вертикальная линия
            ax.plot(
                [row[x], row[x]],
                [y2, x_ax_position_on_y],
                linestyle="-",
                color=color,
                marker="o",
                linewidth=1,
                markersize=4,
                alpha=0.3,
                zorder=1,
            )

    def _draw_water_horizontal_labels(
        self,
        morfostvor,
        ax: plt.subplot,
        y_col="H",
    ):
        # Отрисовка подписей отметок по расчетным обеспеченностям
        x_lim = ax.get_xlim()
        y_lim = ax.get_ylim()
        step_x = (x_lim[-1] - x_lim[0]) / 10
        step_y = (y_lim[-1] - y_lim[0]) / 10

        for _, row in morfostvor.levels_result.iterrows():
            x = step_x / 5
            y = row[y_col] + step_y / 20

            # Вывод значений округленных, проверка на содержание значений
            try:
                water_level_text = ax.text(
                    x,
                    y,
                    f"$P_{{{row['P']:.2g}\\%}}={row[y_col]:{spec(COLUMNS.get(y_col, 'elevation'))}}$",
                    color="gray",
                    fontsize=9,
                    weight="black",
                    alpha=0.8,
                    zorder=25,
                )

                water_level_text.set_path_effects(
                    [
                        path_effects.Stroke(linewidth=3, foreground="white", alpha=0.55),
                        path_effects.Normal(),
                    ]
                )

            except ValueError:
                water_level_text = ax.text(
                    x,
                    y,
                    f"${row['P']} = {row[y_col]:{spec(COLUMNS.get(y_col, 'elevation'))}}$",
                    color="gray",
                    fontsize=9,
                    weight="black",
                    alpha=0.8,
                    zorder=16,
                )

                water_level_text.set_path_effects(
                    [
                        path_effects.Stroke(
                            linewidth=2,
                            foreground="white",  # , alpha=0.8
                        ),
                        path_effects.Normal(),
                    ]
                )

    def _draw_water_vertical_labels(
        self,
        morfostvor,
        ax: plt.subplot,
        x_col="Q",
        color="black",
        x_ax_v_offset=0.0,
    ):
        # Отрисовка подписей параметров по расчетным обеспеченностям
        x_lim = ax.get_xlim()
        y_lim = ax.get_ylim()
        step_x = (x_lim[-1] - x_lim[0]) / 10
        step_y = (y_lim[-1] - y_lim[0]) / 10

        # Вычисляем фактическое положение оси X с учетом смещения
        x_ax_position_on_y = y_lim[0] + (y_lim[1] - y_lim[0]) * x_ax_v_offset - step_y * 10 * x_ax_v_offset

        for _, row in morfostvor.levels_result.iterrows():
            x = row[x_col]
            y = x_ax_position_on_y

            # Вывод значений округленных, проверка на содержание значений
            try:
                water_level_text = ax.text(
                    x + step_x / 25,
                    y + step_y / 5,
                    f"$P_{{{row['P']:.2g}\\%}}={row[x_col]:{spec(COLUMNS.get(x_col, 'elevation'))}}$",
                    color=color,
                    fontsize=9,
                    weight="black",
                    alpha=0.8,
                    zorder=25,
                    rotation="vertical",
                    ha="left",
                )

                water_level_text.set_path_effects(
                    [
                        path_effects.Stroke(linewidth=4, foreground="white", alpha=0.9),
                        path_effects.Normal(),
                    ]
                )

            except ValueError:
                water_level_text = ax.text(
                    x + step_x / 25,
                    y + step_y / 8,
                    f"${row['P']} = {row[x_col]:{spec(COLUMNS.get(x_col, 'elevation'))}}$",
                    color=color,
                    fontsize=9,
                    weight="black",
                    alpha=0.8,
                    zorder=25,
                    rotation="vertical",
                    ha="left",
                )

                water_level_text.set_path_effects(
                    [
                        path_effects.Stroke(linewidth=4, foreground="white", alpha=0.9),
                        path_effects.Normal(),
                    ]
                )

    def _plot_graph(self, ax, df, x_col, y_col, sector_name="сумма", label="", color="b", **kwargs):
        try:
            original_x = df.loc[(sector_name), x_col]
            original_y = df.loc[(sector_name), y_col]
            if self.morfostvor.curves_smoothed:
                # Исходные точки остаются на графике, но не дублируют подпись сглаженной линии.
                ax.plot(
                    original_x,
                    original_y,
                    label="_nolegend_",
                    color=color,
                    marker="o",
                    linestyle="None",
                    markersize=3,
                    alpha=config.HYDRAULIC_CURVE_RAW_POINTS_ALPHA,
                    markeredgewidth=0,
                    markeredgecolor="none",
                    zorder=kwargs.get("zorder", 10) - 1,
                )
                smooth_table = self.morfostvor.smoothed_curve_tables.get((sector_name.lower(), x_col, y_col))
                if smooth_table is not None and not smooth_table.empty:
                    ax.plot(
                        smooth_table[x_col],
                        smooth_table[y_col],
                        label=rf"${label}$",
                        color=color,
                        **kwargs,
                    )
                else:
                    ax.plot(original_x, original_y, label=rf"${label}$", color=color, **kwargs)
            else:
                ax.plot(
                    original_x,
                    original_y,
                    label=rf"${label}$",
                    color=color,
                    **kwargs,
                )
        except KeyError:
            print(f"Нет данных по участку: {sector_name}")

    # Функция для стилизации графиков
    @staticmethod
    def style_axis(ax, x_ax_v_offset, x_label, color):
        ax.spines[["top", "right"]].set_visible(False)
        ax.spines["bottom"].set_position(("axes", x_ax_v_offset))
        ax.spines[["bottom", "left"]].set_linewidth(config.LINE_WIDTH["ax_border"])
        ax.spines[["bottom", "left"]].set_color(color)

        ax.set_facecolor("none")
        ax.grid(False)
        ax.minorticks_on()

        ax.tick_params(
            which="both",
            direction="out",
            width=2,
            length=5,
            pad=config.PADDING["ax_tick_labels"],
            labelsize=config.FONT_SIZE["ax_major"],
            labelcolor=color,
            colors=color,
        )

        ax.tick_params(which="minor", width=1.5, length=3)
        ax.xaxis.set_tick_params(labelcolor=color)
        ax.set_xlabel(
            x_label,
            color=color,
            fontsize=config.FONT_SIZE["ax_label"],
            fontstyle="italic",
            weight="normal",
        )
        ax.margins(0.0)


@dataclass
class GraphQHV(GraphCurve):
    # Номер рисунка
    _fig_num = 2
    _fig_size = (16.5, 9)
    # Подписи осей
    _x_label_text = "Q, м³/с"
    _y2_label_text = "V, м/с"
    _ax_title_text = "Гидравлическая кривая Q=f(H) с наложением Q=f(V)"

    def _initialize_axes(self):
        super()._initialize_axes()
        self.ax_secondary = self.ax.twinx()

    def draw_curve(self, morfostvor, ax: plt.subplot, ax_secondary, x="Q", y="УВ", yy="V"):
        """Отрисовка кривой на графике по заданным из морфоствора параметрам.

        Args:
            morfostvor (Morfostvor): Объект морфоствора из которого получаем данные
            ax (plt.subplot): Ось на которой строится график
            x (str, optional): Значения по оси x. Defaults to 'Q'.
            y (str, optional): Значения по оси y. Defaults to 'УВ'.
            yy (str, optional): Вторые значения по оси y. Defaults to 'V'.
        """

        ax.xaxis.set_major_formatter(matplotlib.ticker.FormatStrFormatter(fmt(COLUMNS[x])))
        ax.yaxis.set_major_formatter(matplotlib.ticker.FormatStrFormatter(fmt(COLUMNS[y])))
        df = morfostvor.hydraulic_table
        df = df.reset_index(level=0)  # Переводим индекс уровня воды в столбец

        sectors = set(df.index)  # Удаляем дублирующиеся записи
        sectors.remove("Сумма")  # Удаляем запись суммирующего участка

        ax_secondary.set_label(self._y2_label_text)

        # На обоих графиках совмещённого рисунка повторяем общий режим показа точек и сглаженных линий.
        sum_x = df.loc[("Сумма"), x]
        sum_y = df.loc[("Сумма"), y]
        sum_v = df.loc[("Сумма"), yy]
        if self.morfostvor.curves_smoothed:
            ax.plot(
                sum_x,
                sum_y,
                label="_nolegend_",
                color="red",
                marker="o",
                linestyle="None",
                alpha=config.HYDRAULIC_CURVE_RAW_POINTS_ALPHA,
                markeredgewidth=0,
                markeredgecolor="none",
            )
            ax_secondary.plot(
                sum_x,
                sum_v,
                label="_nolegend_",
                color="navy",
                marker="o",
                linestyle="None",
                alpha=config.HYDRAULIC_CURVE_RAW_POINTS_ALPHA,
                markeredgewidth=0,
                markeredgecolor="none",
            )
            smooth_qh = morfostvor.smoothed_curve_tables.get(("сумма", x, y))
            smooth_qv = morfostvor.smoothed_curve_tables.get(("сумма", x, yy))
            if smooth_qh is not None and not smooth_qh.empty:
                ax.plot(smooth_qh[x], smooth_qh[y], label="Сумма", linewidth=3, color="red")
            if smooth_qv is not None and not smooth_qv.empty:
                ax_secondary.plot(smooth_qv[x], smooth_qv[yy], label="Сумма", linewidth=3, color="navy", linestyle="-.")
        else:
            ax.plot(sum_x, sum_y, label="Сумма", linewidth=3, color="red")
            ax_secondary.plot(sum_x, sum_v, label="Сумма", linewidth=3, color="navy", linestyle="-.")

        ax_secondary.set_ylim(df.loc[("Сумма"), yy].min(), df.loc[("Сумма"), yy].max() + 0.5)

        # Отрисовка кривых по участкам
        for sector in sectors:
            sector_x = df.loc[(sector), x]
            sector_y = df.loc[(sector), y]
            if self.morfostvor.curves_smoothed:
                ax.plot(
                    sector_x,
                    sector_y,
                    label="_nolegend_",
                    color=self.sector_colors[sector],
                    marker="o",
                    linestyle="None",
                    alpha=config.HYDRAULIC_CURVE_RAW_POINTS_ALPHA,
                    markeredgewidth=0,
                    markeredgecolor="none",
                )
                smooth_sector = morfostvor.smoothed_curve_tables.get((sector.lower(), x, y))
                if smooth_sector is not None and not smooth_sector.empty:
                    ax.plot(
                        smooth_sector[x],
                        smooth_sector[y],
                        "--",
                        label=sector,
                        color=self.sector_colors[sector],
                    )
            else:
                ax.plot(sector_x, sector_y, "--", label=sector, color=self.sector_colors[sector])

        # Отрисовка легенды
        ax.legend(
            loc="lower right",
            fontsize=config.FONT_SIZE["legend"],
            title="Q = f(H)",
            title_fontsize=14,
        )
        ax_secondary.legend(fontsize=config.FONT_SIZE["legend"], title="Q = f(V)", title_fontsize=14)

        # Настраиваем границы и толщину линий границ
        ax_secondary.spines["top"].set_linewidth(config.LINE_WIDTH["ax_border"])
        ax_secondary.spines["right"].set_linewidth(config.LINE_WIDTH["ax_border"])
        ax_secondary.spines["left"].set_visible(False)
        ax_secondary.spines["bottom"].set_visible(False)

        # Включаем отображение второстепенных засечек на осях
        ax_secondary.minorticks_on()

        # Устанавливаем параметры засечек на основных осях
        ax_secondary.tick_params(
            which="major",
            direction="out",
            width=2,
            length=5,
            pad=config.PADDING["ax_tick_labels"],
            labelcolor=config.COLOR["ax_value_text"],
            labelsize=config.FONT_SIZE["ax_major"],
        )

        ax_secondary.tick_params(
            which="minor",
            direction="out",
            width=1.5,
            length=3.5,
            pad=config.PADDING["ax_tick_labels"],
            labelcolor=config.COLOR["ax_value_text"],
            labelsize=config.FONT_SIZE["ax_minor"],
        )

        # Устанавливаем параметры подписей осей
        ax_secondary.set_ylabel(
            self._y2_label_text,
            color=config.COLOR["ax_label_text"],
            fontsize=config.FONT_SIZE["ax_label"],
            fontstyle="italic",
        )
        ax_secondary.yaxis.set_label_coords(1.05, 0.5)

        # Устанавливает параметры вывода значений осей
        ax_secondary.yaxis.set_major_formatter(matplotlib.ticker.FormatStrFormatter(fmt("speed")))

        # Устанавливаем отступы в графиках
        ax_secondary.margins(0.025)

    def draw(self):
        y_min = min(self.morfostvor.hydraulic_table.reset_index(0).loc["Сумма"].reset_index(drop=True)["УВ"])
        self.draw_curve(self.morfostvor, self.ax, self.ax_secondary, "Q", "УВ", "V")
        self.draw_water_levels(self.morfostvor, self.ax, "Q", "H", y_min)


@dataclass
class GraphQH(GraphCurve):
    # Номер рисунка
    _fig_num = 3
    _fig_size = (16.5, 9)
    # Подписи осей
    _x_label_text = "Q, м³/с"
    _ax_title_text = "Гидравлическая кривая Q=f(H)"

    def draw(self):
        y_min = min(self.morfostvor.hydraulic_table.reset_index(0).loc["Сумма"].reset_index(drop=True)["УВ"])
        self.draw_curve(self.morfostvor, self.ax, "Q", "УВ", smooth=self.morfostvor.curves_smoothed)
        self.draw_water_levels(self.morfostvor, self.ax, "Q", "H", y_min)
        self.draw_legend(self.ax)


@dataclass
class GraphQV(GraphCurve):
    # Номер рисунка
    _fig_num = 4
    _fig_size = (16.5, 9)
    # Подписи осей
    _x_label_text = "Q, м³/с"
    _y_label_text = "V, м/c"
    _ax_title_text = "Кривая скоростей V=f(Q)"

    def draw(self):
        self.draw_curve(self.morfostvor, self.ax, "Q", "V", smooth=self.morfostvor.curves_smoothed)
        self.draw_water_levels(self.morfostvor, self.ax, "Q", "V")
        self.draw_legend(self.ax)


@dataclass
class GraphVH(GraphCurve):
    # Номер рисунка
    _fig_num = 6
    _fig_size = (16.5, 9)
    # Подписи осей
    _x_label_text = "V, м/c"
    _ax_title_text = "Кривая скоростей V=f(H)"

    def draw(self):
        self.draw_curve(self.morfostvor, self.ax, "V", "УВ", smooth=self.morfostvor.curves_smoothed)
        y_min = self.ax.get_ylim()[0]
        # self.draw_water_levels(self.morfostvor, self.ax, "V", "H", y_min=y_min, )
        self.draw_legend(self.ax)


@dataclass
class GraphFH(GraphCurve):
    # Номер рисунка
    _fig_num = 7
    _fig_size = (16.5, 9)
    # Подписи осей
    _x_label_text = "F, м²"
    _ax_title_text = "Кривая площадей F=f(H)"

    def draw(self):
        self.draw_curve(self.morfostvor, self.ax, "F", "УВ", smooth=self.morfostvor.curves_smoothed)
        # self.draw_water_levels(self.morfostvor, self.ax, "F", "УВ")
        self.draw_legend(self.ax)


@dataclass
class GraphQF(GraphCurve):
    # Номер рисунка
    _fig_num = 5
    _fig_size = (16.5, 9)
    # Подписи осей
    _x_label_text = "Q, м³/с"
    _y_label_text = "F, м²"
    _ax_title_text = "Кривая площадей F=f(Q)"

    def draw(self):
        self.draw_curve(self.morfostvor, self.ax, "Q", "F", smooth=self.morfostvor.curves_smoothed)
        self.draw_water_levels(self.morfostvor, self.ax, "Q", "F")
        self.draw_legend(self.ax)


def style_profile_axes(axis, title):
    """Общее оформление осей поперечного и продольного профилей."""
    if config.GRAPHICS_TITLES:
        axis.set_title(title, color=config.COLOR["title_text"], fontsize=config.FONT_SIZE["title"], y=1.1)

    axis.spines[["top", "right"]].set_visible(False)
    for side in ("left", "bottom"):
        axis.spines[side].set_linewidth(config.LINE_WIDTH["ax_border"])

    axis.grid(True, which="both")
    axis.minorticks_on()
    for which, width, length in (("major", 2, 5), ("minor", 1.5, 3)):
        axis.tick_params(
            which=which, direction="out", width=width, length=length,
            pad=config.PADDING["ax_profile_tick_labels"],
            labelcolor=config.COLOR["ax_label_text"], labelsize=config.FONT_SIZE[f"ax_{which}"],
        )

    axis.set_ylabel(
        f"H, м {config.ALTITUDE_SYSTEM}", color=config.COLOR["ax_label_text"],
        fontsize=config.FONT_SIZE["ax_label"], fontstyle="italic", rotation="horizontal",
    )
    axis.yaxis.set_label_coords(-0.03, 1.03)
    axis.yaxis.set_major_formatter(matplotlib.ticker.FormatStrFormatter(fmt("elevation")))
    for which, color in (("major", "ax_grid"), ("minor", "ax_grid_sub")):
        axis.grid(which=which, color=config.COLOR[color], linestyle=":", linewidth=1, alpha=0.9, zorder=0)
    axis.set_axisbelow(True)


@dataclass
class GraphProfile(Graph):
    _fig_size = config.PROFILE_SIZE

    footers_num: int = 0
    _footer_y: int = 0
    scour_elevation: float | None = None

    def _initialize_axes(self):
        # Профиль состоит из нескольких осей, поэтому создаём их отдельно для каждого створа.
        self.fig = plt.figure(figsize=self._fig_size)
        grid = gridspec.GridSpec(80, 3, figure=self.fig)
        self.ax_top = self.fig.add_subplot(grid[0, :], frame_on=False)
        self.ax = self.fig.add_subplot(grid[1:57, :])
        self.ax_bottom = self.fig.add_subplot(grid[57:, :])
        self.ax_bottom_overlay = self.fig.add_subplot(grid[57:, :], frame_on=False)

    def __post_init__(self):
        self._initialize_axes()
        plt.close(self.fig)

        # Добавляем в список границ максимальную и минимальную отметки
        self._y_limits.append(max(self.morfostvor.y))
        self._y_limits.append(min(self.morfostvor.y))

        self._update_limit()
        self.set_style()

        self.draw_profile_footer()
        self.draw_sectors()
        self.draw_profile_bottom()

    def draw_profile_bottom(self):
        """
        Отрисовка дна профиля.

        :return: Отрисовывает дно профиля на графике ax_profile.
        """
        if config.PROFILE_SECTOR_BOTTOM_LINE is False:
            self.ax.plot(
                self.morfostvor.x,
                self.morfostvor.y,
                color=config.COLOR["profile_bottom"],
                linewidth=config.LINE_WIDTH["profile_bottom"],
                linestyle="solid",
                zorder=10,
            )

    def draw_profile_footer(self):
        """
        Отрисовка подвала с информацией о профиле.

            :param self:
        """
        hs = 10  # Стандартная высота ячейки подвала
        hs_small = 7.5  # Уменьшенная высота ячейки подвала
        hs_big = 13  # Увеличенная высота ячейки подвала
        x1 = self.morfostvor.x[0]
        x2 = self.morfostvor.x[-1]

        def __draw_borders(x1, x2, y_top, y_bot):
            # Верхняя граница
            self.ax_bottom_overlay.plot(
                (x1, x2),
                (y_top, y_top),
                color=config.COLOR["border"],
                linewidth=config.LINE_WIDTH["profile_bottom"],
                linestyle="solid",
            )

            # Нижняя граница
            self.ax_bottom_overlay.plot(
                (x1, x2),
                (y_bot, y_bot),
                color=config.COLOR["border"],
                linewidth=config.LINE_WIDTH["profile_bottom"],
                linestyle="solid",
            )

        def __draw_label(x2, y_mid, label):
            self.ax_bottom_overlay.text(
                x2,
                y_mid,
                "   " + label,
                color=config.COLOR["bottom_text_secondary"],
                fontsize=config.FONT_SIZE["bottom_description"],
                horizontalalignment="left",
                verticalalignment="center",
            )

        def __draw_sectors(morfostvor, parameter, y_mid, y_bot, y_top):
            i = 0
            # Цикл по участкам
            for sector in morfostvor.sectors:
                x = morfostvor.x[sector.start_point]
                x1 = morfostvor.x[sector.end_point]

                x_mid = x1 - ((x1 - x) / 2)
                # Подписи коэффициентов шероховатости по участкам
                value = getattr(sector, parameter)
                if value is np.nan:
                    value = 0
                try:
                    self.ax_bottom.text(
                        x_mid,
                        y_mid,
                        display(value, COLUMNS[parameter]),
                        gid=f"dxf_elevation:{value:.2f}" if parameter == "depth" else None,
                        color=config.COLOR["bottom_text"],
                        fontsize=config.FONT_SIZE["bottom_main"],
                        verticalalignment="center",
                        horizontalalignment="center",
                    )

                except ValueError:
                    raise (
                        "\nОшибка в указании параметров участков (коэффициент шероховатости \
                        или разделение на участки). Проверить данные."
                    )

                # Разделители коэффициентов шероховатости
                # Левая граница
                self.ax_bottom.plot(
                    (x, x),
                    (y_bot, y_top),
                    color=config.COLOR["border"],
                    linewidth=config.LINE_WIDTH["profile_footer_divider"],
                    linestyle="solid",
                    alpha=config.TRANSPARENCY["profile_footer_divider"],
                )

                # Отрисовка правой границы на последнем участке
                if i == len(morfostvor.sectors) - 1:
                    # Правая граница
                    self.ax_bottom.plot(
                        (x1, x1),
                        (y_bot, y_top),
                        color=config.COLOR["border"],
                        linewidth=config.LINE_WIDTH["profile_footer_divider"],
                        linestyle="solid",
                        alpha=config.TRANSPARENCY["profile_footer_divider"],
                    )
                i += 1

        def setup_box():
            y_top = self._footer_y

            # Технический разделитель (для увеличения размера границ)
            self.ax_bottom_overlay.plot((x1, x2), (y_top, y_top), alpha=0, color="red")

            self.ax_bottom.plot((x1, x1), (0, y_top), alpha=0, color="red")

        def draw_pk():
            """Отрисовывает нижнюю границу для ПК в подвале,
            сами значения ПК отрисовываются отдельно
            """
            y_bot = self._footer_y
            y_top = self._footer_y + hs
            self._footer_y = y_top
            y_mid = y_top - ((y_top - y_bot) / 2)
            x2 = self.morfostvor.x[-1]

            # Подпись ячейки
            label = "Пикеты"
            __draw_label(x2, y_mid, label)

            self.ax_bottom_overlay.plot(
                (x1, x2),
                (y_bot, y_bot),
                color=config.COLOR["border"],
                linewidth=config.LINE_WIDTH["profile_footer_divider"],
                linestyle="solid",
                alpha=config.TRANSPARENCY["profile_footer_divider"],
            )

        # Ширина в типографских пунктах с учётом полей оси, независимо от DPI.
        width = self.ax_bottom.get_position().width * self.fig.get_figwidth() * 72
        span = (x2 - x1) * (1 + 2 * self.ax_bottom.margins()[0])
        points_per_meter = width / span if span > 0 else 0

        def draw_h():
            hs = hs_big
            y_bot = self._footer_y
            y_top = self._footer_y + hs
            self._footer_y = y_top
            y_mid = y_top - ((y_top - y_bot) / 2)
            x2 = self.morfostvor.x[-1]
            # Длина вертикальной засечки
            divider_length = 1

            # Подпись ячейки
            label = "Отм. земли"
            __draw_label(x2, y_mid, label)
            __draw_borders(x1, x2, y_top, y_bot)

            last_visible = None
            for x, y in zip(self.morfostvor.x, self.morfostvor.y):
                # В DXF близкие отметки раздвигаются после выбора масштаба.
                compact = (last_visible is not None and
                           (x - last_visible) * points_per_meter < 1.3 * config.FONT_SIZE["bottom_small"])
                if not compact:
                    last_visible = x

                # Подписи отметок
                self.ax_bottom.text(
                    x,
                    y_mid,
                    f"{y:{spec('elevation')}}",
                    gid=f"dxf_ground:{y:.2f}", visible=not compact,
                    color=config.COLOR["bottom_text"],
                    fontsize=config.FONT_SIZE["bottom_small"],
                    verticalalignment="center",
                    horizontalalignment="center",
                    rotation="vertical",
                )

                # засечка низ
                self.ax_bottom.plot(
                    (x, x),
                    (y_top, y_top - divider_length),
                    gid="dxf_ground_tick", visible=not compact,
                    color=config.COLOR["border"],
                    linewidth=config.LINE_WIDTH["profile_footer_divider"],
                    linestyle="solid",
                    alpha=config.TRANSPARENCY["profile_footer_divider"],
                )

                # засечки
                self.ax_bottom.plot(
                    (x, x),
                    (y_bot, y_bot + divider_length),
                    gid="dxf_ground_tick", visible=not compact,
                    color=config.COLOR["border"],
                    linewidth=config.LINE_WIDTH["profile_footer_divider"],
                    linestyle="solid",
                    alpha=config.TRANSPARENCY["profile_footer_divider"],
                )

            self.footers_num += 1

        def draw_dist():
            y_bot = self._footer_y
            y_top = self._footer_y + hs
            self._footer_y = y_top
            y_mid = y_top - ((y_top - y_bot) / 2)

            x1 = self.morfostvor.x[0]
            x2 = self.morfostvor.x[-1]

            # Подпись ячейки
            label = "Расстояние"
            __draw_borders(x1, x2, y_top, y_bot)
            __draw_label(x2, y_mid, label)

            measure = TextToPath()
            font = FontProperties(size=config.FONT_SIZE["bottom_main"])
            for i, x in enumerate(self.morfostvor.x):
                # Разделители расстояний между точками
                self.ax_bottom.plot(
                    (x, x),
                    (y_bot, y_top),
                    color=config.COLOR["border"],
                    linewidth=config.LINE_WIDTH["profile_footer_divider"],
                    linestyle="solid",
                    alpha=config.TRANSPARENCY["profile_footer_divider"],
                )

                # Подписи расстояний между точками
                if i < len(self.morfostvor.x) - 1:
                    distance = self.morfostvor.x[i + 1] - x
                    label = display(distance, "station")
                    available = distance * points_per_meter
                    text_width = measure.get_text_width_height_descent(label, font, False)[0]
                    vertical = text_width + 3 > available
                    size = config.FONT_SIZE["bottom_small" if vertical else "bottom_main"]
                    self.ax_bottom.text(
                        x + distance / 2,
                        y_mid,
                        label,
                        rotation=90 if vertical else 0,
                        visible=available >= 1.3 * size,
                        color=config.COLOR["bottom_text"],
                        fontsize=size,
                        verticalalignment="center",
                        horizontalalignment="center",
                    )

            self.footers_num += 1

        def draw_rough():
            hs = hs_small
            y_bot = self._footer_y
            y_top = self._footer_y + hs
            self._footer_y = y_top
            y_mid = y_top - ((y_top - y_bot) / 2)

            x1 = self.morfostvor.x[0]
            x2 = self.morfostvor.x[-1]

            label = "Коэфф. n"
            __draw_borders(x1, x2, y_top, y_bot)
            __draw_label(x2, y_mid, label)
            __draw_sectors(self.morfostvor, "roughness", y_mid, y_bot, y_top)
            self.footers_num += 1

        def draw_depth():
            hs = hs_small
            y_bot = self._footer_y
            y_top = self._footer_y + hs
            self._footer_y = y_top
            y_mid = y_top - ((y_top - y_bot) / 2)

            x1 = self.morfostvor.x[0]
            x2 = self.morfostvor.x[-1]

            label = "$H_{ср}$ при РУВВ"
            __draw_borders(x1, x2, y_top, y_bot)
            __draw_label(x2, y_mid, label)
            __draw_sectors(self.morfostvor, "depth", y_mid, y_bot, y_top)
            self.footers_num += 1

        def draw_speed():
            hs = hs_small
            y_bot = self._footer_y
            y_top = self._footer_y + hs
            self._footer_y = y_top
            y_mid = y_top - ((y_top - y_bot) / 2)

            x1 = self.morfostvor.x[0]
            x2 = self.morfostvor.x[-1]

            label = "$V_{ср}$ при РУВВ"
            __draw_borders(x1, x2, y_top, y_bot)
            __draw_label(x2, y_mid, label)
            __draw_sectors(self.morfostvor, "speed", y_mid, y_bot, y_top)
            self.footers_num += 1

        def draw_area():
            hs = hs_small
            y_bot = self._footer_y
            y_top = self._footer_y + hs
            self._footer_y = y_top
            y_mid = y_top - ((y_top - y_bot) / 2)

            x1 = self.morfostvor.x[0]
            x2 = self.morfostvor.x[-1]

            label = "$F$ при РУВВ"
            __draw_borders(x1, x2, y_top, y_bot)
            __draw_label(x2, y_mid, label)
            __draw_sectors(self.morfostvor, "area", y_mid, y_bot, y_top)
            self.footers_num += 1

        def draw_consumption():
            hs = hs_small
            y_bot = self._footer_y
            y_top = self._footer_y + hs
            self._footer_y = y_top
            y_mid = y_top - ((y_top - y_bot) / 2)

            x1 = self.morfostvor.x[0]
            x2 = self.morfostvor.x[-1]

            label = "$Q$ при РУВВ"
            __draw_borders(x1, x2, y_top, y_bot)
            __draw_label(x2, y_mid, label)
            __draw_sectors(self.morfostvor, "consumption", y_mid, y_bot, y_top)
            self.footers_num += 1

        def draw_situation():
            y_bot = self._footer_y
            y_top = self._footer_y + hs
            self._footer_y = y_top
            y_mid = y_top - ((y_top - y_bot) / 2)

            x1 = self.morfostvor.x[0]
            x2 = self.morfostvor.x[-1]

            # Подпись ряда
            label = "Ситуация"
            __draw_label(x2, y_mid, label)
            __draw_borders(x1, x2, y_top, y_bot)

            for sector in self.morfostvor.situation:
                x1 = self.morfostvor.x[sector.start_point]
                x2 = self.morfostvor.x[sector.end_point]
                x_mid = x2 - ((x2 - x1) / 2)

                # Отрисовка прямоугольника с заливкой
                if config.SITUATION_COLORS:
                    self.ax_bottom.add_patch(
                        Rectangle(
                            (x1, y_bot),
                            (x2 - x1),
                            hs,
                            facecolor=sector.get_color(),
                            fill=True,
                        )
                    )

                # Определение толщины и типа вертикальных линий
                if sector.is_water(sector.type):
                    linestyle = "solid"
                else:
                    linestyle = "--"

                linewidth = config.LINE_WIDTH["profile_footer_divider"]
                alpha = config.TRANSPARENCY["profile_footer_divider_situation"]

                # Подпись в ситуации
                self.ax_bottom.text(
                    x_mid,
                    y_mid,
                    f"{sector.type}",
                    style="italic",
                    color=config.COLOR["bottom_text"],
                    fontsize=config.FONT_SIZE["bottom_medium"],
                    verticalalignment="center",
                    horizontalalignment="center",
                )

                # Левая граница
                self.ax_bottom.plot(
                    (x1, x1),
                    (y_bot, y_top),
                    color=config.COLOR["border"],
                    linewidth=linewidth,
                    linestyle=linestyle,
                    alpha=alpha,
                )

                # Правая граница
                self.ax_bottom.plot(
                    (x2, x2),
                    (y_bot, y_top),
                    color=config.COLOR["border"],
                    linewidth=linewidth,
                    linestyle=linestyle,
                    alpha=alpha,
                )

            # Отрисовка границ специальными линиями
            for border in self.morfostvor.situation_borders:
                xb1 = self.morfostvor.x[border.point]
                n = 5  # Количество маркеров
                xb = self.morfostvor.x[border.point] * np.ones(n)
                yb = np.linspace(y_bot, y_top - 1.5, n)

                linesymbol = 9 if border.marker_direction() == "right" else 8

                # Маркеры
                self.ax_bottom.plot(
                    xb,
                    yb,
                    linestyle="None",
                    marker=linesymbol,
                    color=(0.0, 0.0, 0, 0),
                    ms=8,
                    mfc=(0.0, 0.0, 0, 1),
                    mec=(0, 0, 0, 1),
                    clip_on=True,
                )

                # Линия
                self.ax_bottom.plot((xb1, xb1), (y_bot, y_top), ls="solid", lw=2, color=(0.0, 0.0, 0, 1))
            self.footers_num += 1

        draw_situation()
        draw_consumption()
        draw_depth()
        draw_speed()
        # draw_area()
        draw_rough()
        draw_dist()
        draw_h()
        draw_pk()
        setup_box()

    def draw_sectors(self):
        """
        Отрисовка различной информации связанной с участками профиля.

        :param fill: [bool] - заливка полигонов участков на профиле соответствующими цветами
        :param bottom: [bool] - заливка линии дна соответствующими участкам цветами
        :param label: [bool] - отрисовка названий участков,
        их длин и стрелок обозначающих границы участков
        :return: Отрисовка графической информации по участкам профиля на графике ax_profile.
        """

        h_max = np.floor(max(self.morfostvor.y)) + 1

        for sector in self.morfostvor.sectors:
            points = []

            for i in range(len(sector.coord[0])):
                points.append((sector.coord[0][i], sector.coord[1][i]))

            points.insert(0, (sector.coord[0][0], h_max))
            points.append((sector.coord[0][-1], h_max))

            polygon = matplotlib.patches.Polygon(points, alpha=0.04, linestyle="--", label=sector.name)
            polygon.set_color(sector.color)

            # Подписи названий и длин участков со стрелками
            if config.PROFILE_SECTOR_LABEL:
                p0 = 1
                p1 = 2
                p3 = 3

                # Расчёт середины участка (для центровки текста)
                cent_x = sector.coord[0][-1] - ((sector.coord[0][-1] - sector.coord[0][0]) / 2)

                # Вывод ширины участка
                self.ax_top.text(
                    cent_x,
                    p1,
                    f"{display(sector.length, 'width')} м",
                    color=config.COLOR["sector_text"],
                    verticalalignment="center",
                    horizontalalignment="center",
                    bbox={
                        "facecolor": "white",
                        "edgecolor": "white",
                        "alpha": 1,
                        "pad": 2.5,
                    },
                )

                self.ax_top.text(
                    cent_x,
                    6,
                    sector.name,
                    color=config.COLOR["sector_text"],
                    verticalalignment="center",
                    horizontalalignment="center",
                )

                # Вывод разделителя участков профиля
                self.ax_top.plot(
                    [sector.coord[0][0], sector.coord[0][0]],
                    [p0, p3],
                    color=config.COLOR["sector_line"],
                    linestyle="-",
                    linewidth=config.LINE_WIDTH["sector_line"],
                )  # Горизонтальная слева

                self.ax_top.plot(
                    [sector.coord[0][-1], sector.coord[0][-1]],
                    [p0, p3],
                    color=config.COLOR["sector_line"],
                    linestyle="-",
                    linewidth=config.LINE_WIDTH["sector_line"],
                )  # Горизонтальная справа

                self.ax_top.plot(
                    [sector.coord[0][0], cent_x],
                    [p1, p1],
                    color=config.COLOR["sector_line"],
                    linestyle="-",
                    linewidth=config.LINE_WIDTH["sector_line"],
                )  # Вертикальная слева

                self.ax_top.plot(
                    [cent_x, sector.coord[0][-1]],
                    [p1, p1],
                    color=config.COLOR["sector_line"],
                    linestyle="-",
                    linewidth=config.LINE_WIDTH["sector_line"],
                )  # Вертикальная справа

            # Заливка на профиле участков
            if config.PROFILE_SECTOR_FILL:
                self.ax.add_patch(polygon)

            # Цвет линии дна по участкам
            if config.PROFILE_SECTOR_BOTTOM_LINE:
                self.ax.plot(
                    sector.coord[0],
                    sector.coord[1],
                    linewidth=config.LINE_WIDTH["profile_bottom"],
                    linestyle="solid",
                    color=sector.color,
                    zorder=15,
                )

    def set_style(self):
        self.ax.set_ylim(self._y_lim)
        style_profile_axes(self.ax, self.morfostvor.title)
        self.ax.xaxis.set_major_locator(matplotlib.ticker.MaxNLocator(nbins="auto", integer=True, min_n_ticks=1))
        self.ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(plot_station_label))

        self.ax_bottom.spines["top"].set_visible(False)
        for side in ("left", "right", "bottom"):
            self.ax_bottom.spines[side].set_linewidth(config.LINE_WIDTH["ax_border"])

        self.ax.margins(0.025)
        self.ax_top.margins(0.025)
        self.ax_bottom.margins(0.025, 0)
        self.ax_bottom_overlay.margins(0)
        for axis in (self.ax_top, self.ax_bottom, self.ax_bottom_overlay):
            axis.patch.set_alpha(0)
            axis.set_xticks([])
            axis.set_yticks([])

        self.fig.subplots_adjust(left=0.065, bottom=0.02, right=0.88, top=0.9)

    def draw_profile_point_lines(self):
        """
        Отрисовка вертикальных линий от точек до подвала.

        """
        guides = [line for line in self.ax.lines if line.get_gid() == PROFILE_POINT_GUIDE]
        if guides:
            for guide, y in zip(guides, self.morfostvor.y):
                guide.set_ydata((y, self._y_lim[0]))
            return
        for i in range(len(self.morfostvor.x)):
            self.ax.plot(
                (self.morfostvor.x[i], self.morfostvor.x[i]),
                (self.morfostvor.y[i], self._y_lim[0]),
                color=config.COLOR["profile_point_line"],
                linewidth=config.LINE_WIDTH["profile_point_line"],
                linestyle="solid",
                zorder=1,
                gid=PROFILE_POINT_GUIDE,
            )

    def _draw_erosion_artists(self, x, y, label_x, h, text, *, gid=None):
        label = self.ax.text(
            label_x, h, text.format(h=display(h, "elevation")) if text == EROSION_LIMIT_TEXT else text.format(h=h), ha="center", va="bottom",
            color=config.COLOR["erosion_limit_text"], fontsize=config.FONT_SIZE["erosion_limit"],
            weight="bold", zorder=20, gid=gid,
        )
        label.set_path_effects([
            path_effects.Stroke(linewidth=3, foreground="white", alpha=0.95),
            path_effects.Normal(),
        ])
        line, = self.ax.plot(
            x, y, color=config.COLOR["erosion_limit_line"], linestyle="--",
            linewidth=config.LINE_WIDTH["erosion_limit_line"], gid=gid,
        )
        return line, label

    def draw_scour_line(self, scour_line):
        x, y = zip(*scour_line)
        bottom = min(y)
        bottom_x = [point_x for point_x, point_y in scour_line if point_y == bottom]
        label_x = (min(bottom_x) + max(bottom_x)) / 2
        self._draw_erosion_artists(x, y, label_x, bottom, EROSION_LIMIT_TEXT)
        self._y_limits.extend((bottom, max(y)))
        self._update_limit()

    @contextmanager
    def with_scour_line(self, scour_line):
        """Выводит чертёж с рассчитанным размывом, сохраняя исходный чертёж."""
        if not scour_line:
            yield self.fig
            return
        profile = self.morfostvor.build_profile_figure(scour_line)
        try:
            yield profile.fig
        finally:
            plt.close(profile.fig)

    def draw_erosion_limit(self, h, x1=None, x2=None, x3=None, x4=None, text=EROSION_LIMIT_TEXT):
        """Функция отрисовки линии предельного профиля размыва.

        Arguments:
            h {[float]} -- Отметка линии предельного размыва

        Keyword Arguments:
            x1 {[float]} -- Координата начала линии (default: {None})
            x2 {[float]} -- Координата конца линии (default: {None})
            x3 {[float]} -- Координата начала линии профиля по поверхности  (default: {None})
            x4 {[float]} -- Координата конца линии профиля по поверхности (default: {None})
            text {[string]} -- Текст подписи линии ППР.
        """
        if config.PROFILE_EROSION_LIMIT and not isinstance(self.morfostvor.erosion_limit, str):
            # Ограничение линии предельного размыва
            # по всему профилю если параметр config.PROFILE_EROSION_LIMIT_FULL = true
            if config.PROFILE_EROSION_LIMIT_FULL or all(x is None for x in (x1, x2, x3, x4)):
                x1 = min(self.morfostvor.x)
                x2 = max(self.morfostvor.x)
            # Если координаты начала и конца линии не заданы, устанавливаем по границе профиля
            # если есть участки 'Левая пойма', 'Правая пойма' задаем границы линии по участкам
            else:
                if x1 is None:
                    x1 = min(self.morfostvor.x)
                    for sector in self.morfostvor.sectors:
                        if sector.name == "Левая пойма":
                            x1 = sector.coord[0][-1]
                if x2 is None:
                    x2 = max(self.morfostvor.x)
                    for sector in self.morfostvor.sectors:
                        if sector.name == "Правая пойма":
                            x2 = sector.coord[0][0]

            y3 = None
            y4 = None

            # Функция интерполяции координат профиля
            f = interpolate.interp1d(self.morfostvor.x, self.morfostvor.y)

            # Интерполяция отметок высоты по x и исключение для 0 пикета
            if x3:
                y3 = f(float(x3))
            elif x3 == 0:
                y3 = self.morfostvor.y[0]

            if x4:
                y4 = f(float(x4))

            # Отрисовка линии предельного размыва
            self._draw_erosion_artists(
                [x3, x1, x2, x4], [y3, h, h, y4], (x1 + x2) / 2, h, text, gid=LEGACY_EROSION_LIMIT,
            )
            # Добавляем в список границ отметку
            self._y_limits.append(h)
            self._update_limit()

    def draw_top_limit(self, h, x1=None, x2=None, text=None):
        # Если координаты начала и конца линии не заданы, устанавливаем по границе профиля
        # если есть участки 'Левая пойма', 'Правая пойма' задаем границы линии по участкам
        if x1 is None:
            x1 = min(self.morfostvor.x)
            for sector in self.morfostvor.sectors:
                if sector.name == "Левая пойма":
                    x1 = sector.coord[0][-1]
        if x2 is None:
            x2 = max(self.morfostvor.x)
            for sector in self.morfostvor.sectors:
                if sector.name == "Правая пойма":
                    x2 = sector.coord[0][0]
        y_step = self.ax.get_yticks()[1] - self.ax.get_yticks()[0]
        cent_x = x2 - ((x2 - x1) / 2)

        top_limit_text = self.ax.text(
            cent_x,
            h + (y_step * 0.2),
            f"{self.morfostvor.top_limit_description if text is None else text}\nH = {h:{spec('elevation')}}",
            color=config.COLOR["top_limit_text"],
            fontsize=config.FONT_SIZE["top_limit"],
            weight="bold",
            horizontalalignment="center",
            verticalalignment="center",
            zorder=20,
        )

        self.ax.plot(
            [x1, x2],
            [h, h],
            color=config.COLOR["top_limit_line"],
            linestyle="-.",
            linewidth=config.LINE_WIDTH["top_limit_line"],
        )

        self._y_limits.append(h)
        self._update_limit()

    def draw_waterline(
        self,
        h,
        color=config.COLOR["water_line"],
        linestyle="--",
        linewidth=config.LINE_WIDTH["water_line"],
        *,
        surveyed=False,
        order=0,
    ):
        """
        Функция отрисовки уреза воды по границам водного объекта.

        :param h: Отметка воды.
        :return: Границы отрисованных отрезков по оси X.
        """

        spans = []

        def draw_line(self, water):
            for segment in water.segments:
                if surveyed and segment[0][0] >= segment[0][-1]:
                    continue
                spans.append((segment[0][0], segment[0][-1]))
                xs = [segment[0][0], segment[0][-1]]
                ys = [segment[1][0], segment[1][-1]]
                options = dict(color=color, linestyle=linestyle, linewidth=linewidth, zorder=5)
                if not surveyed and linestyle == "--":
                    self.ax.add_line(_CalculatedWaterline(xs, ys, order=order, **options))
                else:
                    self.ax.plot(xs, ys, **options)

                # Заливка урезов в русле
                if config.PROFILE_WATER_FILL:
                    self.ax.fill(
                        segment[0],
                        segment[1],
                        facecolor=config.COLOR["water_fill"],
                        alpha=0.2,
                    )

        if surveyed:
            section = WaterSection.from_surveyed_level(self.morfostvor.x, self.morfostvor.y, h)
            if section is not None:
                draw_line(self, section)
        else:
            waters, _ = get_water_sections(self.morfostvor, h, self.morfostvor.overflow)
            for water in waters:
                draw_line(self, water)

        self._update_limit()
        self.set_style()
        return spans

    @staticmethod
    def _water_level_label(name, level):
        try:
            prefix = f"P_{{{name:2g}\\%}}"
        except ValueError:
            prefix = str(name)
        return f"${prefix} = {level:{spec('elevation')}}$"

    def draw_levels_on_profile(self, levels, *, scales=None):
        """
        Функция отрисовки полученных расчётных уровней воды на поперечном профиле.

        :param levels: DataFrame содержащий столбцы P, Q, H
        :return:
        """
        label = []

        references = []

        def insert_water_levels_label(x, y, name, level, *, align="left", fontsize=None):
            waterline_text = self.ax.text(
                x, y, self._water_level_label(name, level),
                color=config.COLOR["water_level_text"],
                fontsize=fontsize if fontsize is not None else config.FONT_SIZE["water_level"],
                ha=align,
                zorder=46,
            )
            waterline_text.set_path_effects(
                [
                    path_effects.Stroke(linewidth=2.5, foreground="white", alpha=0.55),
                    path_effects.Normal(),
                ]
            )
            return waterline_text

        def label_surveyed_waterline(span, level, name, edge_levels=None):
            start, end = span
            center = (start + end) / 2
            if config.PROFILE_LEVELS_TABLE_LINES:
                references.append((span, edge_levels or (level, level), level, name, 0.5))
            elif config.PROFILE_LEVELS_TITLE:
                insert_water_levels_label(center, level + 0.01, name, level, align="center")

        bottom_x = self.morfostvor.x[self.morfostvor.y.index(min(self.morfostvor.y))]
        # Сортируем по уровням и проходим по каждому уровню
        levels_sorted = levels.sort_values(by="H", ascending=False, kind="stable")
        for order, (_, row) in enumerate(levels_sorted.iterrows()):
            # Отрисовка уреза
            water_level = row["H"]

            spans = self.draw_waterline(water_level, order=order)
            if spans:
                start, end = min(spans, key=lambda span: max(span[0] - bottom_x, bottom_x - span[1], 0))
                if config.PROFILE_LEVELS_TABLE_LINES:
                    references.append(((start, end), (water_level, water_level), water_level, row["P"], 0.15))
                elif config.PROFILE_LEVELS_TITLE:
                    insert_water_levels_label(start + 0.02, water_level + 0.01, row["P"], water_level)

            # Подпись уровня воды в таблице справа
            # проверка чтобы не дублировать отметку уреза воды
            if row["P"] != "УВ":
                try:
                    if self.morfostvor.levels_result["H"][self.morfostvor.design_water_level_index] == water_level:
                        label.append(
                            f"$\\mathbf{{ P_{{ {row['P']:2g}\\% }} = {water_level:{spec('elevation')}}\\ м\\ {config.ALTITUDE_SYSTEM} }}$\n"
                        )
                    else:
                        label.append(f"$P_{{{row['P']:2g}\\%}} = {water_level:{spec('elevation')}}$ м {config.ALTITUDE_SYSTEM}\n")
                except ValueError:
                    if self.morfostvor.levels_result["H"][self.morfostvor.design_water_level_index] == water_level:
                        label.append(f"$\\mathbf{{ {row['P']} = {water_level:{spec('elevation')}}\\ м\\ {config.ALTITUDE_SYSTEM} }}$\n")
                    else:
                        label.append(f"${row['P']} = {water_level:{spec('elevation')}}$ м {config.ALTITUDE_SYSTEM}\n")

        surveyed_levels = self.morfostvor.surveyed_water_elevations
        situation_lines = self.morfostvor.situation_waterlines
        surveyed_names = [
            f"УВ_{{{number}}}" if len(surveyed_levels) > 1 else "УВ"
            for number in range(1, len(surveyed_levels) + 1)
        ]
        for (sector, level), name in zip(situation_lines, surveyed_names):
            start, end = sector.start_point, sector.end_point
            x = self.morfostvor.x[start:end + 1]
            y = np.asarray(self.morfostvor.y[start:end + 1])
            self.ax.plot(
                [x[0], x[-1]], [y[0], y[-1]], color=config.COLOR["water_line"],
                linewidth=config.LINE_WIDTH["water_line"], zorder=5,
            )
            if config.PROFILE_WATER_FILL:
                surface = np.interp(x, (x[0], x[-1]), (y[0], y[-1]))
                self.ax.fill_between(
                    x, y, surface, where=y < surface, interpolate=True,
                    facecolor=config.COLOR["water_fill"], alpha=0.2,
                )
            label_surveyed_waterline((x[0], x[-1]), level, name, (y[0], y[-1]))
        if surveyed_levels and not situation_lines:
            level = surveyed_levels[0]
            spans = self.draw_waterline(level, linestyle="-", surveyed=True)
            if spans:
                span = min(spans, key=lambda span: max(span[0] - bottom_x, bottom_x - span[1], 0))
                label_surveyed_waterline(span, level, "УВ")
        if surveyed_levels:
            if label:
                label.append("\n")
            for name, level in zip(surveyed_names, surveyed_levels):
                label.append(f"${name} = {level:{spec('elevation')}}$ м {config.ALTITUDE_SYSTEM}\n")

            if self.morfostvor.date:
                label.append(f"({self.morfostvor.date})\n")

        if config.PROFILE_WATER_LEVEL_NOTE:
            if not surveyed_levels and self.morfostvor.waterline in ("-", ""):
                label.append("\nПримечание: на\nмомент съёмки\nсток отсутствует\n")

        # Вывод параметров РУВВ в таблицу справа
        if isinstance(
            self.morfostvor.probability[self.morfostvor.design_water_level_index][0],
            (float, int),
        ):
            prob_text = rf" $P_{{{
                text_sanitize(self.morfostvor.probability[self.morfostvor.design_water_level_index][0], suffix='\\%')
            }}}$"
        else:
            prob_text = rf"$ {self.morfostvor.probability[self.morfostvor.design_water_level_index][0]}$"

        prob_el = self.morfostvor.levels_result.iloc[self.morfostvor.design_water_level_index]["H"]

        label.append(f"\nРУВВ = {prob_el:{spec('elevation')}} м {config.ALTITUDE_SYSTEM}")
        try:
            label.append(f"\n(принят по {prob_text})")
        except ValueError:
            label.append(
                f"${self.morfostvor.probability[self.morfostvor.design_water_level_index][0]} = {water_level:{spec('elevation')}}$ м {config.ALTITUDE_SYSTEM}\n"
            )

        erosion_elevation = self.scour_elevation
        if erosion_elevation is None and config.PROFILE_EROSION_LIMIT:
            legacy = self.morfostvor.erosion_limit
            if legacy and not isinstance(legacy, str):
                erosion_elevation = legacy
        if erosion_elevation is not None:
            elevation_label = EROSION_ELEVATION_TEXT.format(h=display(erosion_elevation, "elevation"))
            label.append(f"\n\n{elevation_label} м {config.ALTITUDE_SYSTEM}")

        if references:
            self._draw_level_references(references, insert_water_levels_label, scales)

        # Вывод таблицы уровней с разными обеспеченностями (справа)
        self.ax.annotate(
            "".join(label).rstrip(),
            xy=(1, 1),
            ha="left",
            va="top",
            xycoords="axes fraction",
            size=config.FONT_SIZE["levels_table"],
            color=config.COLOR["levels_table"],
            bbox={"boxstyle": "round", "fc": "white", "ec": "none"},
        )

    def _draw_level_references(self, references, insert_label, scales):
        """Размещает сноски вертикальными подъёмами с горизонтальными полками."""
        left, right = self.ax.get_xlim()
        bottom, top = self.ax.get_ylim()
        width, height = right - left, top - bottom
        count = len(references)
        references = sorted(references, key=lambda item: -item[2])
        axis = self.ax.get_position()
        axis_width = axis.width * self.fig.get_figwidth() * 72
        axis_height = axis.height * self.fig.get_figheight() * 72
        if scales:
            # Расстояние между выносками и длина полок зависят от размера текста на бумаге.
            horizontal, vertical = scales
            axis_width = width * 1000 / horizontal * 72 / 25.4
            axis_height = height * 1000 / vertical * 72 / 25.4
        font = config.FONT_SIZE["water_level"]
        font_properties = FontProperties(size=font)
        text_measure = TextToPath()
        if scales:
            from hydraulic.profile_export import water_label_width
            labels = [self._water_level_label(name, level) for _, _, level, name, _ in references]
            lengths = [water_label_width(label) * horizontal / 1000 for label in labels]
        else:
            lengths = [
                width * text_measure.get_text_width_height_descent(
                    self._water_level_label(name, level), font_properties, ismath=True,
                )[0] / axis_width
                for _, _, level, name, _ in references
            ]
        spacing = max(width * 0.008, width * 5 / axis_width)
        shelves = _water_shelves(references, lengths, left, right, spacing)
        pitch = height * max(0.04, font * 1.45 / axis_height)
        anchors = []
        for ((start, end), edge_levels, level, name, _), (x, shelf_end) in zip(references, shelves):
            y = np.interp(x, (start, end), edge_levels) if start < end else level
            anchors.append((x, y, level, name, shelf_end))
        highest = max(anchor[1] for anchor in anchors)
        first_shelf = highest + max(height * 0.30, pitch * count)
        if top < first_shelf + pitch:
            self._y_limits.append(first_shelf + pitch)
            self._update_limit()

        for index, (x, y, level, name, shelf_end) in enumerate(anchors):
            shelf_y = first_shelf - index * pitch
            face_left = shelf_end < x
            leader, = self.ax.plot(
                [x, x, shelf_end], [y, shelf_y, shelf_y],
                color=config.COLOR["water_reference_line"],
                linewidth=config.LINE_WIDTH["water_line"] / 1.75,
                alpha=0.6,
                marker="o",
                markevery=[0],
                markersize=3,
                zorder=45,
                clip_on=False,
                scalex=False,
                scaley=False,
            )
            label = insert_label(
                x, shelf_y + pitch * 0.2, name, level, align="right" if face_left else "left",
            )
            leader.set_gid(f"water_reference_{index}")
            label.set_gid(leader.get_gid())

    def draw_wet_perimeter(self):
        """Функция отрисовки смоченного периметра на графике поперечного профиля"""

        # Проверяем задан ли расчётный шаг в исходных данных
        if isinstance(self.morfostvor.dh, str) or self.morfostvor.dh == 0:
            self.morfostvor.dh = 1
            dh = self.morfostvor.dh
        else:
            dh = self.morfostvor.dh

        # Переводим сантиметры приращения в метры
        dh = dh / 100

        # Исходные сектора для расчёта (сектор, содержащий минимальную отметку)
        min_sector = self.morfostvor.get_min_sector()
        calc_sectors = [min_sector[0]]

        # Уровень воды, с минимальным отступом
        water_level = min(self.morfostvor.y) + dh

        def segment_fill(ax, segment):
            ax.fill(
                segment[0],
                segment[1],
                facecolor="red",
                edgecolor="black",
                fill=False,
                linestyle=":",
                alpha=0.6,
                linewidth=2,
                zorder=10,
            )

        # Цикл расчёта до максимального уровня воды
        while water_level <= self.morfostvor.levels_result["H"].max() + dh * config.PROFILE_WET_PERIMETER_NUM:
            if self.morfostvor.overflow:
                for i in calc_sectors:
                    waters, sectors = get_water_sections(self.morfostvor, water_level, self.morfostvor.overflow)
                    for water in waters:
                        # Отрисовка смоченного периметра на профиле на профиле
                        for segment in water.segments:
                            segment_fill(self.ax, segment)
            else:
                waters, sectors = get_water_sections(self.morfostvor, water_level, self.morfostvor.overflow)
                for water in waters:
                    # Отрисовка смоченного периметра для каждого сегмента
                    for segment in water.segments:
                        segment_fill(self.ax, segment)

            water_level += dh

    def _update_limit(self):
        # Шаг засечек по вертикали
        y_step = self.ax.get_yticks()[1] - self.ax.get_yticks()[0]

        # Минимальное и максимальное значения из списка границ
        min_y = min(self._y_limits)
        max_y = max(self._y_limits)

        # Нижняя граница
        self.bottom_limit = np.ceil(min_y) - y_step
        erosion_limit = self.scour_elevation
        if erosion_limit is None:
            erosion_limit = self.morfostvor.erosion_limit or None
        if erosion_limit is not None:
            self.bottom_limit = np.ceil(erosion_limit) - y_step
            while (erosion_limit - self.bottom_limit) < (y_step / 3):
                self.bottom_limit -= y_step
        else:
            self.bottom_limit = np.ceil(min_y) - y_step

            while (self.morfostvor.ele_min - self.bottom_limit) < (y_step / 3):
                self.bottom_limit -= y_step

        # Верхняя граница
        if self.morfostvor.levels_result["H"].max() > max_y:
            max_y = self.morfostvor.levels_result["H"].max()

        if y_step > 0.5:
            self.top_limit = round(np.floor(max_y) + y_step, 3)
        else:
            self.top_limit = round((max_y // y_step * y_step) + y_step * 2, 3)

        # Устанавливаем границы отображения
        self._y_lim = (self.bottom_limit, self.top_limit)
        self.ax.set_ylim(self._y_lim)
        self.draw_profile_point_lines()
