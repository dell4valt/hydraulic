"""Модуль содержит процедуру отвечающую за создания отчета
в формате .docx по заданному экземпляру объекта класса
Hydraulic.Morfostvor.
"""

import sys
from io import BytesIO
from pathlib import Path

import numpy as np
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt
from PIL import Image
from pathvalidate import sanitize_filename
from report.core import Report, set_table_font_size

from hydraulic import config
from hydraulic.lib import get_pk, rmdir, text_sanitize


def _insert_profile_figure(report, profile, title, scour_line, bank_retreats):
    if not scour_line:
        report.insert_mpl_figure(profile.fig, width=16, title=title)
        return

    ax = profile.ax
    original_ylim = ax.get_ylim()
    x, y = zip(*scour_line)
    line, = ax.plot(x, y, color="#c52d32", linestyle="--", linewidth=1.6, zorder=8, scalex=False, scaley=False)
    bottom = min(y)
    bottom_x = [point_x for point_x, point_y in scour_line if point_y == bottom]
    caption = "Профиль возможного размыва"
    if bank_retreats is not None:
        left, right = bank_retreats
        caption += f"\nОтступы от бровок · левый {left:.2f} м · правый {right:.2f} м"
    label = ax.annotate(
        caption, ((bottom_x[0] + bottom_x[-1]) / 2, bottom),
        xytext=(0, -6), textcoords="offset points", ha="center", va="top",
        color="#c52d32", fontsize=config.FONT_SIZE["bottom_small"], zorder=9,
        bbox={"facecolor": "white", "edgecolor": "none", "alpha": 0.85, "pad": 1},
    )
    padding = (original_ylim[1] - original_ylim[0]) * (0.10 if bank_retreats is not None else 0.06)
    try:
        ax.set_ylim(min(original_ylim[0], bottom - padding), max(original_ylim[1], max(y) + padding))
        report.insert_mpl_figure(profile.fig, width=16, title=title)
    finally:
        label.remove()
        line.remove()
        ax.set_ylim(original_ylim)


def generate_morfostvor_report(morfostvor, out_filename, rewrite=False, *, scour_line=(), bank_retreats=None):
    """Процедура создает отчет по заданному морфоствору и сохраняет
    его в указанный .docx файл.

    Args:
        morfostvor (hydraulic.Morfostvor): Экземпляр объекта класса Morfostvor
        out_filename (_type_): путь и названия файла куда будет сохранен отчет,
        на конце должно быть указание расширения .docx
        rewrite (bool, optional): Параметр позволяет включить перезапись файла отчета,
        если выключен то отчет будет добавлен в конец документа. Defaults to False.
    """
    print("\n\nФормируем doc файл: ")

    if rewrite:
        report = Report()
    else:
        report = Report(out_filename)
        # Если документ уже содержит параграфы,
        # то вставляем разрыв страницы перед добавлением нового отчета
        if len(report.doc.paragraphs) > 2:
            report.insert_page_break()

    # Создаем временную папку, и папку для графики если они не существуют
    temp_dir = Path(config.TEMP_DIR_NAME)
    temp_dir.mkdir(parents=True, exist_ok=True)

    if config.GRAPHICS_TITLES_TEXT:
        profile_title = f"{morfostvor.fig_profile.morfostvor.title}"
        qh_title = f"{morfostvor.fig_qh._ax_title_text}"
        qhv_title = f"{morfostvor.fig_qhv._ax_title_text}"
        qv_title = f"{morfostvor.fig_qv._ax_title_text}"
        vh_title = f"{morfostvor.fig_vh._ax_title_text}"
        qf_title = f"{morfostvor.fig_qf._ax_title_text}"
        fh_title = f"{morfostvor.fig_fh._ax_title_text}"
        qwvh_title = f"{morfostvor.fig_qwvh._ax_title_text}"
    else:
        profile_title = ""
        qh_title = ""
        qhv_title = ""
        qv_title = ""
        vh_title = ""
        qf_title = ""
        fh_title = ""
        qwvh_title = ""

    # Вставляем заголовок профиля
    report.add_paragraph(morfostvor.title, style="З-приложение-подзаголовок")

    # Добавляем изображения профиля и гидравлической кривой
    print("    — Вставляем графику (профиль)... ", end="")
    _insert_profile_figure(report, morfostvor.fig_profile, profile_title, scour_line, bank_retreats)
    print("успешно!")

    # Dictionary of curve configurations with their properties
    curves = [
        {
            "config": "HYDRAULIC_CURVE",
            "fig": morfostvor.fig_qh.fig,
            "title": qh_title,
            "message": "Вставляем график (кривая QH)",
        },
        {
            "config": "QWVH_CURVE",
            "fig": morfostvor.fig_qwvh.fig,
            "title": qwvh_title,
            "message": "Вставляем график (кривая QWVH)",
        },
        {
            "config": "HYDRAULIC_AND_SPEED_CURVE",
            "fig": morfostvor.fig_qhv.fig,
            "title": qhv_title,
            "message": "Вставляем график (кривая QHV)",
        },
        {
            "config": "SPEED_CURVE",
            "fig": morfostvor.fig_qv.fig,
            "title": qv_title,
            "message": "Вставляем график кривой скоростей QV",
        },
        {
            "config": "SPEED_VH_CURVE",
            "fig": morfostvor.fig_vh.fig,
            "title": vh_title,
            "message": "Вставляем график кривой скоростей VH",
        },
        {
            "config": "AREA_CURVE",
            "fig": morfostvor.fig_qf.fig,
            "title": qf_title,
            "message": "Вставляем график кривой площадей от расхода воды",
        },
        {
            "config": "AREA_FH_CURVE",
            "fig": morfostvor.fig_fh.fig,
            "title": fh_title,
            "message": "Вставляем график кривой площадей от уровня",
        },
    ]

    # Insert all configured curves
    for curve in curves:
        if getattr(config, curve["config"]):
            print(f"    — {curve['message']}... ", end="")
            report.insert_mpl_figure(curve["fig"], width=16, title=curve["title"])
            print("успешно!")

    # Вывод таблицы расчётных уровней, скоростей и площадей воды
    print("    — Записываем таблицу уровней, скоростей и площадей воды ... ", end="")
    report.insert_df_to_table(
        morfostvor.levels_result[["P", "Q", "H", "V", "F"]],
        (f"Расчётные уровни, скорости и площади к заданным расходам {morfostvor.strings['type']}"),
        col_names=(
            "№",
            "Обеспеченность P (%)",
            "Расход Q, м³/сек",
            f"Уровень H, м {config.ALTITUDE_SYSTEM}",
            "Средняя скорость Vср, м/сек",
            "Площадь живого сечения F, м²",
        ),
        col_widths=(1, 6, 6, 6, 6, 6),
        col_format=("", ":g", ":g", ":.2f", ":.2f", ":.2f"),
        rows_idx=True,
    )
    print("успешно!")

    # Вывод таблицы участков
    print("    — Записываем таблицу участков ... ", end="")
    # Заменяем пустые значения на прочерк и добавляем номер участка
    df_sectors = morfostvor.sectors_result.replace(np.nan, "-")
    df_sectors.insert(loc=0, column="N", value=df_sectors.index + 1)

    prob_text = text_sanitize(
        morfostvor.probability[morfostvor.design_water_level_index][0],
        num_suffix="% обеспеченности",
    )

    topography_table = morfostvor.get_topography_table()
    topography_table["x"] = topography_table["x"].apply(lambda x: get_pk(x, decimal=True))
    topo_table = report.insert_df_to_table(
        topography_table,
        "Топографические данные створа",
        col_names=(
            "№",
            "ПК",
            f"Отметка, м {config.ALTITUDE_SYSTEM}",
            "Участок",
            "Коэффициент шероховатости, n",
            "Уклон I, ‰",
        ),
        col_widths=(1, 3, 3, 5, 5, 5),
        col_format=("", "", ":.2f", "", ":.3f", ":.2f"),
        rows_idx=True,
    )

    # Объединение ячеек участков топографии
    for sector in morfostvor.sectors:
        if sector == morfostvor.sectors[-1]:
            report.merge_table_cells(
                topo_table,
                sector.start_point + 1,
                sector.end_point + 1,
                2 + 1,
                2 + 1,
                sector.name,
            )
            report.merge_table_cells(
                topo_table,
                sector.start_point + 1,
                sector.end_point + 1,
                3 + 1,
                3 + 1,
                f"{sector.roughness:.3f}",
            )
            report.merge_table_cells(
                topo_table,
                sector.start_point + 1,
                sector.end_point + 1,
                4 + 1,
                4 + 1,
                f"{sector.slope:.2f}",
            )
        else:
            report.merge_table_cells(topo_table, sector.start_point + 1, sector.end_point, 2 + 1, 2 + 1, sector.name)
            report.merge_table_cells(
                topo_table,
                sector.start_point + 1,
                sector.end_point,
                3 + 1,
                3 + 1,
                f"{sector.roughness:.3f}",
            )
            report.merge_table_cells(
                topo_table,
                sector.start_point + 1,
                sector.end_point,
                4 + 1,
                4 + 1,
                f"{sector.slope:.2f}",
            )

    sectors_table = report.insert_df_to_table(
        df_sectors,
        "Расчётные участки и их параметры",
        col_names=(
            "№",
            "Описание",
            "Уклон i, ‰",
            "Коэффициент шероховатости n",
            "Q при РУВВ, м³/сек",
            f"Hср при РУВВ, м {config.ALTITUDE_SYSTEM}",
            "Vср при РУВВ, м/сек",
            "B при РУВВ, м",
            "F при РУВВ, м²",
        ),
        col_widths=(1.3, 4, 4, 4, 4, 4, 4, 4, 4),
        col_format=(":d", "", ":g", ":.3f", ":.2f", ":.2f", ":.2f", ":.2f", ":.2f"),
        footer_text=(f"Примечание: Расчетный уровень высоких вод (РУВВ) принят по расходу {prob_text}."),
    )
    print("успешно!")

    # Вывод таблицы гидравлической кривой
    print("    — Записываем таблицу кривой расхода воды ... ", end="")

    table = morfostvor.hydraulic_table.reset_index(0).loc["Сумма"].reset_index(drop=True)
    table_round = table.round(3)  # Округляем

    # В отчёт попадают только расчётные значения; сглаженные данные используются при отрисовке графиков.
    table_columns = ["УВ", "F", "B", "W", "Hср", "Hмакс", "R", "V", "Q", "Shezi"]
    flow_headers = ("Расход Q, м³/сек",)
    table_round = table_round[table_columns]
    table_widths = (1,) + (4.5,) * len(table_columns)
    table_formats = ("", ":.2f") + (":.3f",) * (len(table_columns) - 1)

    if config.DOC_TABLE_SHORT:
        # Количество строк в таблице
        table_quant = table_round["УВ"].count()

        # Уменьшаем количество выводимых строк в таблицу
        # чтобы поместилось на один лист
        if table_quant <= 25:
            divider = 1
        elif table_quant > 25 and table_quant <= 50:
            divider = 2
        elif table_quant > 50 and table_quant <= 75:
            divider = 3
        elif table_quant > 75 and table_quant <= 100:
            divider = 4
        elif table_quant > 100 and table_quant <= 125:
            divider = 5
        else:
            divider = 10
    else:
        divider = 1

    # Записываем только чётные элементы таблицы
    table_round = table_round[table_round.index % divider == 0]

    parameters = report.insert_df_to_table(
        table_round,
        f"Параметры расчёта кривой расхода {morfostvor.strings['type']}",
        col_names=(
            "№",
            f"Отм. уровня H, м {config.ALTITUDE_SYSTEM}",
            "Площадь F, м²",
            "Ширина B, м",
            "Смоченный периметр P, м",
            "Средняя глубина Hср, м",
            "Макс. глубина Hмакс, м",
            "Гидравлический радиус R",
            "Средняя скорость Vср, м/сек",
            *flow_headers,
            "Коэффициент Шези",
        ),
        col_widths=table_widths,
        col_format=table_formats,
        footer_text=(f"Расчётный шаг: {morfostvor.dh:g} см. В таблице приведён каждый {divider}-й результат расчёта."),
        rows_idx=True,
    )

    set_table_font_size(parameters, 8)
    print("успешно!")

    try:
        report.save(out_filename)
    except PermissionError:
        print("\nОшибка! Не удалось сохранить файл. Проверьте возможность записи файла по указанному пути.")
        print("Возможно записываемый файл уже существует и открыт.")
        sys.exit(1)

    # Удаляем временную папку со всем содержимым
    print("    — Удаляем временную папку ... ", end="")
    rmdir(Path(f"{config.TEMP_DIR_NAME}"))
    print("успешно!")


def generate_longitudinal_report(project_name: str, sheets: list[bytes]) -> bytes:
    """Собирает отчёт с листами продольного профиля по одному чертежу на страницу."""
    document = Document()
    section = document.sections[0]
    if config.LONGITUDINAL_SPLIT_SHEETS:
        width, height = config.LONGITUDINAL_SHEET_FORMATS[config.LONGITUDINAL_SHEET_FORMAT]
        # Word stores border offsets in whole points. Set text margins relative to the frame.
        border_offset = Pt(14)
        section.left_margin = Mm(20) + border_offset
        section.right_margin = Mm(5) + border_offset
        section.top_margin = Mm(5) + border_offset
        section.bottom_margin = Mm(5) + border_offset
        borders = OxmlElement("w:pgBorders")
        borders.set(qn("w:offsetFrom"), "text")
        for edge in ("top", "left", "bottom", "right"):
            border = OxmlElement(f"w:{edge}")
            for name, value in (("val", "single"), ("sz", "16"), ("space", "14"), ("color", "000000")):
                border.set(qn(f"w:{name}"), value)
            borders.append(border)
        section._sectPr.insert_element_before(borders, "w:cols", "w:docGrid")
    else:
        width, height = 297, 210
        section.top_margin = section.bottom_margin = Mm(16)
        section.left_margin = section.right_margin = Mm(16)

    section.orientation = WD_ORIENT.LANDSCAPE if width > height else WD_ORIENT.PORTRAIT
    section.page_width = Mm(width)
    section.page_height = Mm(height)
    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.paragraph_format.space_after = Pt(6)

    content_width = (section.page_width - section.left_margin - section.right_margin) / Cm(1)
    content_height = (section.page_height - section.top_margin - section.bottom_margin) / Cm(1)
    for index, image in enumerate(sheets, 1):
        heading = document.add_paragraph()
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        heading.paragraph_format.page_break_before = index > 1
        heading.paragraph_format.keep_with_next = True
        heading.add_run(f"Продольный профиль — {project_name}").bold = True
        with Image.open(BytesIO(image)) as raster:
            ratio = raster.width / raster.height
        width = min(content_width, (content_height - 2.5) * ratio)
        picture = document.add_paragraph()
        picture.alignment = WD_ALIGN_PARAGRAPH.CENTER
        picture.paragraph_format.keep_with_next = config.GRAPHICS_TITLES_TEXT
        picture.add_run().add_picture(BytesIO(image), width=Cm(width))
        if config.GRAPHICS_TITLES_TEXT:
            caption = document.add_paragraph(f"Рисунок {index} — Продольный профиль")
            caption.alignment = WD_ALIGN_PARAGRAPH.CENTER

    output = BytesIO()
    document.save(output)
    return output.getvalue()


def save_graphic(morfostvor, path):
    # Создаем временную папку, и папку для графики если они не существуют
    temp_dir = Path(config.TEMP_DIR_NAME)
    temp_dir.mkdir(parents=True, exist_ok=True)

    # Проверяем имя файла
    profile_name = sanitize_filename(morfostvor.title)

    # Создаем папку для сохранения отдельных изображений
    picture_dir = Path(str(Path(path)) + "/" + config.GRAPHICS_DIR_NAME)
    picture_dir.mkdir(parents=True, exist_ok=True)

    # Сохраняем картинки в отдельные файлы в папку graphics
    if config.PROFILE_SAVE_PICTURES:
        morfostvor.fig_profile.fig.savefig(Path(f"{picture_dir}/{profile_name}.png"), dpi=config.FIG_DPI)
    if config.CURVE_SAVE_PICTURES:
        if config.HYDRAULIC_CURVE:
            morfostvor.fig_qh.fig.savefig(Path(f"{picture_dir}/{profile_name}_QH.png"), dpi=config.FIG_DPI)
        if config.HYDRAULIC_AND_SPEED_CURVE:
            morfostvor.fig_qhv.fig.savefig(Path(f"{picture_dir}/{profile_name}_QHV.png"), dpi=config.FIG_DPI)
        if config.SPEED_CURVE:
            morfostvor.fig_qv.fig.savefig(Path(f"{picture_dir}/{profile_name}_QV.png"), dpi=config.FIG_DPI)
        if config.AREA_CURVE:
            morfostvor.fig_qf.fig.savefig(Path(f"{picture_dir}/{profile_name}_QF.png"), dpi=config.FIG_DPI)
        if config.QWVH_CURVE:
            morfostvor.fig_qwvh.fig.savefig(Path(f"{picture_dir}/{profile_name}_QWVH.png"), dpi=config.FIG_DPI)
