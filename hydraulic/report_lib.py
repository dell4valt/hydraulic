# -*- coding: utf-8 -*-
"""
Модуль содержит функцию для создания сводных таблиц гидрологических данных в отчете.

Основная функция `insert_summary_QV_tables` формирует и добавляет в отчет таблицы
с информацией о расчетных уровнях воды, скоростях течения и параметрах РУВВ
(расчетных уровнях высоких вод) для всех заданных створов.
"""

from report.core import Report
from report.core import set_table_font_size
from hydraulic.lib import text_sanitize


def insert_summary_QV_tables(stvors: list, out_filename: str) -> None:
    """Формирует и вставляет сводные таблицы уровней воды, скоростей течения и параметров РУВВ.

    Функция создает и добавляет в отчет таблицы с данными о расчетных уровнях высоких вод.

    Args:
        stvors (list[Morfostvor]): Список объектов створов, содержащих гидрологические данные.
        out_filename (str): Путь к файлу отчета для сохранения таблиц.

    Returns:
        None: Функция не возвращает значений, но сохраняет результаты в файл отчета.

    Notes:
        Функция создает три таблицы:
        1. Таблица расчетных уровней воды с разной обеспеченностью для всех створов
        2. Таблица расчетных скоростей течения с разной обеспеченностью для всех створов
        3. Сводная таблица параметров РУВВ по поперечным профилям

        В таблицах используются обеспеченности всех створов. Пропуски отмечаются прочерком.
    """
    print(
        "Формируем и вставляем сводные таблицы уровней, скоростей и таблиц параметров при РУВВ... ",
        end="",
    )
    probabilities = list(dict.fromkeys(label for stvor in stvors for label, _ in stvor.probability))
    base_headings = ("№", "Описание", "Мин. отм", "УВ")
    column_count = len(base_headings) + len(probabilities)
    report = Report(out_filename)
    report.insert_page_break()

    report.add_paragraph("Сводные таблицы", style="З-приложение-подзаголовок")

    #############################################
    # Таблицы расчётных уровней и скоростей воды
    report.add_paragraph(
        f"Таблица — Расчётные уровни {stvors[0].strings['type']}",
        style="Т-название",
    )
    lev_table = report.doc.add_table(2, column_count, style="Table Grid")

    report.add_paragraph(
        f"Таблица — Расчётные скорости {stvors[0].strings['type']}",
        style="Т-название",
    )
    spd_table = report.doc.add_table(2, column_count, style="Table Grid")

    report.add_paragraph(
        "Таблица — Сводная таблица параметров РУВВ по поперечным профилям",
        style="Т-название",
    )
    ruvv_table = report.doc.add_table(1, 12, style="Table Grid")
    ruvv_table.cell(0, 0).text = "№"
    ruvv_table.cell(0, 1).text = "№ про-филя"
    ruvv_table.cell(0, 2).text = "Описание"
    ruvv_table.cell(0, 3).text = "Обеспе-ченность РУВВ"
    ruvv_table.cell(0, 4).text = "Участок"
    ruvv_table.cell(0, 5).text = "Уклон i, ‰"
    ruvv_table.cell(0, 6).text = "Коэффициент шероховатости n"
    ruvv_table.cell(0, 7).text = "Q при РУВВ, м³/сек"
    ruvv_table.cell(0, 8).text = "Hср при РУВВ, м БС"
    ruvv_table.cell(0, 9).text = "Vср при РУВВ, м/сек"
    ruvv_table.cell(0, 10).text = "B при РУВВ, м"
    ruvv_table.cell(0, 11).text = "F при РУВВ, м²"

    for table, heading in (
        (lev_table, "Уровни воды (м БС), обеспеченностью Р%"),
        (spd_table, "Скорости воды (м/с), обеспеченностью Р%"),
    ):
        for column, text in enumerate(base_headings):
            table.cell(0, column).merge(table.cell(1, column)).text = text
        first_probability = len(base_headings)
        table.cell(0, first_probability).merge(table.cell(0, column_count - 1)).text = heading
        for column, label in enumerate(probabilities, first_probability):
            table.cell(1, column).text = f"{label:g}" if isinstance(label, (int, float)) else str(label)

    stvor_num = 1
    # Заполняем сводные таблицы данными
    ruvv_n = 1
    for stvor in stvors:
        results = {
            label: (level, speed)
            for label, level, speed in stvor.levels_result[["P", "H", "V"]].itertuples(index=False, name=None)
        }

        lev_cell = lev_table.add_row().cells
        lev_cell[0].text = str(stvor_num)
        lev_cell[1].text = str(stvor.title)
        lev_cell[2].text = f"{stvor.ele_min:.2f}"

        spd_cell = spd_table.add_row().cells
        spd_cell[0].text = str(stvor_num)
        spd_cell[1].text = str(stvor.title)
        spd_cell[2].text = f"{stvor.ele_min:.2f}"

        # Проверка наличия уреза воды и вставка его в таблицу
        if isinstance(stvor.waterline, float):
            lev_cell[3].text = f"{stvor.waterline:.2f}"
            spd_cell[3].text = f"{stvor.waterline:.2f}"
        else:
            lev_cell[3].text = "-"
            spd_cell[3].text = "-"

        for column, label in enumerate(probabilities, len(base_headings)):
            if label in results:
                level, speed = results[label]
                lev_cell[column].text = f"{level:.2f}"
                spd_cell[column].text = f"{speed:.2f}"
            else:
                lev_cell[column].text = spd_cell[column].text = "—"

        ruvv_cell = ruvv_table.add_row().cells

        for i in range(stvor.sectors_result.index.max() + 1):
            ruvv_cell[0].text = f"{ruvv_n}"
            ruvv_cell[4].text = f"{stvor.sectors_result.loc[i]['name']}"
            ruvv_cell[5].text = f"{stvor.sectors_result.loc[i]['slope']:.2f}".replace("nan", "-")
            ruvv_cell[6].text = f"{stvor.sectors_result.loc[i]['roughness']:.3f}".replace("nan", "-")
            ruvv_cell[7].text = f"{stvor.sectors_result.loc[i]['consumption']:.2f}".replace("nan", "-")
            ruvv_cell[8].text = f"{stvor.sectors_result.loc[i]['depth']:.2f}".replace("nan", "-")
            ruvv_cell[9].text = f"{stvor.sectors_result.loc[i]['speed']:.2f}".replace("nan", "-")
            ruvv_cell[10].text = f"{stvor.sectors_result.loc[i]['width']:.2f}".replace("nan", "-")
            ruvv_cell[11].text = f"{stvor.sectors_result.loc[i]['area']:.2f}".replace("nan", "-")
            ruvv_cell = ruvv_table.add_row().cells
            ruvv_n += 1

        # Удаляем пустую ячейку
        row = ruvv_table.rows[-1]
        row._element.getparent().remove(row._element)

        # Объединяем ячейки
        prob_text = text_sanitize(stvor.probability[stvor.design_water_level_index][0], num_suffix="%")
        ruvv_table.cell(ruvv_n - 1, 1).merge(
            ruvv_table.cell(ruvv_n - stvor.sectors_result.shape[0], 1)
        ).text = f"{stvor_num}"
        ruvv_table.cell(ruvv_n - 1, 2).merge(
            ruvv_table.cell(ruvv_n - stvor.sectors_result.shape[0], 2)
        ).text = f"{stvor.title}"
        ruvv_table.cell(ruvv_n - 1, 3).merge(
            ruvv_table.cell(ruvv_n - stvor.sectors_result.shape[0], 3)
        ).text = f"{prob_text}"
        stvor_num += 1

    widths = (0.85, 7, 1.25, 1.25) + (1.25,) * len(probabilities)
    for table in (lev_table, spd_table):
        report._set_table_style(table)
        report._set_table_columns_width(table, widths)
    report._set_table_style(ruvv_table)
    report._set_table_columns_width(ruvv_table, (0.85, 0.85, 3, 1, 2, 2, 2, 2, 2, 2, 2, 2))
    set_table_font_size(ruvv_table, 8)

    print("успешно!")
    report.save(out_filename)
