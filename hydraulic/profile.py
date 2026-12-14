import os
import sys
import time
import warnings
from contextlib import closing
from dataclasses import dataclass, field
from pathlib import Path
from pandas import Index

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from report.utils import get_xls_sheet_quantity
from scipy import interpolate

from hydraulic import config
from hydraulic.graph import (
    GraphFH,
    GraphProfile,
    GraphQF,
    GraphQH,
    GraphQHV,
    GraphQV,
    GraphQWVH,
    GraphVH,
)
from hydraulic.lib import (
    question_continue_app,
    split_list_by_min_value,
)
from hydraulic.models import (
    ProfileSector,
    SituationBorder,
    SituationSector,
    WaterSection,
)
from hydraulic.report import generate_morfostvor_report, save_graphic
from hydraulic.report_lib import insert_summary_QV_tables

# Отключаем все UserWarning (предупреждения от labellines)
warnings.filterwarnings("ignore", category=UserWarning)
# Закрывает все открытые графики
plt.close("all")


@dataclass
class ComputeCVQ:
    """
    Класс гидравлических расчётов скорости, расхода воды и коэффициента Шези для водного объекта.

    :param n: Коэффициент шероховатости
    :param i: Уклон, промилле
    :param h: Средняя глубина водного сечения
    :param a: Площадь водного сечения
    :param p: Смоченный периметр
    :param r: Гидравлический радиус
    """

    n: float  # Коэффициент шероховатости
    i: float  # Уклон
    h: float  # Средняя глубина
    a: float  # Площадь водного сечений
    p: float  # Смоченный периметр
    r: float  # Гидравлический радиус
    v: float = 0  # Скорость
    q: float = 0  # Расход
    _g: float = 9.80665  # Ускорение свободного падения
    shezi: float = 0  # Коэффициент Шези
    type__: str = "Не определен"

    def __post_init__(self):
        """Инициализация расчетов после создания объекта."""
        # Подменяем гидравлический радиус на среднюю глубину, если включена соответствующая настройка
        if config.USE_H_INSTEAD_R:
            self.r = self.h

        # Определение коэффициента Шези
        self.shezi = self._calc_shezi(config.SHEZI_TYPE)

        # Расчет скорости потока
        self.v = self._calc_velocity(self.i, self.shezi, self.r, calc_type=config.CALC_TYPE)

        # Расчёт расхода воды
        self.q = self._calc_consumption(self.a, self.v)

    def _calc_velocity(self, slope: float, shezi: float, hydraulic_radius: float, calc_type: int = 1) -> float:
        """Расчет скорости потока в зависимости от типа.

        Выполняет расчет скорости потока на основе выбранного типа расчета (обычная вода
        или селевой поток), используя соответствующие формулы.

        Args:
            slope: Уклон в промилле.
            shezi: Коэффициент Шези.
            hydraulic_radius: Гидравлический радиус.
            calc_type: Тип расчета (1 - обычная вода, 2 - наносоводный сель, 3 - грязекаменный сель).

        Returns:
            float: Скорость потока в м/с.

        Raises:
            ValueError: Если указан неподдерживаемый тип расчета в config.CALC_TYPE.
        """
        normalized_slope = slope / 1000  # Перевод из промилле

        # Тип расчёта: обычная вода или селевой поток
        calc_type_funcs = {
            1: lambda: shezi * np.sqrt(hydraulic_radius * normalized_slope),  # Обычная вода
            2: lambda: 4.5 * hydraulic_radius**0.67 * normalized_slope**0.17,  # Наносоводный сель
            3: lambda: 3.75 * hydraulic_radius**0.50 * normalized_slope**0.17,  # Грязекаменный сель
        }

        if config.CALC_TYPE not in calc_type_funcs:
            raise ValueError(f"Ошибка выбора формулы расчёта скорости потока. Указан тип: {config.CALC_TYPE}")

        return calc_type_funcs[config.CALC_TYPE]()

    def _calc_shezi(self, equation_type):
        """Получение коэффициента Шези по выбранной формуле.

        Метод вычисляет коэффициент Шези используя одну из доступных формул
        в зависимости от переданного типа уравнения.

        Args:
            equation_type (str): Тип формулы для расчета коэффициента Шези.
                Допустимые значения: "Маннинга", "Железнякова", "Павловского",
                "Павловского-Железнякова", "СП 33-101-2003", "СП", "Агроскина",
                "Гидрорасчеты".

        Returns:
            float: Значение коэффициента Шези.

        Raises:
            ValueError: Если указан недопустимый тип формулы.
        """
        # Словарь формул расчета коэффициента Шези
        shezi_formulas = {
            "Маннинга (СП 529.1325800.2023)": self.__shezi_manning,
            "Маннинга": self.__shezi_manning,
            "Железнякова": self.__shezi_zheleznjakov,
            "Павловского": self.__shezi_pavlovskij,
            "Павловского-Железнякова": self.__shezi_pavlovskij_zheleznjakov,
            "СП 33-101-2003": self.__shezi_pavlovskij,
            "СП": self.__shezi_pavlovskij,
            "Агроскина": self.__shezi_agroskina,
            "Гидрорасчеты": (
                lambda: self.__shezi_pavlovskij() if 0 <= self.h <= 3 else self.__shezi_pavlovskij_zheleznjakov()
            ),
        }

        available_equations = list(shezi_formulas.keys())

        if equation_type not in available_equations:
            raise ValueError(
                f"Ошибка выбора формулы расчёта коэффициента Шези. "
                f"Указана: '{equation_type}'. Доступные формулы: {available_equations}."
            )

        if equation_type in shezi_formulas:
            return shezi_formulas[equation_type]()

        raise ValueError(
            f"Ошибка выбора формулы расчёта коэффициента Шези. "
            f"Указана: {equation_type}, доступные формулы: {available_equations}."
        )

    def _calc_consumption(self, area: float, velocity: float) -> float:
        """Расчёт расхода воды.

        Вычисляет расход воды путем умножения площади водного сечения на скорость потока.

        Args:
            area: Площадь водного сечения в м².
            velocity: Скорость потока в м/с.

        Returns:
            float: Расход воды в м³/с.
        """
        return area * velocity

    def __shezi_pavlovskij_zheleznjakov(self):
        """
        Коэффициент Шези по формуле Н. Н. Павловского,
        степенной коэффициент по формуле Железнякова.
        """
        # Показатель степени по формуле Г. В. Железнякова
        sqrt_g = np.sqrt(self._g)
        log_r = np.log10(self.r)

        term1 = 1 / 2 - (self.n * sqrt_g / 0.26) * (1 - log_r)
        term2 = 1 / 4 * (1 / self.n - sqrt_g / 0.13 * (1 - log_r)) ** 2
        term3 = sqrt_g / 0.13 * (1 / self.n + sqrt_g * log_r)

        y = (1 / log_r) * np.log10(term1 + self.n * np.sqrt(term2 + term3))

        shezi = (1 / self.n) * self.r**y
        self.type__ = (
            "Коэффициент Шези определён по формуле Павловского, показатель степени определён по формуле Железнякова"
        )
        return shezi

    def __shezi_manning(self):
        """Коэффициент шези по формуле Маннинга."""
        shezi = (1 / self.n) * self.r ** (1 / 6)
        self.type__ = "Коэффициент Шези определён по формуле Маннинга (СП 529.1325800.2023)"
        return shezi

    def __shezi_pavlovskij(self):
        """
        Коэффициент Шези по формуле Павловского.
        Рекомендуется для 0.1 < r < 3 (Гидрорасчеты, СП 33-101-2003).
        """
        sqrt_n = np.sqrt(self.n)
        sqrt_r = np.sqrt(self.r)

        y = 2.5 * sqrt_n - 0.13 - 0.75 * sqrt_r * (sqrt_n - 0.10)
        shezi = (1 / self.n) * self.r**y
        self.type__ = "Коэффициент шези определён по формуле Павловского. Рекомендуется для R < 3 м"
        return shezi

    def __shezi_zheleznjakov(self):
        """Коэффициент шези по формуле Железнякова."""
        sqrt_g = np.sqrt(self._g)
        log_r = np.log10(self.r)

        term1 = 1 / 2 * ((1 / self.n) - (sqrt_g / 0.13) * (1 - log_r))
        term2 = (1 / 4) * (1 / self.n - (sqrt_g / 0.13) * (1 - log_r)) ** 2
        term3 = (sqrt_g / 0.13) * ((1 / self.n) + (sqrt_g * log_r))

        shezi = term1 + np.sqrt(term2 + term3)
        self.type__ = "Коэффициент шези определён по формуле Железнякова"
        return shezi

    def __shezi_agroskina(self):
        """Коэффициент шези по формуле И.И. Агроскина."""
        shezi = (1 / self.n) + 17.72 * np.log(self.r)
        self.type__ = "Коэффициент шези определён по формуле И.И. Агроскина"
        return shezi


@dataclass
class Morfostvor:
    """Класс описывающий морфоствор."""

    # Основные параметры морфоствора
    title: str = ""
    x: list = field(default_factory=list)
    y: list = field(default_factory=list)
    situation: list = field(default_factory=list)
    situation_borders: list = field(default_factory=list)
    sectors: list = field(default_factory=list)
    ele_max: float = 0
    ele_min: float = 0
    date: str = ""
    dh: int = 5
    waterline: float | str = ""
    manual_waterline: bool | None = None
    erosion_limit: float = 0
    erosion_limit_coord: list = field(default_factory=list)
    top_limit: float = 0
    top_limit_description: str = ""
    top_limits: list = field(default_factory=list)

    probability: list = field(default_factory=list)
    design_water_level_index: int = 0
    coords: list = field(default_factory=list)
    strings: dict = field(default_factory=dict)

    levels_result: pd.DataFrame = field(default_factory=pd.DataFrame)
    hydraulic_result: pd.DataFrame = field(default_factory=pd.DataFrame)
    sectors_result: pd.DataFrame = field(default_factory=pd.DataFrame)
    hydraulic_table: pd.DataFrame = field(default_factory=pd.DataFrame)
    smoothed_hydraulic_tables: dict = field(default_factory=dict)
    smoothed_hydraulic_table: pd.DataFrame = field(default_factory=pd.DataFrame)
    smoothed_curve_tables: dict = field(default_factory=dict)

    def __post_init__(self):
        # Выбор варианта расчёта
        if config.CALC_TYPE == 1:
            self.strings["type"] = "воды"
        elif config.CALC_TYPE == 2:
            self.strings["type"] = "наносоводного селевого потока"
        elif config.CALC_TYPE == 3:
            self.strings["type"] = "грязекаменного селевого потока"
        else:
            print("Неверно выбран тип расчёта в конфигурационном файле. Программа будет завершена.")
            sys.exit(0)

        self.qh_title = f"Кривая расхода {self.strings['type']} Q = f(H)"

    @property
    def situation_waterlines(self) -> list[tuple[SituationSector, float]]:
        if self.manual_waterline is True:
            return []
        lines = []
        for sector in sorted(self.situation, key=lambda sector: sector.start_point):
            start, end = sector.start_point, sector.end_point
            level = sector.water_elevation((self.x[start], self.y[start]), (self.x[end], self.y[end]))
            if level is not None:
                lines.append((sector, level))
        return lines

    @property
    def legacy_water_elevation(self) -> float | None:
        try:
            level = float(str(self.waterline).strip().replace(",", "."))
        except ValueError:
            return None
        return level if np.isfinite(level) else None

    @property
    def surveyed_water_elevations(self) -> list[float]:
        levels = [level for _, level in self.situation_waterlines]
        if levels or self.manual_waterline is False:
            return levels
        legacy = self.legacy_water_elevation
        return [legacy] if legacy is not None else []

    @property
    def longitudinal_water_elevation(self) -> float | None:
        """Выбирает отметку уреза для продольного профиля."""
        lines = self.situation_waterlines
        if not lines:
            return self.legacy_water_elevation if self.manual_waterline is not False else None

        channels = [sector for sector in self.sectors if "русло" in sector.name.lower()]
        channel_lines = []
        for water, level in lines:
            for channel in channels:
                start = max(water.start_point, channel.start_point)
                end = min(water.end_point, channel.end_point)
                if start < end and self.x[start] < self.x[end]:
                    channel_lines.append((min(self.y[start:end + 1]), level))

        if channel_lines:
            return min(channel_lines, key=lambda line: line[0])[1]
        return min(lines, key=lambda line: min(self.y[line[0].start_point:line[0].end_point + 1]))[1]

    def read_xls(self, file_path, page=0):
        """Функция чтения из xls файла."""
        try:
            data_file = load_workbook(file_path, data_only=True)  # Открываем xls файл
        except FileNotFoundError:
            print(f"Ошибка! Файл {file_path} не найден. Программа будет завершена.")
            sys.exit(33)

        with closing(data_file):
            try:
                sheet = data_file.worksheets[page]
            except IndexError:
                print("Неверно указан индекс листа .xls файла. Проверьте параметры запуска расчёта.")
                sys.exit(34)

            print(f"\n----- Считываем исходные данные из .xls файла: {file_path}, страница {page} ({sheet.title}) -----\n")
            self.read_sheet(sheet, interactive=True)

    def read_sheet(self, sheet, *, interactive=False):
        """Считывает исходные параметры из открытого листа Excel."""
        __raw_data = []  # Сырые строки xls файла
        i = 0

        # Позиционирование столбцов с данными в .xls файле
        __x_coord_col = 0
        __y_coord_col = 1
        __sector_name_col = 2
        __roughness_col = 3
        __slope_col = 4
        __situation_col = 5
        __description_col = 8

        def get_situation(self):
            """Функция считывания участков ситуации из исходных файлов."""

            print("    — Определяем участки ситуации ... ", end="")

            lines_num = 0

            # Считываем количество строк с не пустыми координатами
            for line in __raw_data:
                if not isinstance(line[__x_coord_col], str):
                    lines_num += 1

            situation = self.situation
            situation_borders = self.situation_borders
            x = self.x  # Координаты профиля X
            num = 1  # Порядковый участка ситуации
            bnum = 1  # Порядковый номер границы

            for line in range(lines_num):
                try:
                    s1 = __raw_data[line][__situation_col].split(",")[0]
                    s2 = __raw_data[line][__situation_col].split(",")[1]

                    situation_borders.append(SituationBorder(bnum, s2.strip().lower(), line))
                    bnum += 1
                except IndexError:
                    s1 = __raw_data[line][__situation_col]

                if line == 0:
                    situation.append(SituationSector(num, s1, line, line))

                elif s1 != situation[num - 1].type:
                    if situation[num - 1].id == 1:
                        situation[num - 1].end_point = line
                    else:
                        situation[num - 1].end_point = line

                    num += 1

                    situation.append(SituationSector(num, s1, situation[num - 2].end_point, line))
            situation[-1].end_point = len(x) - 1

            print("успешно.\n")
            return situation

        def get_sectors(self):
            """Функция считывания участков и их параметров из исходных файлов."""

            print("    — Определяем морфометрические участки ... ", end="")
            # №, Описание участка, номер первой точки, номер последней точки,
            # коэффициент шероховатости, уклон ‰, координата x, координаты y
            lines_num = 0

            # Считываем количество строк с не пустыми координатами
            for line in __raw_data:
                if not isinstance(line[__x_coord_col], str):
                    lines_num += 1

            sectors = self.sectors  # Список участков
            x = self.x  # Координаты профиля X
            y = self.y  # Координаты профиля Y

            num = 1  # Номера участков

            ###
            # Перебираем все строки xls файла и ищем участки
            for line in range(lines_num):
                name = __raw_data[line][__sector_name_col].strip()  # Название участка
                # Коэффициент шероховатости
                roughness = __raw_data[line][__roughness_col]
                # Костыль обхода типа данных, нужен float
                try:
                    slope = float(__raw_data[line][__slope_col])  # Уклон
                except ValueError:
                    slope = __raw_data[line][__slope_col]

                # По первой строке создаём первый сектор
                if line == 0:
                    coord = ([], [])

                    sectors.append(ProfileSector(num, name, line, line, roughness, slope, coord))

                # Сравниваем имя предыдущего участка с текущим,
                # если не совпадают то создаем новый сектор:
                elif name.lower() != sectors[num - 1].name.lower():
                    # TODO: Проверить это условие
                    if sectors[num - 1].id == 1:  # Если первый участок
                        # Записываем номер последний точки - 1
                        sectors[num - 1].end_point = line
                    else:  # Если все остальные участки
                        # Записываем номер последний точки
                        # в предыдущий участок для всех остальных участков
                        sectors[num - 1].end_point = line

                    num += 1  # Увеличиваем номер сектора на 1
                    # Инициализируем кортеж координат для нового сектора
                    coord = ([], [])
                    sectors.append(
                        ProfileSector(
                            num,
                            name,
                            sectors[num - 2].end_point,
                            line,
                            roughness,
                            slope,
                            coord,
                        )
                    )

            # Проверка участков
            for sector in sectors:
                if sector.roughness == "":
                    print()
                    print("-----------------------------------------------------------")
                    print(f"Ошибка! В участке №{sector.id} «{sector.name}» не задан коэффициент шероховатости n.")
                    print("Программа будет завершена.\n")
                    sys.exit()
                elif sector.slope == "":
                    print()
                    print("-----------------------------------------------------------")
                    print(f"Ошибка! В участке №{sector.id} «{sector.name}» не задан уклон i.")
                    print("Программа будет завершена.\n")
                    sys.exit()

                if interactive and (sector.roughness < 0.015 or sector.roughness > 0.2):
                    print()
                    print("-----------------------------------------------------------")
                    print(
                        f"Обнаружен подозрительный коэффициент шероховатости\
                            на участке №{sector.id} «{sector.name}» — {sector.roughness}."
                    )
                    question_continue_app()

                if interactive and (sector.slope <= 0 or sector.slope > 900):
                    print()
                    print("-----------------------------------------------------------")
                    print(f"Обнаружен подозрительный уклон на участке №{sector.id} «{sector.name}» — {sector.slope}‰.")
                    question_continue_app()

            # Номер последней точки в последнем секторе
            sectors[-1].end_point = len(x) - 1

            # Записываем координаты и длины участков
            for sector in sectors:
                sector.coord = (
                    x[sector.start_point : sector.end_point + 1],
                    y[sector.start_point : sector.end_point + 1],
                )  # Координаты из начальной и конечной точек

            # Определяем последний сектор для анализа
            last_sector = sectors[-1] if sectors else None

            try:
                if last_sector:
                    # Максимальная отметка участка слева
                    self.max_l = max(split_list_by_min_value(last_sector.coord[1])[0])
                    # Максимальная отметка участка справа
                    self.max_r = max(split_list_by_min_value(last_sector.coord[1])[1])
            except Exception as exc:
                if not interactive:
                    raise ValueError("Ошибка в определении участков.") from exc
                print("\n\nОшибка в определении участков. Список участков:\n")
                for sector in sectors:
                    print(sector)
                print(f"Конкретная ошибка: {str(exc)}")
                print("Завершаем программу.")
                raise SystemExit

            print(f"успешно, найдено {len(sectors)} участка.")
            return sectors

        # Перебираем все строки, начиная со второй (min_row=2)
        # И получаем список сырых данных
        for row in sheet.iter_rows(min_row=2, values_only=True):
            # Проверяем, что строка не пустая
            if any(cell is not None and cell != "" for cell in row):
                # Заменяем None на пустую строку
                processed_row = [cell if cell is not None else "" for cell in row]
                __raw_data.append(processed_row)

        # Устанавливаем основные параметры морфоствора
        print("    — Устанавливаем основные параметры морфоствора ... ", end="")
        self.title = __raw_data[2][__description_col]  # Заголовок профиля
        self.date = __raw_data[3][__description_col]  # Дата профиля

        self.waterline = __raw_data[4][__description_col]  # Отметка уреза воды
        # Проверяем задан ли урез текстом, если нет округляем до 2 знаков
        if not isinstance(self.waterline, str):
            self.waterline = round(self.waterline, 2)

        self.dh = __raw_data[5][__description_col]  # Расчётный шаг по глубине
        self.coords = __raw_data[6][__description_col]  # Координаты

        # Считываем отметку предела размыва (в скобках можно указать границы)
        try:
            erosion_limit_list = [float(x.strip()) for x in __raw_data[7][__description_col].split(",")]
            # Предел размыва
            self.erosion_limit = erosion_limit_list[0]
            # координаты предела размыва
            self.erosion_limit_coord = erosion_limit_list[1:]
        except:
            self.erosion_limit = __raw_data[7][__description_col]

        self.top_limit = __raw_data[8][__description_col]  # Верхняя граница
        self.top_limit_description = __raw_data[9][__description_col]  # Описание верхней границы
        print("успешно!")

        # Считываем и записываем все точки x и y профиля
        print("    — Считываем координаты профиля ... ", end="")
        for i in range(len(__raw_data)):
            if not isinstance(__raw_data[i][__x_coord_col], str):
                self.x.append(__raw_data[i][__x_coord_col])
                self.y.append(__raw_data[i][__y_coord_col])
        print(f"успешно, найдено {len(self.x)} точки, длина профиля {self.x[-1]:.2f} м")

        self.ele_min = min(self.y)  # Минимальная отметка профиля
        self.ele_max = max(self.y)  # Максимальная отметка профиля

        # Заполнения таблицы обеспеченностей
        print("    — Считываем обеспеченности ... ", end="")
        for i in range(6, len(__raw_data[0])):
            prob_ind = __raw_data[0][i]
            prob_val = __raw_data[1][i]
            if prob_ind == prob_val == "":
                continue

            # Определяем РУВВ
            if str(prob_ind).endswith("*"):
                try:
                    self.probability.append([float(prob_ind[:-1]), prob_val])
                except ValueError:
                    self.probability.append([prob_ind[:-1], prob_val])
                # Устанавливаем индекс РУВВ из таблицы обеспеченностей
                self.design_water_level_index = len(self.probability) - 1
            else:
                self.probability.append([prob_ind, prob_val])

        # Удаляем пустые обеспеченности из списка обеспеченностей и проверяем их корректность
        self.__check_probability()

        print(f"успешно, найдено {len(self.probability)} обеспеченностей.")

        # Обработка и получение данных по секторам из "сырых" данных
        self.sectors = get_sectors(self)
        self.situation = get_situation(self)

    def __check_probability(self):
        """Проверка обеспеченностей на корректность."""
        for prob in self.probability:
            if prob[0] == "":
                raise ValueError(
                    f"Название обеспеченности не может быть пустым. Обеспеченность: '{prob[1]}', {self.title}"
                )

            if not isinstance(prob[1], (int, float)):
                raise ValueError(f"Некорректное значение обеспеченности '{prob[0]}': '{prob[1]}', {self.title}")

    def get_sectors_result(self):
        df = self.hydraulic_table.swaplevel(0, 1, axis=0)
        wl = self.levels_result.iloc[self.design_water_level_index]["H"]
        q, h, v, b, f = np.nan, np.nan, np.nan, np.nan, np.nan

        result = pd.DataFrame(
            columns=Index(
                [
                    "name",
                    "slope",
                    "roughness",
                    "consumption",
                    "depth",
                    "speed",
                    "width",
                    "area",
                ]
            ),
        )

        for sector in self.sectors:
            try:
                if wl >= df.loc[sector.name].index.min() and wl <= df.loc[sector.name].index.max():
                    fq = interpolate.interp1d(
                        df.loc[(sector.name), "Q"].index,
                        df.loc[(sector.name), "Q"].values,
                    )
                    fv = interpolate.interp1d(
                        df.loc[(sector.name), "V"].index,
                        df.loc[(sector.name), "V"].values,
                    )
                    fh = interpolate.interp1d(
                        df.loc[(sector.name), "Hср"].index,
                        df.loc[(sector.name), "Hср"].values,
                    )
                    fb = interpolate.interp1d(
                        df.loc[(sector.name), "B"].index,
                        df.loc[(sector.name), "B"].values,
                    )
                    ff = interpolate.interp1d(
                        df.loc[(sector.name), "F"].index,
                        df.loc[(sector.name), "F"].values,
                    )

                    q = float(fq(wl))
                    h = float(fh(wl))
                    v = float(fv(wl))
                    b = float(fb(wl))
                    f = float(ff(wl))
            except KeyError:
                q, h, v, b, f = np.nan, np.nan, np.nan, np.nan, np.nan

            row = {
                "name": sector.name,
                "slope": sector.slope,
                "roughness": sector.roughness,
                "consumption": q,
                "depth": h,
                "speed": v,
                "width": b,
                "area": f,
            }

            sector.consumption = q
            sector.speed = v
            sector.width = b
            sector.area = f
            sector.depth = h
            # Удаляем столбцы полностью состоящие из NaN для избежания предупреждения
            # Pandas: FutureWarning concatenation with empty or all-NA entries is deprecated
            result.dropna(axis=1, how="all", inplace=True)
            result = pd.concat([result, pd.DataFrame.from_records([row])], ignore_index=True)
            q, h, v, b, f = np.nan, np.nan, np.nan, np.nan, np.nan

        # Подбираем параметры суммирующей кривой
        sum_text = "Сумма"

        fq = interpolate.interp1d(df.loc[(sum_text), "Q"].index, df.loc[(sum_text), "Q"].values)
        fv = interpolate.interp1d(df.loc[(sum_text), "V"].index, df.loc[(sum_text), "V"].values)
        fh = interpolate.interp1d(df.loc[(sum_text), "Hср"].index, df.loc[(sum_text), "Hср"].values)
        fb = interpolate.interp1d(df.loc[(sum_text), "B"].index, df.loc[(sum_text), "B"].values)
        ff = interpolate.interp1d(df.loc[(sum_text), "F"].index, df.loc[(sum_text), "F"].values)

        q = round(float(fq(wl)), 3)
        h = round(float(fh(wl)), 3)
        v = round(float(fv(wl)), 3)
        b = round(float(fb(wl)), 3)
        f = round(float(ff(wl)), 3)

        sum_row = {
            "name": "Все участки",
            "slope": np.nan,
            "roughness": np.nan,
            "consumption": q,
            "depth": h,
            "speed": v,
            "width": b,
            "area": f,
        }

        result = pd.concat([result, pd.DataFrame.from_records([sum_row])], ignore_index=True)
        return result

    def get_min_sector(self):
        """
        Функция нахождения участка с наименьшей отметкой дна.

        :return: [Номер по списку, [Участок]]
        """

        sector_id = 0
        i = 0
        min_sector = self.sectors[0]

        for sector in self.sectors:
            if min(sector.coord[1]) < min(min_sector.coord[1]):
                min_sector = sector
                sector_id = i
            i += 1
        return (sector_id, min_sector)

    def get_q_max(self):
        """
        Функция нахождения максимальной обеспеченности и расхода воды по исходным данным.

        :return: [Обеспеченность, Расход]
        """
        q_max = float(self.probability[0][1])
        obsp = self.probability[0][0]
        for q in self.probability:
            if q_max <= q[1]:
                q_max = q[1]
                obsp = q[0]

        return (obsp, q_max)

    def calculate(self, *, levels_only=False):
        """Рассчитывает гидравлику створа, при необходимости без построения графиков."""
        # Значение расхода до которого необходимо
        # считать (максимальной введенная обеспеченности + 20%)
        consumption_check = self.get_q_max()[1] + (self.get_q_max()[1] * (config.PRC_CALCS_AFTER_MAX_Q / 100))

        # Проверяем задан ли расчётный шаг в исходных данных
        if isinstance(self.dh, str) or self.dh == 0:
            self.dh = 1
            dh = self.dh
        else:
            dh = self.dh

        # Переводим сантиметры приращения в метры
        dh = dh / 100

        # Уровень воды, с минимальным отступом
        water_level = min(self.y) + dh

        # Обнулённые переменные
        consumption_summ = 0
        area_summ = 0
        n = 0

        col = Index(["Участок", "УВ", "F", "B", "W", "Hср", "Hмакс", "R", "V", "Q", "Shezi"])
        df = pd.DataFrame(columns=col, dtype=float)
        # Первый расчётный элемент кривых со всеми нулями
        df = pd.concat(
            [
                df,
                pd.DataFrame.from_records([dict(zip(col, ["Сумма", self.ele_min, 0, 0, 0, 0, 0, 0, 0, 0, 0]))]),
                pd.DataFrame.from_records(
                    [
                        dict(zip(col, [sector.name, self.ele_min, 0, 0, 0, 0, 0, 0, 0, 0, 0]))
                        for sector in self.sectors
                        if min(sector.coord[1]) < water_level
                    ]
                ),
            ],
            ignore_index=True,
        )

        # Цикл расчёта до максимальной обеспеченности + 20% из исходных данных
        while consumption_summ < consumption_check:
            print(f"Выполняем расчёты для уровня {water_level:.2f}", end="\r")

            consumption_summ = 0
            wc_list = []
            area_list = []

            if config.OVERFLOW:
                # Расчёт по переполнению
                df = self._calc_overflow(water_level, col, df, wc_list)

            else:
                # Расчёт с заполнением по участкам
                df = self._calc_by_sectors(water_level, col, df, wc_list)

            consumption_summ += sum(wc_list)
            area_summ += sum(area_list)

            # Пустые значения для суммирующей кривой
            r_sum = dict(zip(col, ["Сумма", round(water_level, 2), 0, 0, 0, 0, 0, 0, 0, 0, 0]))
            df = pd.concat([df, pd.DataFrame.from_records([r_sum])], ignore_index=True)

            water_level += dh
            n += 1

        # TODO: remake to use one dataframe
        df = df.set_index(["УВ", "Участок"])
        water_levels = df.index.get_level_values(0).unique()

        # Заполняем суммирующие данные
        df.loc[(water_levels, "Сумма"), "F"] = df.groupby(level=0)["F"].transform("sum")
        df.loc[(water_levels, "Сумма"), "B"] = df.groupby(level=0)["B"].transform("sum")
        df.loc[(water_levels, "Сумма"), "Hср"] = df.groupby(level=0)["F"].transform("sum") / df.groupby(level=0)[
            "B"
        ].transform("sum")
        df.loc[(water_levels, "Сумма"), "Hмакс"] = df.groupby(level=0)["Hмакс"].transform("max")
        df.loc[(water_levels, "Сумма"), "Q"] = df.groupby(level=0)["Q"].transform("sum")
        df.loc[(water_levels, "Сумма"), "V"] = df.groupby(level=0)["Q"].transform("sum") / df.groupby(level=0)[
            "F"
        ].transform("sum")
        df.loc[(water_levels, "Сумма"), "Shezi"] = df.groupby(level=0)["Shezi"].transform("sum") / (
            df.groupby(level=0)["Shezi"].transform("count") - 1
        )
        df.loc[(water_levels, "Сумма"), "R"] = df.groupby(level=0)["R"].transform("sum")
        df.loc[(water_levels, "Сумма"), "W"] = df.groupby(level=0)["W"].transform("sum")
        df = df.fillna(0)

        # Интерполируем значения гидравлической кривой
        # для необходимых обеспеченностей и обновляем таблицу
        p_table = df.xs("Сумма", level="Участок")
        self.levels_result = self.get_prob_table(p_table)
        self.hydraulic_table = df
        if levels_only:
            return df
        self.smoothed_hydraulic_tables = self._make_smoothed_hydraulic_tables(df)
        self.smoothed_hydraulic_table = self.smoothed_hydraulic_tables.get("Сумма", pd.DataFrame())
        self.smoothed_curve_tables = self._make_smoothed_curve_tables(df, self.smoothed_hydraulic_tables)
        self.sectors_result = self.get_sectors_result()

        self.fig_qh = GraphQH(self)
        self.fig_qhv = GraphQHV(self)
        self.fig_qv = GraphQV(self)
        self.fig_vh = GraphVH(self)
        self.fig_qf = GraphQF(self)
        self.fig_fh = GraphFH(self)
        self.fig_qwvh = GraphQWVH(self)

        self.fig_profile = self.build_profile_figure()
        return df

    def build_profile_figure(self, scour_line=(), *, scales=None):
        """Строит поперечник из текущих результатов гидравлического расчёта."""
        bottom = min(y for _, y in scour_line) if scour_line else None
        figure = GraphProfile(self, scour_elevation=bottom)
        # Отрисовка смоченного периметра
        if config.PROFILE_WET_PERIMETER:
            figure.draw_wet_perimeter()

        # Отрисовка верхней границы сооружения
        if self.top_limit:
            figure.draw_top_limit(self.top_limit, text=self.top_limit_description)
        for line in self.top_limits:
            figure.draw_top_limit(line["elevation"], line["start_x"], line["end_x"], line["description"])

        # Отрисовка границы предельного размыва профиля
        if scour_line:
            figure.draw_scour_line(scour_line)
        elif self.erosion_limit and len(self.erosion_limit_coord) == 2:
            figure.draw_erosion_limit(
                self.erosion_limit,
                self.erosion_limit_coord[0],
                self.erosion_limit_coord[1],
            )
        elif self.erosion_limit and len(self.erosion_limit_coord) == 4:
            figure.draw_erosion_limit(
                self.erosion_limit,
                self.erosion_limit_coord[0],
                self.erosion_limit_coord[1],
                self.erosion_limit_coord[2],
                self.erosion_limit_coord[3],
            )
        elif self.erosion_limit:
            figure.draw_erosion_limit(self.erosion_limit)

        # Отрисовка расчетных уровней воды на графике профиля
        figure.draw_levels_on_profile(self.levels_result, scales=scales)
        figure._update_limit()
        return figure

    @staticmethod
    def _make_smoothed_hydraulic_tables(hydraulic_table):
        """Создаёт отдельные адаптивно скорректированные таблицы Q(H).

        Исходная таблица расчёта остаётся без изменений; сглаженные значения
        используются только для графика и основного столбца Q в отчёте.
        """
        columns = ["УВ", "Q"]
        if not config.HYDRAULIC_CURVE_SMOOTHED:
            return {}

        result = {}
        tolerance = max(float(config.HYDRAULIC_CURVE_SMOOTHING_TOLERANCE), 0.0)
        intervals = max(int(config.HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL), 1)
        for name, series in hydraulic_table.groupby(level="Участок", sort=False):
            # Уникальные уровни и сортировка нужны для корректного локального анализа Q(H).
            points = series.reset_index()[["УВ", "Q"]].dropna().sort_values("УВ")
            points = points.drop_duplicates(subset="УВ", keep="last")
            if len(points) < 4:
                result[name] = points.rename(columns={"УВ": "УВ", "Q": "Q"})[columns].copy()
                continue

            levels = points["УВ"].to_numpy(dtype=float)
            flows = points["Q"].to_numpy(dtype=float)
            flow_range = float(np.ptp(flows))
            if flow_range == 0:
                result[name] = pd.DataFrame({"УВ": levels, "Q": flows})
                continue

            initial_count = min(
                max(int(config.HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS), 0),
                len(points),
            )
            initial_levels = levels[:initial_count]
            initial_flows = flows[:initial_count]
            valid_initial_count = 0
            previous_flow = 0.0
            for flow in initial_flows:
                # Закрепляем только начало, которое уже отвечает ограничениям Q >= 0 и неубывания.
                if flow < 0 or flow < previous_flow:
                    break
                valid_initial_count += 1
                previous_flow = flow

            smooth_levels, smooth_flows = Morfostvor._adaptively_smooth_curve(
                levels,
                flows,
                tolerance=tolerance,
                sample_factor=intervals,
                preserve_initial=valid_initial_count,
                require_monotone_nonnegative=True,
            )
            result[name] = pd.DataFrame({"УВ": smooth_levels, "Q": smooth_flows})
        return result

    @staticmethod
    def _project_monotone_nonnegative(values, minimum=0.0):
        """Приводит значения к неотрицательной неубывающей последовательности.

        Соседние блоки, нарушающие порядок, объединяются и заменяются средним
        (алгоритм изотонической регрессии). ``minimum`` задаёт нижнюю границу,
        например расход последней закреплённой начальной точки.
        """
        blocks = []
        for value in np.asarray(values, dtype=float):
            blocks.append([max(value, minimum), 1])
            while len(blocks) > 1 and blocks[-2][0] > blocks[-1][0]:
                # Объединяем блоки с учётом числа узлов, чтобы получить среднее по всем значениям.
                right_value, right_weight = blocks.pop()
                left_value, left_weight = blocks.pop()
                weight = left_weight + right_weight
                blocks.append([(left_value * left_weight + right_value * right_weight) / weight, weight])

        projected = []
        for value, weight in blocks:
            projected.extend([value] * weight)
        return np.asarray(projected, dtype=float)

    @staticmethod
    def _adaptively_smooth_curve(
        independent,
        dependent,
        tolerance,
        sample_factor,
        preserve_initial=0,
        require_monotone_nonnegative=False,
    ):
        """Корректирует только изолированные скачки и возвращает координаты линии.

        Изолированный скачок определяется по центральным отклонениям от отрезков
        между соседями: одиночное отклонение или пара соседних отклонений должны
        заметно превышать локальный фон. Если скачков нет, исходные координаты
        возвращаются без изменений. При коррекции линия между узлами строится PCHIP.
        """
        x_values = np.asarray(independent, dtype=float)
        original = np.asarray(dependent, dtype=float)
        corrected = original.copy()
        threshold = max(float(np.ptp(original)) * max(float(tolerance), 0.0), np.finfo(float).eps)
        first_check = max(2, int(preserve_initial))
        detected_regions = []
        residual = np.zeros(len(original), dtype=float)
        for index in range(1, len(original) - 1):
            predicted = np.interp(
                x_values[index],
                [x_values[index - 1], x_values[index + 1]],
                [original[index - 1], original[index + 1]],
            )
            residual[index] = original[index] - predicted

        # Пара противоположных отклонений указывает на краткий скачок с возвратом к тренду.
        corrected_indices = set()
        for index in range(first_check, len(original) - 2):
            next_index = index + 1
            if residual[index] * residual[next_index] >= 0:
                continue
            if min(abs(residual[index]), abs(residual[next_index])) <= threshold:
                continue
            outer_deviation = max(
                abs(residual[index - 1]) if index > 1 else 0.0,
                abs(residual[next_index + 1]) if next_index + 1 < len(original) - 1 else 0.0,
            )
            if max(abs(residual[index]), abs(residual[next_index])) <= 2 * outer_deviation:
                continue

            corrected[index : next_index + 1] = np.interp(
                x_values[index : next_index + 1],
                [x_values[index - 1], x_values[next_index + 1]],
                [original[index - 1], original[next_index + 1]],
            )
            corrected_indices.update((index, next_index))
            detected_regions.append((index, next_index))

        # Дополнительно обрабатываем одиночный выброс, окружённый точками на близком тренде.
        for index in range(first_check, len(original) - 1):
            if index in corrected_indices:
                continue
            neighbor_deviation = max(abs(residual[index - 1]), abs(residual[index + 1]))
            if abs(residual[index]) > threshold and abs(residual[index]) > 2 * neighbor_deviation:
                corrected[index] = np.interp(
                    x_values[index],
                    [x_values[index - 1], x_values[index + 1]],
                    [original[index - 1], original[index + 1]],
                )
                detected_regions.append((index, index))

        # Ослабляем колебания по соседству со скачком, плавно уменьшая влияние к границам окна.
        window = max(int(config.HYDRAULIC_CURVE_SMOOTHING_WINDOW), 0)
        strength = float(np.clip(config.HYDRAULIC_CURVE_SMOOTHING_STRENGTH, 0.0, 1.0))
        for region_start, region_end in detected_regions:
            left = max(region_start - window, int(preserve_initial), 0)
            right = min(region_end + window, len(corrected) - 1)
            if right - left < 2 or strength == 0:
                continue

            baseline = np.interp(
                x_values[left : right + 1],
                [x_values[left], x_values[right]],
                [corrected[left], corrected[right]],
            )
            for index in range(left + 1, right):
                distance = max(region_start - index, index - region_end, 0)
                taper = 1.0 - distance / (window + 1) if window else 1.0
                weight = strength * max(taper, 0.0)
                corrected[index] = corrected[index] * (1.0 - weight) + baseline[index - left] * weight

        if require_monotone_nonnegative and (np.any(corrected < 0) or np.any(np.diff(corrected) < 0)):
            anchor_count = min(max(int(preserve_initial), 0), len(corrected))
            if anchor_count:
                corrected[anchor_count:] = Morfostvor._project_monotone_nonnegative(
                    corrected[anchor_count:], minimum=corrected[anchor_count - 1]
                )
            else:
                corrected = Morfostvor._project_monotone_nonnegative(corrected)

        # При отсутствии скачков совпадение точек точное: глобальное сглаживание не применяется.
        if np.array_equal(corrected, original) or len(corrected) < 3:
            return x_values.copy(), corrected

        curve = interpolate.PchipInterpolator(x_values, corrected)
        sample_count = max((len(x_values) - 1) * max(int(sample_factor), 1) + 1, len(x_values))
        sample_x = np.unique(np.concatenate((np.linspace(x_values[0], x_values[-1], sample_count), x_values)))
        return sample_x, curve(sample_x)

    @staticmethod
    def _make_smoothed_curve_tables(hydraulic_table, smoothed_hydraulic_tables):
        """Строит отдельные таблицы сглаженных координат для всех графических зависимостей."""
        if not config.HYDRAULIC_CURVE_SMOOTHED:
            return {}

        result = {}
        tolerance = max(float(config.HYDRAULIC_CURVE_SMOOTHING_TOLERANCE), 0.0)
        intervals = max(int(config.HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL), 1)
        # Для Q(H) используем специальную монотонную кривую с закреплённым началом.
        for name, table in smoothed_hydraulic_tables.items():
            if not table.empty:
                result[(name.lower(), "Q", "УВ")] = table[["Q", "УВ"]].copy()

        # Здесь задаётся графическая пара и независимая переменная аппроксимации.
        relations = [
            ("Q", "V", "Q", "V"),
            ("V", "УВ", "УВ", "V"),
            ("F", "УВ", "УВ", "F"),
            ("Q", "F", "Q", "F"),
        ]
        for name, series in hydraulic_table.groupby(level="Участок", sort=False):
            points = series.reset_index()
            for plot_x, plot_y, independent, dependent in relations:
                data = points[[independent, dependent]].dropna().sort_values(independent)
                data = data.drop_duplicates(subset=independent, keep="last")
                if data.empty:
                    continue

                x_values = data[independent].to_numpy(dtype=float)
                y_values = data[dependent].to_numpy(dtype=float)
                value_range = float(np.ptp(y_values))
                if value_range == 0:
                    smooth_x = x_values.copy()
                    smooth_y = y_values.copy()
                else:
                    smooth_x, smooth_y = Morfostvor._adaptively_smooth_curve(
                        x_values,
                        y_values,
                        tolerance=tolerance,
                        sample_factor=intervals,
                        preserve_initial=config.HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS,
                    )

                if plot_y == "УВ":
                    curve = pd.DataFrame({plot_x: smooth_y, plot_y: smooth_x})
                else:
                    curve = pd.DataFrame({plot_x: smooth_x, plot_y: smooth_y})
                result[(name.lower(), plot_x, plot_y)] = curve
        return result

    def _calc_by_sectors(self, water_level, col, df, wc_list):
        for sector in self.sectors:
            x = sector.coord[0]
            y = sector.coord[1]

            if min(y) < water_level:
                # Сектор воды и основные его параметры
                water = WaterSection(x, y, water_level)

                # Расчёт параметров для воды
                calc = ComputeCVQ(
                    h=water.average_depth,
                    n=sector.roughness,
                    i=sector.slope,
                    a=water.area,
                    p=water.wet_perimeter,
                    r=water.r_hydraulic,
                )

                wc_list.append(calc.q)

                # Добавляем в список с значения по секторам
                r = dict(
                    zip(
                        col,
                        [
                            sector.name,
                            round(water_level, 2),
                            water.area,
                            water.width,
                            water.wet_perimeter,
                            water.average_depth,
                            water.max_depth,
                            water.r_hydraulic,
                            calc.v,
                            calc.q,
                            calc.shezi,
                        ],
                    )
                )

                # Добавляем в список с результирующими значениями значения по секторам
                # для последующего суммирования/вычисления средних значений
                df = pd.concat([df, pd.DataFrame.from_records([r])], ignore_index=True)
        return df

    def _calc_overflow(self, water_level, col, df, wc_list):
        # Сектор с минимальной отметкой
        min_sector = self.get_min_sector()

        # Исходные сектора для расчёта (сектор, содержащий минимальную отметку)
        calc_sectors = [min_sector[0]]
        for i in calc_sectors:
            sector = self.sectors[i]
            x = sector.coord[0]
            y = sector.coord[1]

            # Максимальная отметка слева
            left_max_ele = max(split_list_by_min_value(y)[0])
            # Максимальная отметка справа
            right_max_ele = max(split_list_by_min_value(y)[1])

            # Проверка на перелив через границы участка
            if (water_level >= left_max_ele) and (i - 1 not in calc_sectors) and (i - 1 >= 0):
                calc_sectors.append(i - 1)
            if (water_level >= right_max_ele) and (i + 1 not in calc_sectors) and (i + 1 <= len(self.sectors) - 1):
                calc_sectors.append(i + 1)

            # Инициализация переменной water
            water = None

            # Сектор воды и основные его параметры
            # Расчетный участок является участком с минимальными отметками
            # либо расчёт выполняется с одновременным заполнением
            # начинаем заполнять с точки с минимальной отметкой
            if sector.id == min_sector[1].id:
                water = WaterSection(
                    x,
                    y,
                    water_level,
                    start_point=sector.coord[0][sector.coord[1].index(min(sector.coord[1]))],
                )

            # Расчетный участок находится слева от начального
            # начинаем заполнять с крайней правой точки
            elif sector.id < min_sector[1].id:
                water = WaterSection(x, y, water_level, start_point=self.x[sector.end_point])

            # Расчетный участок находится справа от начального
            # начинаем заполнять с крайней левой точки
            elif sector.id > min_sector[1].id:
                water = WaterSection(x, y, water_level, start_point=self.x[sector.start_point])

            # Проверка на инициализацию объекта water
            if water is None:
                continue

            # Расчёт параметров для воды
            calc = ComputeCVQ(
                h=water.average_depth,
                n=sector.roughness,
                i=sector.slope,
                a=water.area,
                p=water.wet_perimeter,
                r=water.r_hydraulic,
            )

            wc_list.append(calc.q)

            r = dict(
                zip(
                    col,
                    [
                        sector.name,
                        round(water_level, 2),
                        water.area,
                        water.width,
                        water.wet_perimeter,
                        water.average_depth,
                        water.max_depth,
                        water.r_hydraulic,
                        calc.v,
                        calc.q,
                        calc.shezi,
                    ],
                )
            )

            # Добавляем в список с результирующими значениями значения по секторам
            # для последующего суммирования/вычисления средних значений
            df = pd.concat([df, pd.DataFrame.from_records([r])], ignore_index=True)

        return df

    def get_prob_table(self, df: pd.DataFrame):
        result = pd.DataFrame(columns=Index(["P", "Q", "H", "V", "F"]))

        for prob in self.probability:
            fq = interpolate.interp1d(df["Q"], df.index)
            fv = interpolate.interp1d(df["Q"], df["V"])
            ff = interpolate.interp1d(df["Q"], df["F"])
            h = float(fq(prob[1]))
            v = float(fv(prob[1]))
            f = float(ff(prob[1]))

            # Удаляем столбцы полностью состоящие из NaN для избежания предупреждения
            # Pandas: FutureWarning concatenation with empty or all-NA entries is deprecated
            result.dropna(axis=1, how="all", inplace=True)
            result = pd.concat(
                [
                    result,
                    pd.DataFrame.from_records([{"P": prob[0], "H": h, "Q": prob[1], "V": v, "F": f}]),
                ],
                ignore_index=True,
            )

        return result

    def get_topography_table(self):
        # Создаем базовый словарь с координатами
        data = {
            "x": self.x,
            "h": self.y,
        }

        # Инициализируем списки для данных о секторах
        sectors = []
        roughness = []
        slope = []

        # Заполняем списки данными из секторов
        for sector in self.sectors:
            for _ in range(sector.start_point, sector.end_point):
                sectors.append(sector.name)
                roughness.append(sector.roughness)
                slope.append(sector.slope)
            # Дописываем данные для последней точки
            if sector == self.sectors[-1]:
                sectors.append(sector.name)
                roughness.append(sector.roughness)
                slope.append(sector.slope)

        # Добавляем данные в основной словарь
        data["sectors"] = sectors
        data["roughness"] = roughness
        data["slope"] = slope

        # Создаем DataFrame и возвращаем его
        return pd.DataFrame(data)


def xls_calculate_hydraulic(in_filename, out_filename, page=None):
    """
    Выполнение гидравлических расчетов и создание отчета по результатам расчетов.
    Исходные данные представлены в in_filename (xls файл).
    По умолчанию расчеты производятся для всех листов xls файла.
    Если задан параметр page, расчет производится только
    для указанной страницы. По результат создается out_filename
    (результирующий отчет в формате docx).

        :param in_filename: Входные данные по створам (.xls файл)
        :param out_filename: Результаты расчетов  (.docx файл)
        :param page=None: Номер страницы в xls файле,
    по умолчанию None (расчеты производятся для всего документа)
    """
    __start_time = time.time()
    # Создаем родительскую папку, если она не существует
    Path(out_filename).parents[0].mkdir(parents=True, exist_ok=True)

    # Удаляем предыдущий отчет, если включена перезапись файла
    if config.REWRITE_DOC_FILE:
        try:
            os.remove(out_filename)
        except FileNotFoundError:
            pass
        except PermissionError:
            print(f"\nОшибка! Программа не может получить доступ к файлу {out_filename}, возможно он открыт?")
            print("Программа будет завершена.")
            sys.exit(35)

    page_quantity = get_xls_sheet_quantity(in_filename)
    stvors = []

    def single_page(in_filename, out_filename, page):
        """Выполнение расчета одной страницы исходных данных из xls файла.

        Args:
            in_filename (str): _description_
            out_filename (str): _description_
            page (ind): _description_

        Returns:
            Morfostvor(): Возвращает объект морфоствора с выполненными расчетами, и сохраняет отчет
        """
        __start_time = time.time()
        stvor = Morfostvor()
        stvor.read_xls(in_filename, page)
        stvor.calculate()
        __compute_time = time.time() - __start_time
        __report_start_time = time.time()
        if config.SAVE_REPORT:
            generate_morfostvor_report(stvor, out_filename)
        if config.PROFILE_SAVE_PICTURES or config.CURVE_SAVE_PICTURES:
            save_graphic(stvor, str(Path(out_filename).parents[0]))

        print(f"\n------------------------ Файл {out_filename} сохранён успешно ------------------------\n")
        if config.DEBUG:
            print(f"--- Расчеты: {__compute_time:.4f} секунд ---")
            print(f"--- Сборка отчета: {time.time() - __report_start_time:.4f} секунд ---")
            print(f"--- Всего: {time.time() - __start_time:.4f} секунд ---\n")
        return stvor

    # Расчет для всех листов xls файла
    if page is None:
        for i in range(page_quantity):
            stvors.append(single_page(in_filename, out_filename, i))

        if config.SAVE_REPORT:
            # Вставка сводных таблиц
            __summary_start_time = time.time()
            insert_summary_QV_tables(stvors, out_filename)
            if config.DEBUG:
                print(f"\n--- Вставка сводных таблиц: {time.time() - __summary_start_time:.4f} секунд ---")

    # Расчет только одного листа xls файла
    elif isinstance(page, int):
        single_page(in_filename, out_filename, page)

    else:
        print("Номер листа должен быть целым числом.")
        sys.exit(0)

    if config.DEBUG:
        print(f"--- Итого: {time.time() - __start_time:.4f} секунд ---\n")
