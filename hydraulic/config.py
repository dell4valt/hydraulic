# -*- coding: utf-8 -*-

PROFILE_LEVELS_TABLE = True  # Отображение уровней воды различных обеспеченностей на графике профиля
PROFILE_LEVELS_TABLE_LINES = True  # Линии сносок от урезов воды к значению в таблицу уровней
PROFILE_WATER_LEVEL_NOTE = True  # Отображение примечания о урезе воды
PROFILE_LEVELS_TITLE = True  # Отображение подписи уровней воды на профилях
PROFILE_SECTOR_LABEL = True  # Отображение названия, длины и разделителя по участкам
PROFILE_SECTOR_FILL = False  # Заливка участков профиля на графике
PROFILE_SECTOR_BOTTOM_LINE = False  # Цвет линии дна по участкам
PROFILE_WATER_FILL = True  # Заливка урезов
LONGITUDINAL_WATER_FILL = True  # Заливка воды на продольном чертеже
LONGITUDINAL_SHOW_SHEET_NUMBER = True
LONGITUDINAL_SPLIT_SHEETS = True  # Разбивка продольного чертежа на листы
LONGITUDINAL_SHEET_FORMATS = {
    "A4, альбомный": (297, 210),
    "A4, книжный": (210, 297),
    "A3, альбомный": (420, 297),
    "A3, книжный": (297, 420),
}

LONGITUDINAL_SHEET_FORMAT = "A3, альбомный"
EXPORT_SHEET_FORMATS = {
    **LONGITUDINAL_SHEET_FORMATS,
    "A2, альбомный": (594, 420),
    "A2, книжный": (420, 594),
    "A1, альбомный": (841, 594),
    "A1, книжный": (594, 841),
    "A0, альбомный": (1189, 841),
    "A0, книжный": (841, 1189),
}
EXPORT_SHEET_FORMAT = "A3, альбомный"
EXPORT_LONGITUDINAL_SHEET_FORMAT = EXPORT_SHEET_FORMAT
EXPORT_FIRST_FORM = 5
EXPORT_NEXT_FORM = 6
LONGITUDINAL_LINE_COLORS = {}
LONGITUDINAL_PROBABILITY_COLORS = {"0.5": "#007e69", "1": "#844a94", "5": "#b76300", "10": "#38597d", "95": "#8d5968"}
PROFILE_WET_PERIMETER = False  # Отрисовка смоченного периметра (для отладки)
PROFILE_WET_PERIMETER_NUM = 25  # Количество периметров выше урезов
PROFILE_EROSION_LIMIT = True  # Отрисовка отметки предельного размыва
PROFILE_EROSION_LIMIT_FULL = (
    False  # Линия предельного размыва во всю длину профиля (False то только по участкам русла и протоки)
)
PROFILE_SIMPLIFY_POINTS = True  # Сокращение накладывающихся точек на профиле
PROFILE_TOP_LIMIT = True  # Отрисовка низа ограничивающее сооружения
PROFILE_SAVE_PICTURES = True  # Сохранение рисунков поперечников в отдельные файлы
HYDRAULIC_CURVE = True  # Отрисовка графика гидравлической кривой
HYDRAULIC_CURVE_SMOOTHED = True  # Сглаживать все графики кривых, сохраняя на них исходные расчётные точки
HYDRAULIC_CURVE_RAW_POINTS_ALPHA = 0.1  # Прозрачность заливки исходных расчётных точек на графиках
HYDRAULIC_CURVE_SMOOTHING_TOLERANCE = 0.01  # Порог локального скачка как доля диапазона параметра кривой
HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL = 2  # Число отрезков для отображения исправленных участков
HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS = 1  # Число допустимых начальных точек, закрепляемых на линии
HYDRAULIC_CURVE_SMOOTHING_WINDOW = 3  # Число соседних точек с каждой стороны скачка для локального сглаживания
HYDRAULIC_CURVE_SMOOTHING_STRENGTH = 0.5  # Доля локального сглаживания в диапазоне от 0 до 1
HYDRAULIC_CURVE_LEVELS = True  # Отрисовка расчётных уровней на графике гидравлической кривой
HYDRAULIC_AND_SPEED_CURVE = False  # Отрисовка графика гидравлической кривой с совмещенным графиком скорости
SPEED_CURVE = False  # Отрисовка графика кривой скоростей
SPEED_CURVE_LEVELS = True  # Отрисовка расчётных скоростей на графике кривой скоростей
SPEED_VH_CURVE = False  # Отрисовка графика кривой скоростей от уровня
AREA_CURVE = False  # Отрисовка графика кривой площадей
AREA_FH_CURVE = False  # Отрисовка графика кривой площадей от уровня
QWVH_CURVE = True  # Отрисовка трех графиков (расходов, площади и скорости от уровня)
CURVE_SAVE_PICTURES = False  # Сохранение рисунков кривой в отдельные файлы
CURVE_HIDE_GRID = False  # Скрыть сетку на графиках кривых
GRAPHICS_TITLES = True  # Отрисовка названия на графиках
GRAPHICS_TITLES_TEXT = False  # Подпись графиков текстом
REWRITE_DOC_FILE = True  # Перезапись экспортируемого файла
DOC_TABLE_SHORT = True  # Укороченный вариант таблицы гидравлической кривой
SITUATION_COLORS = True  # Отрисовка заливки цветом подложки ситуации (в подвале)

ALTITUDE_SYSTEM = "БС"  # Подпись базовой системы высот (м БС, БС77, абс. и т.д.)

TEMP_DIR_NAME = "TEMP"  # Название временной папки
GRAPHICS_DIR_NAME = "Графика"  # Название папки экспорта графики

# Формула расчёта скорости движения
# 1 — Расчёт обычной воды; 2 — Расчёт водокаменного селевого потока; 3 — Расчёт грязекаменного селевого потока
CALC_TYPE = 1  # Выбор типа варианта расчёта
USE_H_INSTEAD_R = True  # Использовать среднюю глубину вместо гидравлического радиуса
PRC_CALCS_AFTER_MAX_Q = 5  # Сколько считать после достижения максимального расчетного расхода воды (процентов)

# Выбор формулы расчета коэффициента Шези
# Доступные
SHEZI_TYPE_DEFAULTS = [
    "Маннинга (СП 529.1325800.2023)",
    "Павловского-Железнякова",
    "Павловского",
    "Железнякова",
    "Гидрорасчеты",
    "Агроскина",
    "СП 33-101-2003",
]
SHEZI_TYPE = "Маннинга (СП 529.1325800.2023)"  # Выбранная формула расчета коэффициента Шези

# Расчёт с переливом через бровку (True) или с заполнением всех секторов (False)
OVERFLOW = False

# Разрешение экспортируемых графиков
FIG_DPI = 300

# Размер профиля для вставки в отчет: (16.5, 14); для А3 (28, 14)
PROFILE_SIZE = (16.5, 14)

# Режим отладки (вывод информации о скорости выполнения модулей)
DEBUG = True
SAVE_REPORT = False

COLOR = {
    "text": "black",  # Основной для текста
    "bottom_text": "black",  # Основной текст в подвале
    "bottom_text_secondary": "gray",  # Второстепенный текст в подвале
    "title_text": "black",  # Заголовок профиля и графика Q(h)
    "border": "black",  # Основные линии
    "profile_bottom": "saddlebrown",  # Линия дна
    "profile_point_line": "black",  # Вертикальные линии от точек до подвала
    "sector_text": "gray",  # Подписи названия и ширины участков на профиле
    "sector_line": "gray",  # Линии разграничения участков
    "water_line": "dodgerblue",  # Линия уреза воды
    "water_reference_line": "navy",  # Линий сноски уреза воды
    "water_fill": "deepskyblue",  # Заливка воды
    "water_level_text": "navy",  # Подписи уровней воды
    "erosion_limit_line": "red",  # Линия предельного размыва
    "erosion_limit_text": "darkred",  # Текст предельного размыва
    "top_limit_line": "silver",  # Линия ограничения верхнего сооружения
    "top_limit_text": "gray",  # Текст ограничения верхнего сооружения
    "ax_label_text": "black",  # Подписи заголовка осей
    "ax_value_text": "black",  # Подписи значений осей
    "ax_grid": "silver",  # Сетка профиля, основной цвет
    "ax_grid_sub": "whitesmoke",  # Сетка профиля, вспомогательный цвет
    "levels_table": "black",  # Таблица с уровнями
}

FONT_SIZE = {
    "title": 20,  # Заголовок профиля и графика Q(h)
    "ax_label": 16,  # Подписи заголовка осей
    "water_level": 12,  # Урез воды
    "erosion_limit": 12,
    "top_limit": 12,
    "ax_major": 12,  # Значений основных осей
    "ax_minor": 8,  # Значений вспомогательных осей
    "bottom_main": 12,  # Основной для текста в подвале
    "bottom_medium": 10,
    "bottom_small": 8,  # Основной для текста в подвале
    "bottom_description": 14,  # Описание элементов подвала
    "levels_table": 12,  # Таблица уровней различных обеспеченностей
    "legend": 12,  # Легенда на графике гидравлической кривой
}

LINE_WIDTH = {
    "ax_border": 2,  # Основные линии осей
    "water_line": 2,  # Линия уреза воды
    "erosion_limit_line": 3,  # Линия предельного размыва
    "top_limit_line": 2,  # Линия ограничения верхнего сооружения
    "sector_line": 1,  # Линии разделителя участков
    "profile_bottom": 3,  # Линия дна
    "profile_point_line": 0.8,  # Вертикальные линии от точек до подвала
    "profile_footer_divider": 1,  # Линия разделителя подвала
}

TRANSPARENCY = {
    "profile_footer_divider": 0.5,  # Линия разделителя подвала
    "profile_footer_divider_situation": 1,  # Линия разделителя подвала
}

PADDING = {
    "ax_tick_labels": 8,  # Отступ от оси подписей значений осей на графиках кривых
    "ax_profile_tick_labels": 8,  # Отступ от оси подписей значений осей на графике профиля
}

STRING = {"table": "Таблица — ", "figure": "Рисунок — "}

# Число десятичных знаков только при выводе данных.
DECIMALS = {
    "station": 2, "elevation": 2, "roughness": 3, "slope": 3, "gradient": 5, "flow": 2,
    "speed": 2, "depth": 3, "width": 2, "area": 2, "coefficient": 3,
}
