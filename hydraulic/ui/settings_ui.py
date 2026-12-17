"""Редактируемые параметры гидравлического приложения."""

from contextlib import nullcontext

import streamlit as st
from matplotlib.colors import to_hex

from hydraulic.longitudinal_graph import longitudinal_level_colors, profile_line_levels
from hydraulic.project import DEFAULT_SETTINGS, probability_color_key

import hydraulic.config as config
from hydraulic.ui import notifications as notify
from hydraulic.ui.project_ui import CALC_LABELS, save_applied_settings


SETTINGS_CATEGORIES = {
    "calculation": "Гидравлический расчёт",
    "profile": "Поперечный профиль",
    "longitudinal": "Продольный профиль",
    "graphs": "Графики",
    "report": "Отчёт",
    "style": "Оформление",
    "precision": "Округление",
}


def _render_flag_groups(groups, flags, key_prefix):
    for heading, names in groups:
        st.subheader(heading)
        columns = st.columns(2)
        for index, name in enumerate(names):
            label, help_text = flags[name]
            columns[index % 2].checkbox(
                label, value=getattr(config, name), help=help_text, key=f"{key_prefix}{name}",
            )


def render_settings_form(key_prefix: str = "cfg_", *, category=None, actions=None, saved_settings=None) -> bool:
    """Редактирует настройки проекта на странице или в диалоге."""
    standalone = actions is not None
    if not standalone:
        st.markdown("### Настройки расчёта и оформления")
    st.caption("Сохранённые настройки применяются ко всем створам текущего проекта.")
    color_labels = {
        "text": "Основной текст",
        "bottom_text": "Текст в подвале",
        "bottom_text_secondary": "Второстепенный текст в подвале",
        "title_text": "Заголовки графиков",
        "border": "Границы",
        "profile_bottom": "Линия дна профиля",
        "profile_point_line": "Линии от точек профиля",
        "sector_text": "Подписи участков",
        "sector_line": "Разделители участков",
        "water_line": "Линия уровня воды",
        "water_reference_line": "Линии сносок уровня воды",
        "water_fill": "Заливка воды",
        "water_level_text": "Подписи уровня воды",
        "erosion_limit_line": "Линия предельного размыва",
        "erosion_limit_text": "Подпись предельного размыва",
        "top_limit_line": "Линия верхнего ограничения",
        "top_limit_text": "Подпись верхнего ограничения",
        "ax_label_text": "Подписи осей",
        "ax_value_text": "Значения на осях",
        "ax_grid": "Основная сетка",
        "ax_grid_sub": "Вспомогательная сетка",
        "levels_table": "Таблица уровней",
    }
    font_labels = {
        "title": "Заголовок графика",
        "ax_label": "Название оси",
        "water_level": "Подписи уровня воды",
        "erosion_limit": "Подписи размыва",
        "top_limit": "Подписи верхнего ограничения",
        "ax_major": "Основные деления осей",
        "ax_minor": "Вспомогательные деления осей",
        "bottom_main": "Основной текст в подвале",
        "bottom_medium": "Средний текст в подвале",
        "bottom_small": "Мелкий текст в подвале",
        "bottom_description": "Описание в подвале",
        "levels_table": "Таблица уровней",
        "legend": "Легенда графика",
    }
    line_labels = {
        "ax_border": "Рамка осей",
        "water_line": "Линия уреза воды",
        "erosion_limit_line": "Линия предельного размыва",
        "top_limit_line": "Линия верхнего ограничения",
        "sector_line": "Разделители участков",
        "profile_bottom": "Линия дна профиля",
        "profile_point_line": "Линии от точек профиля к подвалу",
        "profile_footer_divider": "Разделитель подвала",
    }
    padding_labels = {
        "ax_tick_labels": "Подписи делений графиков",
        "ax_profile_tick_labels": "Подписи делений профиля",
    }

    with nullcontext() if standalone else st.form(f"{key_prefix}settings_form"):
        if standalone:
            # Keep all widgets mounted so switching categories preserves edits.
            st.html(f"""
                <style>
                .st-key-settings_sections
                div:has(> .stVerticalBlock[class*="st-key-settings_section_"]:not(.st-key-settings_section_{category})) {{
                    display: none;
                }}
                </style>
            """)
            sections = st.container(key="settings_sections")
            tabs = [sections.container(key=f"settings_section_{name}") for name in SETTINGS_CATEGORIES]
        else:
            tabs = st.tabs(list(SETTINGS_CATEGORIES.values()))
        calculation_tab, profile_tab, longitudinal_tab, graphs_tab, report_tab, style_tab, precision_tab = tabs
        with precision_tab:
            st.subheader("Знаки после запятой")
            st.caption("Точность отображения в интерфейсе, на графиках и в отчёте. Исходные данные и расчёты сохраняют свою точность.")
            labels = {
                "station": "Пикетаж и расстояния, м", "elevation": "Отметки и уровни, м",
                "roughness": "Коэффициент шероховатости n", "slope": "Уклоны, ‰", "gradient": "Уклоны, м/м",
                "flow": "Расход, м³/с", "speed": "Скорость, м/с",
                "depth": "Глубины, радиус и размыв, м", "width": "Ширина и смоченный периметр, м",
                "area": "Площадь, м²", "coefficient": "Коэффициенты Шези и K",
            }
            decimals = {}
            columns = st.columns(2)
            for i, (kind, label) in enumerate(labels.items()):
                decimals[kind] = columns[i % 2].number_input(
                    label, min_value=0, max_value=6, value=config.DECIMALS[kind],
                    key=f"{key_prefix}DECIMALS_{kind}",
                )
            if decimals["roughness"] < 2:
                notify.warning("При такой точности малые значения n могут отображаться как ноль.")
        with calculation_tab:
            st.subheader("Метод расчёта")
            flow_column, shezi_column = st.columns(2)
            chosen_calc = flow_column.selectbox(
                "Тип расчёта",
                CALC_LABELS,
                index=config.CALC_TYPE - 1,
                help="Определяет формулу расчёта скорости потока для воды или селевого потока.",
                key=f"{key_prefix}CALC_TYPE",
            )
            chosen_shezi = shezi_column.selectbox(
                "Формула коэффициента Шези",
                config.SHEZI_TYPE_DEFAULTS,
                index=config.SHEZI_TYPE_DEFAULTS.index(config.SHEZI_TYPE),
                help="Выберите используемую формулу определения коэффициента Шези.",
                key=f"{key_prefix}SHEZI_TYPE",
            )
            overflow_value = st.checkbox(
                "Перелив через бровку",
                value=config.OVERFLOW,
                help="Расчёт с переливом через бровку или с заполнением всех участков одновременно.",
                key=f"{key_prefix}OVERFLOW",
            )
            depth_value = st.checkbox(
                "Использовать среднюю глубину вместо гидравлического радиуса",
                value=config.USE_H_INSTEAD_R,
                help="Меняет параметр глубины, используемый в расчёте скорости.",
                key=f"{key_prefix}USE_H_INSTEAD_R",
            )
            after_max_q = st.number_input(
                "Расчёт после максимального расхода, %",
                min_value=0,
                max_value=100,
                value=int(config.PRC_CALCS_AFTER_MAX_Q),
                help="Насколько продолжать расчёт после достижения максимального расхода.",
                key=f"{key_prefix}PRC_CALCS_AFTER_MAX_Q",
            )
            st.subheader("Сглаживание расчётных кривых")
            smooth = st.checkbox(
                "Сглаживать расчётные кривые",
                value=config.HYDRAULIC_CURVE_SMOOTHED,
                help="Сглаживает локальные скачки кривых и сохраняет расчётные точки на графике.",
                key=f"{key_prefix}HYDRAULIC_CURVE_SMOOTHED",
            )
            with st.expander("Параметры сглаживания"):
                tolerance = st.slider(
                    "Порог обнаружения скачка",
                    min_value=0.00,
                    max_value=0.08,
                    step=0.001,
                    format="%0.3f",
                    value=float(config.HYDRAULIC_CURVE_SMOOTHING_TOLERANCE),
                    help="Минимальное отклонение от локального тренда как доля диапазона кривой.",
                    key=f"{key_prefix}HYDRAULIC_CURVE_SMOOTHING_TOLERANCE",
                )
                points_per_interval = st.number_input(
                    "Шаг детализации сглаженной линии",
                    min_value=1,
                    max_value=20,
                    value=int(config.HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL),
                    help="Количество отрезков отрисовки между соседними расчётными узлами.",
                    key=f"{key_prefix}HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL",
                )
                preserve_initial = st.number_input(
                    "Закрепить начальные точки",
                    min_value=0,
                    max_value=100,
                    value=int(config.HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS),
                    help="Число начальных расчётных точек, которые сглаживание не изменяет.",
                    key=f"{key_prefix}HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS",
                )
                smoothing_window = st.number_input(
                    "Соседние точки для плавного перехода",
                    min_value=0,
                    max_value=50,
                    value=int(config.HYDRAULIC_CURVE_SMOOTHING_WINDOW),
                    help="Сколько точек с каждой стороны локального скачка вовлекается в сглаживание.",
                    key=f"{key_prefix}HYDRAULIC_CURVE_SMOOTHING_WINDOW",
                )
                smoothing_strength = st.slider(
                    "Сила сглаживания соседних точек",
                    min_value=0.0,
                    max_value=1.0,
                    value=float(config.HYDRAULIC_CURVE_SMOOTHING_STRENGTH),
                    step=0.05,
                    help="Доля сглаживания соседних точек: 0 — без дополнительного сглаживания, 1 — максимально.",
                    key=f"{key_prefix}HYDRAULIC_CURVE_SMOOTHING_STRENGTH",
                )

        with profile_tab:
            profile_flags = {
                "PROFILE_LEVELS_TABLE": (
                    "Показывать таблицу уровней",
                    "Таблица расчётных уровней по обеспеченности на графике профиля.",
                ),
                "PROFILE_LEVELS_TABLE_LINES": (
                    "Показывать линии-сноски к таблице уровней",
                    "Связывают положение уреза воды с соответствующей строкой таблицы.",
                ),
                "PROFILE_WATER_LEVEL_NOTE": (
                    "Показывать примечание об урезе воды",
                    "Добавляет поясняющую подпись уровня воды на профиле.",
                ),
                "PROFILE_LEVELS_TITLE": (
                    "Подписывать уровни на профиле",
                    "Показывает значения уровней непосредственно на графике.",
                ),
                "PROFILE_SECTOR_LABEL": (
                    "Подписывать расчётные участки",
                    "Показывает название и ширину каждого участка.",
                ),
                "SITUATION_COLORS": (
                    "Заливать цветом подложку ситуации",
                    "Использует цветную заливку ситуационной подложки в нижней части профиля.",
                ),
                "PROFILE_SECTOR_FILL": ("Заливать участки профиля цветом", "Раскрашивает участки поперечного сечения."),
                "PROFILE_SECTOR_BOTTOM_LINE": (
                    "Разделять цвет линии дна по участкам",
                    "Использует отдельный цвет для дна каждого расчётного участка.",
                ),
                "PROFILE_WATER_FILL": ("Заливать область воды", "Показывает заполненную водой часть профиля."),
                "PROFILE_WET_PERIMETER": (
                    "Показывать смоченный периметр",
                    "Режим отладки: наносит множество периметров выше урезов воды.",
                ),
                "PROFILE_EROSION_LIMIT": (
                    "Показывать отметку предельного размыва",
                    "Наносит расчётную границу возможного размыва.",
                ),
                "PROFILE_EROSION_LIMIT_FULL": (
                    "Продлевать линию размыва по всему профилю",
                    "Если выключено, линия ограничивается участками русла и протоки.",
                ),
                "PROFILE_SIMPLIFY_POINTS": (
                    "Убирать наложение точек профиля",
                    "Сокращает количество перекрывающихся точек на графике.",
                ),
                "PROFILE_TOP_LIMIT": (
                    "Показывать нижнюю отметку сооружения",
                    "Отображает ограничение по верхнему сооружению.",
                ),
            }
            _render_flag_groups((
                ("Урез воды и расчётные уровни", (
                    "PROFILE_LEVELS_TITLE", "PROFILE_WATER_LEVEL_NOTE", "PROFILE_LEVELS_TABLE",
                    "PROFILE_LEVELS_TABLE_LINES", "PROFILE_WATER_FILL",
                )),
                ("Расчётные участки и ситуация", (
                    "PROFILE_SECTOR_LABEL", "PROFILE_SECTOR_FILL", "PROFILE_SECTOR_BOTTOM_LINE",
                    "SITUATION_COLORS",
                )),
                ("Границы на профиле", ("PROFILE_EROSION_LIMIT", "PROFILE_EROSION_LIMIT_FULL", "PROFILE_TOP_LIMIT")),
                ("Построение профиля", ("PROFILE_SIMPLIFY_POINTS", "PROFILE_WET_PERIMETER")),
            ), profile_flags, key_prefix)
            st.number_input(
                "Количество линий смоченного периметра",
                min_value=1,
                max_value=200,
                value=int(config.PROFILE_WET_PERIMETER_NUM),
                help="Число периметров выше урезов воды в режиме отладки.",
                key=f"{key_prefix}PROFILE_WET_PERIMETER_NUM",
            )

        with longitudinal_tab:
            longitudinal_flags = {
                "LONGITUDINAL_WATER_FILL": (
                    "Заливать воду на продольном профиле",
                    "Заливка между выбранными линиями дна и уровней воды.",
                ),
                "LONGITUDINAL_SHOW_SHEET_NUMBER": (
                    "Показывать номер листа",
                    "Добавляет подпись с номером листа на многостраничном чертеже.",
                ),
                "LONGITUDINAL_SPLIT_SHEETS": (
                    "Разбивать продольный профиль на листы",
                    "Если выключено, все створы и выбранные отметки помещаются на один чертёж.",
                ),
            }
            _render_flag_groups((
                ("Отображение профиля", ("LONGITUDINAL_WATER_FILL",)),
                ("Листы чертежа", ("LONGITUDINAL_SPLIT_SHEETS", "LONGITUDINAL_SHOW_SHEET_NUMBER")),
            ), longitudinal_flags, key_prefix)

            st.subheader("Цвета линий профиля")
            profile_lines = ["Низшее дно", "Урез воды", "РУВВ", "Предельный размыв", "Верхняя граница сооружения"]
            profile_lines.extend(dict.fromkeys(
                label for profile in st.session_state["project_profiles"].values()
                for label, _ in profile_line_levels(profile)
            ))
            line_colors = config.LONGITUDINAL_LINE_COLORS.copy()
            current_colors = longitudinal_level_colors(profile_lines)
            for start in range(0, len(profile_lines), 5):
                columns = st.columns(5, gap="small")
                for col, label, current in zip(columns, profile_lines[start:start + 5], current_colors[start:start + 5]):
                    picked = col.color_picker(label, current, key=f"{key_prefix}profile_line_color_{label}")
                    if picked != current:
                        line_colors[label] = picked

            st.markdown("**Цвета стандартных обеспеченностей**")
            standard = DEFAULT_SETTINGS["LONGITUDINAL_PROBABILITY_COLORS"]
            colors = config.LONGITUDINAL_PROBABILITY_COLORS
            standard_colors = {
                probability: column.color_picker(
                    f"{probability}%", to_hex(colors[probability]), key=f"{key_prefix}prob_color_{probability}",
                )
                for probability, column in zip(standard, st.columns(len(standard), gap="small"))
            }
            st.markdown("**Цвета других обеспеченностей**")
            existing_colors = [(float(p), to_hex(color)) for p, color in colors.items() if p not in standard]
            count_key = f"{key_prefix}custom_probability_count"
            revision_key = f"{key_prefix}custom_probability_revision"
            count = st.session_state.setdefault(count_key, len(existing_colors))
            revision = st.session_state.get(revision_key, 0)
            custom_colors = []
            for index in range(count):
                probability, color = existing_colors[index] if index < len(existing_colors) else (None, "#007e69")
                row_key = f"{key_prefix}custom_probability_{revision}_{index}"
                value_col, color_col, remove_col = st.columns([2, 1, 2], vertical_alignment="bottom")
                probability = value_col.number_input(
                    "Обеспеченность, %", min_value=0.0, max_value=100.0,
                    value=probability, format="%g", key=f"{row_key}_value",
                )
                color = color_col.color_picker("Цвет", value=color, key=f"{row_key}_color")
                if not remove_col.checkbox("Удалить", key=f"{row_key}_remove"):
                    custom_colors.append((probability, color))
            add_color_slot = st.empty()

        with graphs_tab:
            graph_flags = {
                "HYDRAULIC_CURVE": ("Гидравлическая кривая Q(H)", "Показывать график расхода воды от уровня."),
                "HYDRAULIC_CURVE_LEVELS": (
                    "Расчётные уровни на Q(H)",
                    "Наносить расчётные уровни на гидравлическую кривую.",
                ),
                "HYDRAULIC_AND_SPEED_CURVE": (
                    "Совмещённый график расхода и скорости",
                    "Показывать расход и скорость на одном графике.",
                ),
                "SPEED_CURVE": ("График расхода и скорости Q(V)", "Показывать зависимость расхода и скорости."),
                "SPEED_CURVE_LEVELS": ("Расчётные скорости на графике Q(V)", "Отмечать расчётные значения скорости."),
                "SPEED_VH_CURVE": ("График скорости от уровня V(H)", "Показывать зависимость скорости от уровня воды."),
                "AREA_CURVE": (
                    "График расхода и площади Q(F)",
                    "Показывать площадь живого сечения в зависимости от расхода.",
                ),
                "AREA_FH_CURVE": (
                    "График площади от уровня F(H)",
                    "Показывать зависимость площади живого сечения от уровня.",
                ),
                "QWVH_CURVE": (
                    "Общий график Q, F и V от уровня",
                    "Показывать расход, площадь и скорость на общей композиции графиков.",
                ),
                "CURVE_HIDE_GRID": ("Скрыть сетку на графиках", "Отключает основную и вспомогательную сетку кривых."),
                "GRAPHICS_TITLES": ("Показывать заголовки графиков", "Управляет заголовками над изображениями."),
            }
            _render_flag_groups((
                ("Расход и скорость", (
                    "HYDRAULIC_CURVE", "HYDRAULIC_CURVE_LEVELS", "SPEED_CURVE", "SPEED_CURVE_LEVELS",
                    "SPEED_VH_CURVE", "HYDRAULIC_AND_SPEED_CURVE",
                )),
                ("Площадь сечения и сводные графики", ("AREA_CURVE", "AREA_FH_CURVE", "QWVH_CURVE")),
                ("Подписи, сетка и расчётные точки", ("GRAPHICS_TITLES", "CURVE_HIDE_GRID")),
            ), graph_flags, key_prefix)
            st.slider(
                "Непрозрачность расчётных точек",
                min_value=0.0,
                max_value=1.0,
                value=float(config.HYDRAULIC_CURVE_RAW_POINTS_ALPHA),
                step=0.05,
                help="0 — точки невидимы, 1 — полностью непрозрачны.",
                key=f"{key_prefix}HYDRAULIC_CURVE_RAW_POINTS_ALPHA",
            )

        with report_tab:
            st.subheader("Состав Word-отчёта")
            st.caption("Профиль и выбранные графики включаются в Word-отчёт автоматически.")
            st.checkbox(
                "Использовать короткую таблицу гидравлической кривой",
                value=config.DOC_TABLE_SHORT,
                help="Формирует сокращённый вариант таблицы параметров кривой расхода.",
                key=f"{key_prefix}DOC_TABLE_SHORT",
            )
            st.checkbox(
                "Добавлять заголовки рисунков в отчёт",
                value=config.GRAPHICS_TITLES_TEXT,
                help="Включает подписи графиков в текстовой части отчёта.",
                key=f"{key_prefix}GRAPHICS_TITLES_TEXT",
            )
            st.subheader("Файл отчёта")
            st.checkbox(
                "Перезаписывать существующий файл отчёта",
                value=config.REWRITE_DOC_FILE,
                help="Разрешает заменять ранее созданный файл с тем же именем.",
                key=f"{key_prefix}REWRITE_DOC_FILE",
            )
            st.subheader("Подписи таблиц и рисунков")
            table_prefix = st.text_input(
                "Начало подписи таблицы",
                value=config.STRING["table"],
                help="Текст перед номером каждой таблицы в отчёте.",
                key=f"{key_prefix}STRING_table",
            )
            figure_prefix = st.text_input(
                "Начало подписи рисунка",
                value=config.STRING["figure"],
                help="Текст перед номером каждого рисунка в отчёте.",
                key=f"{key_prefix}STRING_figure",
            )

        with style_tab:
            st.subheader("Основная надпись ГОСТ для PDF и DXF")
            first, following = st.columns(2)
            forms = [3, 5, 6]
            first_form = first.selectbox(
                "Первый лист", forms, index=forms.index(config.EXPORT_FIRST_FORM),
                format_func=lambda value: f"Форма {value}", key=f"{key_prefix}EXPORT_FIRST_FORM",
            )
            next_form = following.selectbox(
                "Последующие листы", forms, index=forms.index(config.EXPORT_NEXT_FORM),
                format_func=lambda value: f"Форма {value}", key=f"{key_prefix}EXPORT_NEXT_FORM",
            )
            st.subheader("Обозначения отметок")
            altitude_system = st.text_input(
                "Обозначение системы высот",
                value=config.ALTITUDE_SYSTEM,
                help="Текст рядом с отметками высот, например «БС» или «БС77».",
                key=f"{key_prefix}ALTITUDE_SYSTEM",
            )
            st.subheader("Цвета графиков")
            st.caption("Цвета задаются в формате HEX; рядом указано, какой элемент они оформляют.")
            color_columns = st.columns(2)
            color_values = {}
            for index, (name, value) in enumerate(config.COLOR.items()):
                label = color_labels.get(name, name.replace("_", " ").capitalize())
                color_values[name] = color_columns[index % 2].color_picker(
                    label,
                    value=to_hex(value),
                    help=f"Настраивает цвет: {label.lower()}.",
                    key=f"{key_prefix}COLOR_{name}",
                )
            st.subheader("Размеры шрифтов")
            font_columns = st.columns(2)
            font_values = {}
            for index, (name, value) in enumerate(config.FONT_SIZE.items()):
                label = font_labels.get(name, name.replace("_", " ").capitalize())
                font_values[name] = font_columns[index % 2].number_input(
                    label,
                    min_value=5,
                    max_value=48,
                    value=int(value),
                    help=f"Размер шрифта для элемента «{label.lower()}», в пунктах.",
                    key=f"{key_prefix}FONT_SIZE_{name}",
                )
            st.subheader("Толщина линий")
            line_values = {}
            line_columns = st.columns(2)
            for index, (name, value) in enumerate(config.LINE_WIDTH.items()):
                label = line_labels.get(name, name.replace("_", " ").capitalize())
                line_values[name] = line_columns[index % 2].number_input(
                    label,
                    min_value=0.1,
                    max_value=10.0,
                    value=float(value),
                    step=0.1,
                    help="Толщина соответствующей линии в пунктах.",
                    key=f"{key_prefix}LINE_WIDTH_{name}",
                )
            st.subheader("Непрозрачность разделителей")
            transparency_values = {}
            for name, value in config.TRANSPARENCY.items():
                transparency_values[name] = st.slider(
                    {
                        "profile_footer_divider": "Разделитель подвала профиля",
                        "profile_footer_divider_situation": "Разделитель подложки ситуации",
                    }.get(name, name.replace("_", " ").capitalize()),
                    min_value=0.0,
                    max_value=1.0,
                    value=float(value),
                    step=0.05,
                    help="0 — полностью прозрачно, 1 — полностью непрозрачно.",
                    key=f"{key_prefix}TRANSPARENCY_{name}",
                )
            st.subheader("Отступы подписей осей")
            padding_values = {}
            for name, value in config.PADDING.items():
                padding_values[name] = st.number_input(
                    padding_labels.get(name, name.replace("_", " ").capitalize()),
                    min_value=0,
                    max_value=40,
                    value=int(value),
                    help="Расстояние между подписью деления оси и графиком, в пунктах.",
                    key=f"{key_prefix}PADDING_{name}",
                )

        if not standalone:
            apply = st.form_submit_button("Сохранить настройки", type="primary", width="stretch")
        with add_color_slot.container():
            add_color = (
                st.button("Добавить цвет")
                if standalone else st.form_submit_button("Добавить цвет")
            )

    if add_color:
        st.session_state[count_key] = count + 1
        st.rerun()

    if not standalone and not apply:
        return False

    error = None
    probability_colors = standard_colors.copy()
    try:
        for probability, color in custom_colors:
            key = probability_color_key(probability)
            if key in probability_colors:
                raise ValueError(f"Цвет для обеспеченности {key}% уже указан.")
            probability_colors[key] = to_hex(color)
    except ValueError as exc:
        error = str(exc)

    values = {
        "DECIMALS": decimals,
        "EXPORT_FIRST_FORM": first_form,
        "EXPORT_NEXT_FORM": next_form,
        "LONGITUDINAL_LINE_COLORS": line_colors,
        "LONGITUDINAL_PROBABILITY_COLORS": probability_colors,
        "CALC_TYPE": CALC_LABELS.index(chosen_calc) + 1,
        "SHEZI_TYPE": chosen_shezi,
        "OVERFLOW": overflow_value,
        "USE_H_INSTEAD_R": depth_value,
        "PRC_CALCS_AFTER_MAX_Q": int(after_max_q),
        "HYDRAULIC_CURVE_SMOOTHED": smooth,
        "HYDRAULIC_CURVE_SMOOTHING_TOLERANCE": tolerance,
        "HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL": int(points_per_interval),
        "HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS": int(preserve_initial),
        "HYDRAULIC_CURVE_SMOOTHING_WINDOW": int(smoothing_window),
        "HYDRAULIC_CURVE_SMOOTHING_STRENGTH": smoothing_strength,
        "ALTITUDE_SYSTEM": altitude_system,
        "STRING": {**config.STRING, "table": table_prefix, "figure": figure_prefix},
        "COLOR": {
            name: config.COLOR[name] if to_hex(config.COLOR[name]) == value else value
            for name, value in color_values.items()
        },
        "FONT_SIZE": {**config.FONT_SIZE, **font_values},
        "LINE_WIDTH": {**config.LINE_WIDTH, **line_values},
        "TRANSPARENCY": {**config.TRANSPARENCY, **transparency_values},
        "PADDING": {**config.PADDING, **padding_values},
    }
    for name in (
        *profile_flags, *longitudinal_flags, *graph_flags, "PROFILE_WET_PERIMETER_NUM",
        "HYDRAULIC_CURVE_RAW_POINTS_ALPHA", "DOC_TABLE_SHORT", "GRAPHICS_TITLES_TEXT", "REWRITE_DOC_FILE",
    ):
        values[name] = st.session_state[f"{key_prefix}{name}"]

    if standalone:
        changed = error is not None or any(saved_settings[name] != value for name, value in values.items())
        notify.save_status(changed, target=actions)
        apply = actions.button(
            "Сохранить настройки", icon=":material/save:", type="primary", disabled=not changed,
        )
    if error is not None:
        notify.error(error)
        return False
    if not apply:
        return False

    st.session_state[count_key] = len(probability_colors) - len(standard)
    st.session_state[revision_key] = revision + 1
    for name, value in values.items():
        setattr(config, name, value)
    save_applied_settings()
    st.session_state["settings_parameters_changed"] = True
    return True
