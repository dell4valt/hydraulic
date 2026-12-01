"""Редактируемые параметры гидравлического приложения."""

import streamlit as st
from matplotlib.colors import to_hex

import hydraulic.config as config


def render_settings_page() -> None:
    """Показывает редактируемые поля параметров расчёта и оформления из config.py."""
    st.markdown("### Настройки расчёта и оформления")
    st.caption("Изменения сохраняются для текущего запуска приложения и применяются к следующему расчёту.")
    calc_labels = ["Вода", "Водокаменный селевой поток", "Грязекаменный селевой поток"]
    calc_type_to_label = {1: calc_labels[0], 2: calc_labels[1], 3: calc_labels[2]}
    calc_label_to_type = {label: number for number, label in calc_type_to_label.items()}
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

    with st.form("config_settings_form"):
        calculation_tab, profile_tab, graphs_tab, report_tab, style_tab = st.tabs(
            ["Расчёты", "Профиль", "Графики", "Отчёт", "Стили"]
        )
        with calculation_tab:
            st.subheader("Параметры гидравлического расчёта")
            chosen_calc = st.selectbox(
                "Тип расчёта",
                calc_labels,
                index=calc_labels.index(calc_type_to_label.get(config.CALC_TYPE, calc_labels[0])),
                help="Определяет формулу расчёта скорости потока для воды или селевого потока.",
            )
            chosen_shezi = st.selectbox(
                "Формула коэффициента Шези",
                config.SHEZI_TYPE_DEFAULTS,
                index=config.SHEZI_TYPE_DEFAULTS.index(config.SHEZI_TYPE),
                help="Выберите используемую формулу определения коэффициента Шези.",
            )
            overflow_value = st.checkbox(
                "Перелив через бровку",
                value=config.OVERFLOW,
                help="Расчёт с переливом через бровку или с заполнением всех участков одновременно.",
            )
            depth_value = st.checkbox(
                "Использовать среднюю глубину вместо гидравлического радиуса",
                value=config.USE_H_INSTEAD_R,
                help="Меняет параметр глубины, используемый в расчёте скорости.",
            )
            after_max_q = st.number_input(
                "Расчёт после максимального расхода, %",
                min_value=0,
                max_value=100,
                value=int(config.PRC_CALCS_AFTER_MAX_Q),
                help="Насколько продолжать расчёт после достижения максимального расхода.",
            )
            smooth = st.checkbox(
                "Сглаживать расчётные кривые",
                value=config.HYDRAULIC_CURVE_SMOOTHED,
                help="Сглаживает локальные скачки кривых и сохраняет расчётные точки на графике.",
            )
            tolerance = st.slider(
                "Порог обнаружения скачка",
                min_value=0.00,
                max_value=0.08,
                step=0.001,
                format="%0.3f",
                value=float(config.HYDRAULIC_CURVE_SMOOTHING_TOLERANCE),
                help="Минимальное отклонение от локального тренда как доля диапазона кривой.",
            )
            points_per_interval = st.number_input(
                "Шаг детализации сглаженной линии",
                min_value=1,
                max_value=20,
                value=int(config.HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL),
                help="Количество отрезков отрисовки между соседними расчётными узлами.",
            )
            preserve_initial = st.number_input(
                "Закрепить начальные точки",
                min_value=0,
                max_value=100,
                value=int(config.HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS),
                help="Число начальных расчётных точек, которые сглаживание не изменяет.",
            )
            smoothing_window = st.number_input(
                "Соседние точки для плавного перехода",
                min_value=0,
                max_value=50,
                value=int(config.HYDRAULIC_CURVE_SMOOTHING_WINDOW),
                help="Сколько точек с каждой стороны локального скачка вовлекается в сглаживание.",
            )
            smoothing_strength = st.slider(
                "Сила сглаживания соседних точек",
                min_value=0.0,
                max_value=1.0,
                value=float(config.HYDRAULIC_CURVE_SMOOTHING_STRENGTH),
                step=0.05,
                help="Доля сглаживания соседних точек: 0 — без дополнительного сглаживания, 1 — максимально.",
            )

        with profile_tab:
            st.subheader("Элементы поперечного профиля")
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
            for name, (label, help_text) in profile_flags.items():
                st.checkbox(label, value=getattr(config, name), help=help_text, key=f"cfg_{name}")
            st.number_input(
                "Количество линий смоченного периметра",
                min_value=1,
                max_value=200,
                value=int(config.PROFILE_WET_PERIMETER_NUM),
                help="Число периметров выше урезов воды в режиме отладки.",
                key="cfg_PROFILE_WET_PERIMETER_NUM",
            )

        with graphs_tab:
            st.subheader("Графики и их элементы")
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
                "GRAPHICS_TITLES_TEXT": (
                    "Добавлять заголовки рисунков в отчёт",
                    "Включает подписи графиков в текстовой части отчёта.",
                ),
            }
            for name, (label, help_text) in graph_flags.items():
                st.checkbox(label, value=getattr(config, name), help=help_text, key=f"cfg_{name}")
            st.slider(
                "Прозрачность расчётных точек",
                min_value=0.0,
                max_value=1.0,
                value=float(config.HYDRAULIC_CURVE_RAW_POINTS_ALPHA),
                step=0.05,
                help="0 — точки невидимы, 1 — полностью непрозрачны.",
                key="cfg_HYDRAULIC_CURVE_RAW_POINTS_ALPHA",
            )

        with report_tab:
            st.subheader("Оформление и сохранение отчёта")
            st.caption("Профиль и выбранные графики включаются в Word-отчёт автоматически.")
            st.checkbox(
                "Использовать короткую таблицу гидравлической кривой",
                value=config.DOC_TABLE_SHORT,
                help="Формирует сокращённый вариант таблицы параметров кривой расхода.",
                key="cfg_DOC_TABLE_SHORT",
            )
            st.checkbox(
                "Заливать цветом подложку ситуации",
                value=config.SITUATION_COLORS,
                help="Использует цветную заливку ситуационной подложки в нижней части профиля.",
                key="cfg_SITUATION_COLORS",
            )
            st.checkbox(
                "Перезаписывать существующий файл отчёта",
                value=config.REWRITE_DOC_FILE,
                help="Разрешает заменять ранее созданный файл с тем же именем.",
                key="cfg_REWRITE_DOC_FILE",
            )
            altitude_system = st.text_input(
                "Обозначение системы высот",
                value=config.ALTITUDE_SYSTEM,
                help="Текст рядом с отметками высот, например «БС» или «БС77».",
                key="cfg_ALTITUDE_SYSTEM",
            )
            table_prefix = st.text_input(
                "Начало подписи таблицы",
                value=config.STRING["table"],
                help="Текст перед номером каждой таблицы в отчёте.",
                key="cfg_STRING_table",
            )
            figure_prefix = st.text_input(
                "Начало подписи рисунка",
                value=config.STRING["figure"],
                help="Текст перед номером каждого рисунка в отчёте.",
                key="cfg_STRING_figure",
            )

        with style_tab:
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
                    key=f"cfg_COLOR_{name}",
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
                    key=f"cfg_FONT_SIZE_{name}",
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
                    key=f"cfg_LINE_WIDTH_{name}",
                )
            st.subheader("Прозрачность и отступы")
            transparency_values = {}
            for name, value in config.TRANSPARENCY.items():
                transparency_values[name] = st.slider(
                    name.replace("_", " ").capitalize(),
                    min_value=0.0,
                    max_value=1.0,
                    value=float(value),
                    step=0.05,
                    help="0 — полностью прозрачно, 1 — полностью непрозрачно.",
                    key=f"cfg_TRANSPARENCY_{name}",
                )
            padding_values = {}
            for name, value in config.PADDING.items():
                padding_values[name] = st.number_input(
                    padding_labels.get(name, name.replace("_", " ").capitalize()),
                    min_value=0,
                    max_value=40,
                    value=int(value),
                    help="Расстояние между подписью деления оси и графиком, в пунктах.",
                    key=f"cfg_PADDING_{name}",
                )

        apply = st.form_submit_button("Сохранить настройки", type="primary", use_container_width=True)

    if apply:
        config.CALC_TYPE = calc_label_to_type[chosen_calc]
        config.SHEZI_TYPE = chosen_shezi
        config.OVERFLOW = overflow_value
        config.USE_H_INSTEAD_R = depth_value
        config.PRC_CALCS_AFTER_MAX_Q = int(after_max_q)
        config.HYDRAULIC_CURVE_SMOOTHED = smooth
        config.HYDRAULIC_CURVE_SMOOTHING_TOLERANCE = tolerance
        config.HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL = int(points_per_interval)
        config.HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS = int(preserve_initial)
        config.HYDRAULIC_CURVE_SMOOTHING_WINDOW = int(smoothing_window)
        config.HYDRAULIC_CURVE_SMOOTHING_STRENGTH = smoothing_strength
        for tab_options in (profile_flags, graph_flags):
            for name in tab_options:
                setattr(config, name, st.session_state[f"cfg_{name}"])
        config.PROFILE_WET_PERIMETER_NUM = st.session_state["cfg_PROFILE_WET_PERIMETER_NUM"]
        config.HYDRAULIC_CURVE_RAW_POINTS_ALPHA = st.session_state["cfg_HYDRAULIC_CURVE_RAW_POINTS_ALPHA"]
        config.DOC_TABLE_SHORT = st.session_state["cfg_DOC_TABLE_SHORT"]
        config.SITUATION_COLORS = st.session_state["cfg_SITUATION_COLORS"]
        config.REWRITE_DOC_FILE = st.session_state["cfg_REWRITE_DOC_FILE"]
        config.ALTITUDE_SYSTEM = altitude_system
        config.STRING["table"] = table_prefix
        config.STRING["figure"] = figure_prefix
        for name, value in color_values.items():
            config.COLOR[name] = value
        for name, value in font_values.items():
            config.FONT_SIZE[name] = value
        for name, value in line_values.items():
            config.LINE_WIDTH[name] = value
        for name, value in transparency_values.items():
            config.TRANSPARENCY[name] = value
        for name, value in padding_values.items():
            config.PADDING[name] = value

        # Синхронизируем настройки, доступные также в боковой панели.
        st.session_state["sidebar_calc_type"] = chosen_calc
        st.session_state["sidebar_shezi_type"] = chosen_shezi
        st.session_state["sidebar_overflow"] = overflow_value
        st.session_state["sidebar_use_depth"] = depth_value
        st.session_state["sidebar_smooth_curve"] = smooth
        st.session_state["sidebar_smoothing_tolerance"] = tolerance
        st.session_state["sidebar_smoothing_points"] = int(points_per_interval)
        st.session_state["sidebar_smoothing_preserve"] = int(preserve_initial)
        st.session_state["sidebar_smoothing_window"] = int(smoothing_window)
        st.session_state["sidebar_smoothing_strength"] = smoothing_strength
        st.session_state["settings_parameters_changed"] = True
        st.toast("Настройки сохранены. Расчёт обновится при возврате на страницу расчёта.", icon="✅")
        st.rerun()


render_settings_page()
