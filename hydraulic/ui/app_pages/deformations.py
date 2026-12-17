"""Прогнозируемый профиль размыва и дополнительная донная деформация по ВСН 163-83."""

from math import isfinite

import pandas as pd
import streamlit as st

from hydraulic.precision import display, fmt, spec
from hydraulic.deformation_profile import (
    CREST_FIELDS,
    armor_diameter,
    automatic_alignment_axis,
    bank_crests,
    bank_slope,
    calculate_five_percent_elevation,
    effective_reach_parameters,
    dune_deformation,
    five_percent_elevation,
    mountain_forecast,
    mountain_profile_slope,
    mountain_scenarios,
    reach_minimum_line,
    reach_minimum_ppr,
    reach_survey_parameters,
    saved_point,
)
from hydraulic.profile_data import make_morfostvor
from hydraulic.profile_alignment import lower_envelope
from hydraulic.profile_validation import is_number
from hydraulic.ui import notifications as notify
from hydraulic.ui.crest_control import render_crest_control
from hydraulic.scour import (
    CHANNEL_PROCESSES,
    REDUCED_SURVEY_PROCESSES,
    VERTICAL_PROCESSES,
    build_scour_line,
    horizontal_scour_line,
    join_scour_line_to_bed,
    parse_scour_profile,
    retreat_from_widths,
)
from hydraulic.ui.profile_preview import render_profile_preview
from hydraulic.ui.page_layout import page_heading
from hydraulic.ui.alignment_drag import enable_alignment_drag
from hydraulic.ui.profile_situation import situation_layers
from hydraulic.ui.project_ui import profile_calculation_signature


state = st.session_state
profile_id = state["active_profile_id"]
if profile_id is None:
    page_heading("Деформации")
    notify.info("Создайте створ или импортируйте исходные данные на странице «Створ».")
    st.stop()

source = state["project_profiles"][profile_id]
actions = page_heading("Деформации", source["title"])
key = f"deformations_{profile_id}"
parameters = state.setdefault("project_deformations", {}).setdefault(profile_id, {})

points = [{"x": x, "y": y} for x, y in source["points"]]
valid_indices = [
    index for index, (x, y) in enumerate(source["points"])
    if x is not None and y is not None and isfinite(x) and isfinite(y)
]
if not valid_indices:
    notify.info("Укажите пикетаж и отметку точки поперечного профиля.")
    st.stop()
notify.status("Расчёт обновляется автоматически", target=actions)
lowest_bed = min(points[i]["y"] for i in valid_indices)
lowest_indices = [i for i in valid_indices if points[i]["y"] == lowest_bed]
crest_fields = CREST_FIELDS
crest_mode_key = f"{key}_crest_mode"


def save_parameter(field: str, widget_key: str, scale: float = 1) -> None:
    value = state[widget_key]
    if value is None:
        parameters.pop(field, None)
    elif scale != 1 and is_number(value):
        parameters[field] = value / scale
    elif isinstance(value, (bool, list, str)) or is_number(value):
        parameters[field] = value



def reset_crest(bank: str) -> None:
    parameters.pop(crest_fields[bank], None)
    if state.get(crest_mode_key) == bank:
        state.pop(crest_mode_key)


def change_crest_action(bank: str, action: str) -> None:
    if action == "reset" and crest_fields.get(bank) in parameters:
        reset_crest(bank)
    elif action == "pick":
        toggle_profile_point_mode(bank)


def toggle_profile_point_mode(mode: str) -> None:
    if state.get(crest_mode_key) == mode:
        state.pop(crest_mode_key)
    else:
        state[crest_mode_key] = mode


def save_profile_point(index: int) -> None:
    mode = state.pop(crest_mode_key, None)
    field = "vertical" if mode == "vertical" else crest_fields.get(mode)
    if field is not None:
        parameters[field] = list(source["points"][index])


def number_parameter(field: str, label: str, *, scale: float = 1, **kwargs):
    widget_key = f"{key}_{field}"
    if widget_key not in state:
        saved = parameters.get(field)
        state[widget_key] = saved * scale if saved is not None else None
    value = st.number_input(
        label, value=None, key=widget_key, on_change=save_parameter, args=(field, widget_key, scale), **kwargs,
    )
    return value / scale if value is not None else None


crests = bank_crests(source["points"], source["situation_borders"], parameters)
profile = make_morfostvor(source)
profile_water_level = profile.longitudinal_water_elevation


result = state.get("calculation_results_by_source", {}).get(profile_id, {})
calculated = result.get("calculated")
calculated_level = None
levels = None
calculation_key = profile_calculation_signature(source, state["project_settings"])
if calculated is not None and result.get("calculation_key") == calculation_key:
    levels = calculated.levels_result
    calculated_level = five_percent_elevation(levels)


def render_mountain_references() -> None:
    st.caption(
        "Методические указания по расчёту устойчивых аллювиальных русел горных рек "
        "при проектировании гидротехнических сооружений. М., «Колос», 1972."
    )
    st.subheader("Исходные данные расчёта глубин")
    st.markdown(
        "Для каждой обеспеченности программа берёт расход и соответствующую отметку воды "
        "из гидравлического расчёта створа. Уклон свободной поверхности берётся с продольного профиля: "
        "для внутреннего створа — между предыдущим и следующим, для крайнего — по ближайшей паре. "
        "Ручной уклон продольного профиля заменяет автоматический. Поле уклона в разделе «Деформации» "
        "позволяет задать значение именно для этого расчёта. Уклон вводится в м/м, например 0,002."
    )
    st.markdown(
        "[Формула (5), с. 12](#mountain-formula-5) · "
        "[Формула (28), с. 24](#mountain-formula-28) · "
        "[Таблица 11, с. 24](#mountain-table-11) · "
        "[Максимальная глубина, с. 24](#mountain-max-depth)"
    )

    st.subheader("Формула (5) · Диаметр зёрен отмостки", anchor="mountain-formula-5")
    st.latex(r"d_{\mathrm{отм}} = K_2\,d_{\mathrm{отл}}")
    st.markdown(
        "**K₂ = 1,8** при мутности **0,5–10 г/л** (500–10 000 г/м³). "
        "Он переводит средневзвешенный диаметр русловых отложений "
        "в оценку диаметра крупных зёрен, образующих поверхностный слой дна. "
        "Если диаметр отмостки измерен, программа берёт измеренное значение."
    )

    st.subheader("Формула (28) · Средняя глубина", anchor="mountain-formula-28")
    st.latex(r"H=\frac{K}{i^{0{,}03}}\left(\frac{Q}{\sqrt{g}}\right)^{0{,}4}")
    st.markdown(
        "**K** учитывает влияние расхода и неоднородности влекомых наносов. "
        "Чем больше K, тем больше расчётная глубина при тех же расходе и уклоне. "
        "Ручной K применяется ко всем расходам створа. Пустое поле включает подбор по таблице 11.\n\n"
        "**Q** — расчётный русловой расход, м³/с. **i** — уклон свободной поверхности, м/м. "
        "**g** — ускорение свободного падения, 9,81 м/с². Показатели **0,4** и **0,03** заданы формулой."
    )

    st.subheader("Таблица 11 · Подбор K", anchor="mountain-table-11")
    st.markdown(
        "Столбец выбирается по мутности **μ** в г/л. Программа проверяет, "
        "согласуется ли рассчитанная средняя глубина **H** с условием строки **H/dотм**. "
        "Если подходящей строки нет, можно указать K вручную."
    )
    st.markdown(
        "| H/dотм | 0–0,5 | 0,5–10 | 10–100 | 100–500 | 500–1000 | >1000 |\n"
        "| --- | ---: | ---: | ---: | ---: | ---: | ---: |\n"
        "| > 3 | 0,35 | 0,33 | 0,35 | 0,37 | 0,40 | 0,45 |\n"
        "| < 3 | 0,43 | 0,40 | 0,43 | 0,45 | 0,48 | 0,55 |"
    )

    st.subheader("Пункт 2.8 · Максимальная глубина", anchor="mountain-max-depth")
    st.latex(r"H_{\max}=1{,}6H")
    st.markdown(
        "**1,6** — множитель для приближённой оценки максимальной глубины, "
        "приведённый сразу после формулы (30). Программа вычитает эту глубину из отметки воды "
        "для того же расхода и получает прогнозную отметку дна."
    )

    st.subheader("Отметка дна и величина размыва")
    st.latex(r"Z_{\mathrm{пр}} = Z_{\mathrm{воды}}-H_{\max},\qquad "
             r"\Delta=\max(0,\ Z_{\mathrm{низш.\ дна}}-Z_{\mathrm{пр}})")
    st.markdown(
        "Программа сравнивает прогнозную отметку со снятой наинизшей точкой дна. "
        "Нулевой размыв означает, что прогнозная отметка не ниже существующего дна. "
        "По умолчанию выбран расход, дающий самую низкую прогнозную отметку. "
        "При построении линии размыва программа берёт меньшую из прогнозной и существующей отметок дна."
    )


def render_vsn_references() -> None:
    st.subheader("Вертикальные деформации по ВСН 163-83")
    st.markdown(
        "На расчётной вертикали программа определяет две глубины: на дату съёмки и при уровне воды "
        "5%-ной обеспеченности. Каждая глубина равна разности между отметкой воды и отметкой дна."
    )
    st.latex(r"\Delta_{\mathrm{г}}=0{,}1\,k_{\mathrm{г}}(H_{5\%}-H),"
             r"\quad k_{\mathrm{г}}=1{,}3")
    st.markdown(
        "Коэффициент 1,3 учитывает возможное отклонение фактической высоты гряд от расчётной. "
        "Когда включён учёт гряд, программа вычитает эту дополнительную деформацию "
        "из заданной наинизшей отметки глубинного размыва. "
        "[ВСН 163-83, п. 9.13, формула (27)](https://www.docload.ru/Basesdoc/2/2867/index.htm)"
    )


def render_scour_line_references(use_scheme: bool, width_retreat: bool) -> None:
    st.subheader("Построение линии возможного размыва")
    if not use_scheme:
        st.markdown("Края введённой линии доводятся до пересечений с существующим профилем в пределах съёмки.")
        st.markdown(
            "Для выбранного руслового процесса программа строит на графике линию по введённым парам "
            "пикетажа и отметки. Координаты получают по прогнозу, подготовленному для этого типа руслового процесса. "
            "[ВСН 163-83, пп. 9.2–9.12](https://www.docload.ru/Basesdoc/2/2867/index.htm)"
        )
        return

    st.markdown(
        "На графике выбирают левую и правую бровки. Склоны определяются по первым нисходящим отрезкам "
        "в сторону русла и смещаются наружу на расчётное отступление берегов. "
        "При нулевом отступлении линия начинается или заканчивается на бровке, "
        "а при положительном — на пересечении с существующим профилем в пределах съёмки. "
        "Программа сопрягает склоны с горизонталью на принятой отметке размыва. "
        "В схеме 9а склоны продолжаются до горизонтали или до их взаимного пересечения. "
        "В схеме 9б сопряжение проходит через точки на отметке существующего дна. "
        "[ВСН 163-83, пп. 9.8–9.9, рис. 9](https://www.docload.ru/Basesdoc/2/2867/index.htm)"
    )
    if width_retreat:
        st.latex(r"L_{\mathrm{б}}=\max\left(20,\frac{B_{\max}-B_{\mathrm{ств}}}{2}\right)")
        st.markdown(
            "При сокращённом объёме изысканий для выбранного типа процесса отступление каждой бровки "
            "считается по максимальной ширине на участке совмещения и ширине между выбранными бровками в створе. "
            "[ВСН 163-83, п. 9.10, формула (26)](https://www.docload.ru/Basesdoc/2/2867/index.htm)"
        )
    else:
        st.markdown("Расчётное отступление левого и правого берегов задаётся отдельно.")


def render_mountain_method(results, scour_case) -> float | None:
    st.caption("Упрощённая зависимость для прямолинейного устойчивого аллювиального участка русла.")
    profile_slope = mountain_profile_slope(
        profile_id, profile_water_level, state["project_profiles"], state.get("longitudinal_state", {}),
    )
    manual_slope = number_parameter(
        "mountain_slope", "Уклон свободной поверхности, м/м", min_value=0.0, step=0.001, format=fmt('gradient'),
        placeholder=f"{profile_slope:{spec('gradient')}} с продольного профиля" if profile_slope is not None and profile_slope > 0 else "Введите уклон",
        help="Ручное значение заменяет уклон с продольного профиля. Очистите поле, чтобы вернуть автоподстановку.",
    )
    slope = manual_slope
    if slope is None:
        if profile_slope is not None and profile_slope > 0:
            slope = profile_slope
        elif profile_slope is not None:
            notify.warning("Уклон свободной поверхности неположительный. Проверьте направление пикетажа и отметки или введите уклон вручную.")
    with st.container(border=True, key="mountain_coefficient_inputs"):
        st.markdown("**Определение коэффициента K**")
        automatic, separator, manual = st.columns([1.5, 0.3, 1], gap="medium")
        with automatic:
            st.markdown("**Подбор по таблице 11**")
            turbidity = number_parameter("mountain_turbidity", "Мутность, г/м³", min_value=0.0)
            armor = number_parameter(
                "mountain_armor", "Измеренный диаметр зёрен отмостки, мм", min_value=0.0,
                help="Если диаметр отмостки известен по измерениям, он применяется при подборе K.",
            )
            deposits = number_parameter(
                "mountain_deposits", "Средневзвешенный диаметр русловых отложений, мм", min_value=0.0,
                help="Заполните, если диаметр отмостки не измерен. Программа оценит его по формуле (5) "
                "при мутности 500–10 000 г/м³.",
            )
        with separator:
            st.markdown("**или**")
        with manual:
            st.markdown("**Ручной ввод**")
            manual_coefficient = number_parameter(
                "mountain_coefficient", "Коэффициент K", min_value=0.0, step=0.01, format=fmt('coefficient'),
                placeholder="Например, 0,38",
                help="Применяется ко всем расчётным расходам створа.",
            )
            st.caption("Пустое поле включает подбор по таблице 11.")

    if levels is None:
        notify.info("Выполните гидравлический расчёт створа на странице «Расчёт».")
        return None
    if slope is None:
        return None
    if manual_coefficient is None and turbidity is None:
        automatic.caption("Для подбора K укажите мутность.")
        return None
    armor = armor_diameter(armor, deposits, turbidity)
    if manual_coefficient is None and armor is None:
        automatic.caption("Укажите измеренный диаметр отмостки или исходные данные для формулы (5).")
        return None
    turbidity_g_per_l = turbidity / 1000 if turbidity is not None else None
    armor_m = armor / 1000 if armor is not None else None

    scenarios = list(mountain_scenarios(levels))
    if not scenarios:
        notify.info("В суммарной кривой нет расчётных случаев с положительным расходом и определённой отметкой воды.")
        return None

    if manual_coefficient is None:
        st.caption(f"Диаметр отмостки {armor:.3f} мм · мутность для таблицы 11 {turbidity_g_per_l:g} г/л")
    rows = {}
    for label, display_label, discharge, elevation in scenarios:
        try:
            coefficient, depth, maximum_depth, forecast = mountain_forecast(
                discharge, elevation, slope, turbidity_g_per_l, armor_m, manual_coefficient,
            )
        except ValueError as exc:
            notify.warning(f"{display_label}. {exc}")
            continue
        rows[label] = {
            "Расчётный случай": display_label,
            "Расход, м³/с": discharge,
            "Уровень, м": elevation,
            "K": coefficient,
            "H/d отм": depth / armor_m if armor_m is not None and armor_m > 0 else None,
            "Средняя глубина, м": depth,
            "Максимальная глубина, м": maximum_depth,
            "Прогнозная отметка дна, м": forecast,
            "Вертикальный размыв, м": max(0, lowest_bed - forecast),
        }
    if not rows:
        return None
    results.caption("Расходы и отметки воды взяты из суммарной кривой Q(H) створа.")
    table = pd.DataFrame(rows.values())
    elevation_columns = {"Уровень, м", "Прогнозная отметка дна, м"}
    column_kinds = dict.fromkeys(elevation_columns, "elevation")
    column_kinds.update({"Расход, м³/с": "flow", "K": "coefficient", "H/d отм": "coefficient"})
    results.dataframe(
        table,
        hide_index=True,
        column_config={
            column: st.column_config.NumberColumn(format=fmt(column_kinds.get(column, "depth")))
            for column in table.select_dtypes(include="number").columns
        },
    )
    labels = sorted(rows, key=lambda label: rows[label]["Прогнозная отметка дна, м"])
    scenario_key = f"{key}_mountain_scenario"
    saved = parameters.get("mountain_scenario")
    selected = scour_case.selectbox(
        "Расчётный случай для линии размыва", labels,
        index=labels.index(saved) if saved in rows else 0,
        format_func=lambda label: rows[label]["Расчётный случай"],
        key=scenario_key, on_change=save_parameter, args=("mountain_scenario", scenario_key),
    )
    results.metric("Размыв относительно наинизшей отметки дна", f"{rows[selected]['Вертикальный размыв, м']:{spec('depth')}} м")
    return min(lowest_bed, rows[selected]["Прогнозная отметка дна, м"])


def render_profile_alignment(process) -> list:
    """Возвращает огибающую с заданной сезонной поправкой для расчёта размыва."""
    profiles = state["project_profiles"]
    keys = [item for item in profiles if item != profile_id]
    with st.expander("Совмещение поперечных профилей"):
        st.markdown("[ВСН 163-83, пп. 9.3–9.7 и рис. 8](https://www.docload.ru/Basesdoc/2/2867/index.htm)")
        st.markdown(
            "1. Выберите промерные поперечники участка выше створа перехода. "
            "Для развитых излучин состав поперечников определяют по условиям участка. "
            "Приведите отметки к единой системе высот и проверьте направление пикетажа.\n"
            "2. Укажите пикетаж соответствующей оси на каждом поперечнике. "
            "На графике эти точки совпадут на отметке **0 м по горизонтали**.\n"
            "3. Для ручной корректировки перетащите круглый маркер или измените пикетаж оси в поле. "
            "Меньший пикетаж сдвигает профиль вправо, больший — влево. "
            "Очистка поля возвращает привязку по бровкам, если она доступна, или **0 м**."
        )
        if process in VERTICAL_PROCESSES:
            st.caption("При ленточногрядовом и побочневом типах совмещайте поперечники по осевой линии русла. При наличии обеих бровок подставляется их середина.")
        elif process == "limited_meandering":
            st.caption("При ограниченном меандрировании поперечники с руслом и поймой совмещайте по средней линии пояса меандрирования.")
        if not keys:
            notify.info("Добавьте промерные поперечники в проект как отдельные створы.")
            return []
        selection_key = f"{key}_alignment_profiles"

        def profile_label(item):
            data = profiles[item]
            name = data["title"]
            return f"{name} · {data['date']}" if data.get("date") else name

        selected = st.multiselect(
            "Промерные поперечники", keys,
            placeholder="Выберите поперечники",
            default=[item for item in parameters.get("alignment_profiles", []) if item in keys],
            format_func=profile_label, key=selection_key,
            on_change=save_parameter, args=("alignment_profiles", selection_key),
        )
        if not selected:
            return []
        if process in VERTICAL_PROCESSES or process == "mid_channel_bar":
            st.markdown("**Длина участка совмещения по формуле (25)**")
            speed_column, years_column, reserve_column = st.columns(3)
            with speed_column:
                speed = number_parameter("alignment_speed", "Скорость смещения мезоформ, м/год", min_value=0.0)
            with years_column:
                years = number_parameter("alignment_years", "Срок прогноза, лет", min_value=0.0)
            reserve_key = f"{key}_alignment_reserve"
            reserve = reserve_column.selectbox(
                "Коэффициент запаса", [1.2, 2.0],
                index=int(parameters.get("alignment_reserve", 2) == 2),
                key=reserve_key, on_change=save_parameter, args=("alignment_reserve", reserve_key),
                help="1,2 — по совмещённым съёмкам с интервалом более 10 лет. 2 — при интервале менее 10 лет, при расчёте или по аналогу.",
            )
            if speed is not None and years is not None:
                st.metric("Длина участка для подбора поперечников", f"{reserve * speed * years:{spec('station')}} м")

        axes = parameters.get("alignment_axes", {})

        def save_axis(item, widget_key):
            value = state[widget_key]
            if value is None:
                parameters.get("alignment_axes", {}).pop(item, None)
            elif is_number(value):
                parameters.setdefault("alignment_axes", {})[item] = value

        aligned = []
        names = []
        aligned_crests = []
        aligned_waterlines = []
        drag_profiles = []
        for item in [profile_id, *selected]:
            data = profiles[item]
            section = data["points"]
            axis = None
            if process in VERTICAL_PROCESSES:
                banks = crests if item == profile_id else bank_crests(section, data["situation_borders"], {})
                axis = automatic_alignment_axis(process, section, banks)
            axis_key = f"{key}_alignment_axis_{item}"
            if axis_key not in state:
                state[axis_key] = axes.get(item)
            label = profile_label(item)
            override = st.number_input(
                f"Пикетаж оси, м · {label}", value=None, format=fmt('station'),
                placeholder=f"{axis:{spec('station')}} по бровкам" if axis is not None else f"{display(0, 'station')} по умолчанию",
                key=axis_key, on_change=save_axis, args=(item, axis_key),
            )
            default_axis = axis if axis is not None else 0.0
            position = default_axis if override is None else override
            aligned.append([(x - position, y) for x, y in section])
            names.append(f"{len(names) + 1}. {label}")
            drag_profiles.append({"id": item, "axis": position})
            name = names[-1]
            marked_crests = {
                (bank, border["point"]) for border in data["situation_borders"] for bank in CREST_FIELDS
                if border["type"].strip().casefold() == f"бровка {bank.lower()}"
            }
            if item == profile_id:
                marked_crests.update((bank, index) for bank, index in crests.items() if index is not None)
            for bank, index in sorted(marked_crests, key=lambda mark: mark[1]):
                x, y = aligned[-1][index]
                aligned_crests.append({"x": x, "y": y, "profile": name, "label": f"{bank} бровка"})

            model = profile if item == profile_id else make_morfostvor(data)
            survey = parameters.get("survey") if item == profile_id else None
            situation, _, _ = situation_layers(
                {index: {"x": x, "y": y} for index, (x, y) in enumerate(aligned[-1])},
                data["situation"], [],
                manual_water_elevation=model.legacy_water_elevation if survey is None else survey,
                manual_waterline=model.manual_waterline if survey is None else True,
            )
            aligned_waterlines.extend(
                {**line, "profile": name, "label": "Урез воды"}
                for line in situation.get("situation_waterlines", [])
            )
        try:
            envelope = lower_envelope(aligned)
        except ValueError as exc:
            notify.warning(str(exc))
            envelope = []
        seasonal = number_parameter(
            "alignment_seasonal", "Сезонное понижение дна, м", min_value=0.0, format=fmt('depth'),
            help="Введите сезонное понижение по материалам изысканий или расчёта. Поправка равномерно применяется к огибающей. Укажите 0, если понижение отсутствует.",
        )
        forecast = [(x, y - seasonal) for x, y in envelope] if seasonal is not None else []
        series = list(zip(names, aligned)) + [("Нижняя огибающая", envelope)]
        if seasonal:
            series.append(("Огибающая с сезонной поправкой", forecast))
        overlays = []
        tooltip = [
            {"field": "profile", "type": "nominal", "title": "Поперечник"},
            {"field": "label", "type": "nominal", "title": "Обозначение"},
            {"field": "y", "type": "quantitative", "title": "Отметка, м", "format": spec('elevation')},
        ]
        line_encoding = {"order": {"field": "order", "type": "quantitative"}}
        profile_layers = []
        handles = []
        for index, (name, section) in enumerate(zip(names, aligned)):
            profile_filter = [{"filter": {"field": "profile", "equal": name}}]
            profile_layers.append({
                "name": f"alignment_profile_{index}", "transform": profile_filter,
                "mark": {"type": "line"}, "encoding": line_encoding,
            })
            if any(line["profile"] == name for line in aligned_waterlines):
                overlays.append({
                    "name": f"alignment_water_{index}", "data": {"name": "aligned_waterlines"},
                    "transform": profile_filter,
                    "mark": {"type": "rule", "strokeDash": [6, 4], "strokeWidth": 2},
                    "encoding": {"x2": {"field": "x2"}, "y2": {"field": "y2"}, "tooltip": tooltip},
                })
            if any(crest["profile"] == name for crest in aligned_crests):
                overlays.append({
                    "name": f"alignment_crest_{index}", "data": {"name": "aligned_crests"},
                    "transform": profile_filter,
                    "mark": {"type": "point", "shape": "diamond", "filled": True, "size": 115, "stroke": "white", "strokeWidth": 1.5},
                    "encoding": {"tooltip": tooltip},
                })
            handle_x = section[0][0] + (section[-1][0] - section[0][0]) * (index + 1) / (len(aligned) + 1)
            (left_x, left_y), (right_x, right_y) = next(
                (left, right) for left, right in zip(section, section[1:]) if left[0] <= handle_x < right[0]
            )
            handle_y = left_y + (right_y - left_y) * (handle_x - left_x) / (right_x - left_x)
            handles.append({
                "name": f"alignment_handle_{index}",
                "data": {"values": [{"x": handle_x, "y": handle_y, "profile": name, "label": "Перетащите поперечник по горизонтали"}]},
                "mark": {"type": "point", "filled": True, "size": 165, "opacity": 1, "stroke": "white", "strokeWidth": 2, "cursor": "ew-resize"},
                "encoding": {"tooltip": tooltip},
            })
        envelope_layer = {
            "transform": [{"filter": {"field": "profile", "oneOf": [label for label, _ in series[len(names):]]}}],
            "mark": {"type": "line", "strokeWidth": 3},
            "encoding": line_encoding,
        }
        anchor_left = min(section[0][0] for section in aligned)
        anchor_right = max(section[-1][0] for section in aligned)
        anchors = {
            "name": "alignment_drag_anchors",
            "data": {"values": [{"x": anchor_left}, {"x": anchor_right}]},
            "mark": {"type": "point", "opacity": 0, "aria": False},
            "encoding": {"x": {"field": "x", "type": "quantitative"}, "y": {"value": 0}, "color": {"value": "transparent"}},
        }
        surface_key = f"{key}_alignment_chart"
        surface = st.container(key=surface_key)
        surface.vega_lite_chart(
            pd.DataFrame([
                {"x": x, "y": y, "profile": label, "order": index}
                for label, section in series for index, (x, y) in enumerate(section)
            ]),
            {
                "datasets": {"aligned_waterlines": aligned_waterlines, "aligned_crests": aligned_crests},
                "encoding": {
                    "x": {"field": "x", "type": "quantitative", "title": "Расстояние от оси, м", "axis": {"format": spec("station")}, "scale": {"zero": False}},
                    "y": {"field": "y", "type": "quantitative", "title": "Отметка, м", "axis": {"format": spec("elevation")}, "scale": {"zero": False}},
                    "color": {"field": "profile", "type": "nominal", "title": "Поперечники"},
                },
                "layer": [*profile_layers, envelope_layer, *overlays, *handles, anchors],
                "usermeta": {"embedOptions": {"renderer": "svg"}},
                "height": 320,
            },
            width="stretch",
        )

        def save_drag_shift(shift):
            if not isinstance(shift, dict):
                return
            selected_profile = next((item for item in drag_profiles if item["id"] == shift.get("id")), None)
            axis = shift.get("axis")
            if selected_profile and is_number(axis):
                parameters.setdefault("alignment_axes", {})[selected_profile["id"]] = axis
                state[f"{key}_alignment_axis_{selected_profile['id']}"] = axis

        with surface:
            enable_alignment_drag(f"{surface_key}_drag", surface_key, drag_profiles, anchor_right - anchor_left, save_drag_shift)
        st.caption("Перетащите круглый маркер нужного поперечника влево или вправо.")
        if aligned_crests or aligned_waterlines:
            symbols = []
            if aligned_crests:
                symbols.append("ромбы — бровки")
            if aligned_waterlines:
                symbols.append("пунктир — урез воды")
            st.caption(" · ".join(symbols).capitalize())
        st.caption("Огибающая рассчитана только на участке, покрытом всеми совмещёнными поперечниками.")
        project_axis = profiles[profile_id]["points"][0][0] - aligned[0][0][0]
        return [(x + project_axis, y) for x, y in forecast]


def render_reach_minimum(results, surveyed_level, water_level):
    profiles = state["project_profiles"]
    options = [item for item in profiles if item != profile_id]
    selection_key = f"{key}_reach_profiles"
    st.multiselect(
        "Створы для подбора параметров участка", options,
        placeholder="Выберите створы",
        default=[item for item in parameters.get("reach_profiles", options) if item in options],
        format_func=lambda item: " · ".join(filter(None, (profiles[item]["title"], profiles[item].get("date")))),
        key=selection_key, on_change=save_parameter, args=("reach_profiles", selection_key),
        help="Выберите только промерные створы рассматриваемого участка. Текущий проектный створ в подбор не входит.",
    )
    automatic = reach_survey_parameters(profile_id, parameters, profiles)
    for field, label, help_text in (
        ("reach_bottom", "Наинизшая отметка дна на участке, м", "Минимум по выбранным створам."),
        ("reach_water", "Урез на участке у наинизшей точки дна, м", "Урез в точке найденного минимума. При отсутствии максимальной глубины может использоваться для оценки глубины у минимума."),
        ("reach_depth", "Максимальная глубина на участке, м", "Максимум глубин по выбранным створам с известным урезом."),
    ):
        suggestion = automatic.get(field)
        kind = "depth" if field == "reach_depth" else "elevation"
        placeholder = (
            f"{suggestion[0]:{spec(kind)}} · {profiles[suggestion[1]]['title']}" if suggestion is not None else "Введите значение"
        )
        number_parameter(field, label, format=fmt(kind), placeholder=placeholder, help=help_text + " Очистите ручное значение для автоподстановки.",
                         **({"min_value": 0.0} if field == "reach_depth" else {}))
    number_parameter(
        "reach_dune_coefficient", "Коэффициент высоты гряд", min_value=0.0, format=fmt('coefficient'),
        placeholder="0.130 по умолчанию", help="Задайте коэффициент по принятому обоснованию расчёта. Значение по умолчанию можно заменить.",
    )
    number_parameter(
        "reach_survey_error", "Погрешность русловых промеров, м", min_value=0.0, format=fmt('depth'),
        placeholder="0.020 по умолчанию", help="Уточните погрешность по материалам русловой съёмки.",
    )
    try:
        forecast = reach_minimum_ppr(effective_reach_parameters(parameters, automatic), surveyed_level, water_level)
    except ValueError as exc:
        notify.warning(str(exc))
        return None
    if forecast is None:
        st.caption("Укажите минимум дна, глубину участка или урез у минимума, а также оба уровня воды в створе.")
        return None
    elevation, height, deformation, error = forecast
    results.dataframe(pd.DataFrame({
        "Показатель": ["Высота гряд", "Дополнительная деформация от гряд", "Погрешность промеров", "Отметка ППР"],
        "Значение, м": [display(v, "depth") for v in (height, deformation, error)] + [display(elevation, "elevation")],
    }), hide_index=True)
    results.metric("Отметка ППР", f"{elevation:{spec('elevation')}} м")
    return elevation


def render_reach_line(elevation, results):
    st.caption("Задайте пикетаж границ горизонтали или рассчитайте их по отступлению от бровок. При пустых полях горизонталь проходит по всей ширине съёмки.")
    left, right = st.columns(2)
    for column, field, side in ((left, "left", "Левая"), (right, "right", "Правая")):
        with column:
            number_parameter(f"reach_{field}_limit", f"{side} граница горизонтали, м", format=fmt('station'))
    with st.expander("Отступление берегов и откосы"):
        number_parameter("reach_years", "Срок прогноза, лет", min_value=0.0)
        left, right = st.columns(2)
        for column, field, side in ((left, "left", "левого"), (right, "right", "правого")):
            with column:
                number_parameter(f"reach_{field}_rate", f"Скорость отступления {side} берега, м/год", min_value=0.0)
                number_parameter(f"reach_{field}_angle", f"Угол {side} откоса к горизонту, °", min_value=0.01, max_value=90.0)
    if elevation is None:
        return []
    try:
        forecast = reach_minimum_line(source, parameters, elevation)
    except ValueError as exc:
        notify.warning(str(exc))
        return []
    if forecast.retreats is not None:
        left_retreat, right_retreat = forecast.retreats
        results.caption(f"Отступление берегов: левый {left_retreat:{spec('width')}} м, правый {right_retreat:{spec('width')}} м.")
    return forecast.line


with st.sidebar:
    st.divider()
    st.markdown("**Параметры расчёта**")
    methods = {
        "vsn": "ВСН 163-83", "mountain_1972": "Устойчивые аллювиальные русла горных рек, 1972",
        "reach_minimum": "По минимуму дна на участке",
    }
    method_key = f"{key}_vertical_method"
    vertical_method = st.selectbox(
        "Методика расчёта вертикальных деформаций", list(methods),
        index=list(methods).index(parameters.get("vertical_method", "vsn")),
        format_func=methods.__getitem__, key=method_key,
        on_change=save_parameter, args=("vertical_method", method_key),
    )
    mountain_method = vertical_method == "mountain_1972"
    reach_method = vertical_method == "reach_minimum"
    process_key = f"{key}_channel_process"
    processes = [None, *CHANNEL_PROCESSES]
    process = st.selectbox(
        "Тип руслового процесса", processes, index=processes.index(parameters.get("channel_process")),
        format_func=lambda value: CHANNEL_PROCESSES.get(value, "Не указан"),
        key=process_key, on_change=save_parameter, args=("channel_process", process_key),
    )
    reduced_survey = False
    if process in REDUCED_SURVEY_PROCESSES and not reach_method:
        reduced_key = f"{key}_reduced_survey"
        reduced_survey = st.checkbox(
            "Сокращённый объём изысканий", value=parameters.get("reduced_survey", False),
            key=reduced_key, on_change=save_parameter, args=("reduced_survey", reduced_key),
            help="Включите, если изыскания выполнены в сокращённом объёме. Линия размыва строится по п. 9.9 ВСН 163-83 по схеме рис. 9. Для ленточногрядового и побочневого типов отступление бровок рассчитывается по формуле (26).",
        )

chart = st.container()
aligned_forecast = render_profile_alignment(process) if vertical_method == "vsn" else []
aligned_minimum = min((y for _, y in aligned_forecast), default=None)
if aligned_minimum is not None and aligned_minimum > lowest_bed:
    aligned_minimum = None
inputs_column, scour_column = st.columns(2, gap="medium")
scour_inputs = scour_column.container(key="deformation_line_inputs")
scour_inputs.subheader("Линия возможного размыва")
scour_parameters = scour_inputs.container()
scour_case = scour_inputs.container()
results = st.container(key="deformation_results")
results.subheader("Результаты расчёта")
survey_override = None
vertical_anchor = None
water_level = None
with inputs_column.container(key="deformation_inputs"):
    st.subheader("Исходные данные")
    use_scheme = not reach_method and (process in (None, "free_meandering") or reduced_survey)
    width_retreat = reduced_survey and process in VERTICAL_PROCESSES
    active_mode = state.get(crest_mode_key)
    if (active_mode == "vertical" and vertical_method != "vsn") or (active_mode in crest_fields and not (use_scheme or reach_method)):
        state.pop(crest_mode_key, None)
    if mountain_method:
        base = render_mountain_method(results, scour_case)
        adjusted = None
    else:
        vertical = saved_point(source["points"], parameters.get("vertical"))
        index = lowest_indices[0] if vertical is None else vertical
        x, bed = source["points"][index]
        survey_override = number_parameter(
            "survey",
            "Отметка уреза воды на дату съёмки, м",
            placeholder=f"{profile_water_level:{spec('elevation')}} из створа" if profile_water_level is not None else "Введите отметку",
            format=fmt('elevation'),
            help="Введите другую отметку для текущего расчёта. Очистите поле, чтобы снова использовать отметку из створа.",
        )
        surveyed_level = survey_override if survey_override is not None else profile_water_level
        vertical_anchor = {"x": x, "y": bed} if not reach_method else None
        st.markdown(
            "Дополнительная деформация дна от переформирования гряд · "
            "[ВСН 163-83, п. 9.13, формула (27)](https://www.docload.ru/Basesdoc/2/2867/index.htm)"
        )
        auto_level_error = None
        if calculated_level is None and parameters.get("five_percent") is None:
            cached = state.get(f"{key}_auto_five_percent")
            if cached is None or cached[0] != calculation_key:
                try:
                    elevation = calculate_five_percent_elevation(source)
                except Exception as exc:
                    cached = (calculation_key, None, notify.reason(exc))
                else:
                    cached = (calculation_key, elevation, None)
                state[f"{key}_auto_five_percent"] = cached
            _, calculated_level, auto_level_error = cached
        manual_level = number_parameter(
            "five_percent",
            "Отметка воды 5%-ной обеспеченности, м",
            placeholder=f"{calculated_level:{spec('elevation')}} из расчёта" if calculated_level is not None else "Введите отметку",
            format=fmt('elevation'),
        )
        if manual_level is None and auto_level_error:
            notify.info(f"Автоматическая отметка 5% недоступна. {auto_level_error}")
        water_level = manual_level if manual_level is not None else calculated_level
        base = render_reach_minimum(results, surveyed_level, water_level) if reach_method else number_parameter(
            "base",
            "Наинизшая отметка глубинного размыва до учёта гряд, м",
            format=fmt('elevation'),
            placeholder=f"{aligned_minimum:{spec('elevation')}} из совмещения" if aligned_minimum is not None else "Введите отметку",
            help="Ручная отметка заменяет минимум огибающей с сезонной поправкой.",
        )
        if use_scheme and base is None:
            base = aligned_minimum
        adjusted = None
        if not reach_method and surveyed_level is not None and water_level is not None:
            if not all(isfinite(level) for level in (surveyed_level, water_level)):
                notify.error("Введите конечные значения отметок воды.")
            elif not bed <= surveyed_level <= water_level:
                notify.error("На расчётной вертикали отметка дна должна быть не выше уровня съёмки, а уровень съёмки — не выше уровня 5%-ной обеспеченности.")
            else:
                results.latex(r"\Delta_{\mathrm{г}} = 0{,}1 \cdot 1{,}3 \cdot (H_{5\%} - H)")
                results.caption(f"Глубина при съёмке {surveyed_level - bed:{spec('depth')}} м · при уровне 5% {water_level - bed:{spec('depth')}} м")
                deformation = dune_deformation(bed, surveyed_level, water_level)
                results.metric("Дополнительная деформация дна", f"{deformation:{spec('depth')}} м")
                if base is not None and isfinite(base) and base <= lowest_bed:
                    adjusted = base - deformation
                    results.metric("Наинизшая отметка размыва с учётом гряд", f"{adjusted:{spec('elevation')}} м")

with scour_parameters:
    scour_line = []
    bed_profile = [tuple(source["points"][index]) for index in valid_indices]
    if reach_method:
        scour_line = render_reach_line(base, results)
    elif not use_scheme:
        if process in VERTICAL_PROCESSES:
            st.caption("Учитываются высотные деформации дна. Можно использовать совмещённые поперечники или вставить координаты готового профиля.")
            reference = "пп. 9.2–9.7 и рис. 8"
        elif process in {"channel_braiding", "floodplain_braiding", "mountain_floodplain_braiding"}:
            st.caption("По п. 9.12 при устойчивых островах прогноз составляют отдельно для каждого рукава. Вставьте итоговую линию для выбранного рукава с учётом донных и береговых деформаций.")
            reference = "п. 9.12"
        else:
            st.caption("Учитываются донные и береговые деформации. Вставьте итоговую линию, рассчитанную с учётом выбранного типа руслового процесса.")
            reference = "пп. 9.2–9.7"
            if process == "limited_meandering":
                reference += ", 9.11"
        st.markdown(f"[ВСН 163-83, {reference}](https://www.docload.ru/Basesdoc/2/2867/index.htm)")
        profile_key = f"{key}_scour_profile_{process}"
        saved_profiles = parameters.get("scour_profile", {})

        def save_scour_profile() -> None:
            if text := state[profile_key].strip():
                parameters.setdefault("scour_profile", {})[process] = text
            else:
                saved_profiles.pop(process, None)
                if not saved_profiles:
                    parameters.pop("scour_profile", None)

        profile_text = st.text_area(
            "Координаты прогнозируемой линии",
            value=saved_profiles.get(process, ""),
            placeholder="Пикетаж и отметка, по одной паре на строку",
            key=profile_key, on_change=save_scour_profile,
        )
        if profile_text.strip():
            try:
                scour_line = join_scour_line_to_bed(parse_scour_profile(profile_text), bed_profile)
            except ValueError as exc:
                notify.warning(str(exc))
        elif process in VERTICAL_PROCESSES and aligned_forecast:
            scour_line = aligned_forecast
            st.caption("Показана нижняя огибающая с сезонным понижением в пределах общей части съёмок.")
        else:
            scour_line = horizontal_scour_line(bed_profile, base)
    else:
        if reduced_survey:
            st.caption("При сокращённом объёме изысканий построение выполняется по п. 9.9 аналогично п. 9.8.")
        st.markdown("[ВСН 163-83, п. 9.8 и рис. 9](https://www.docload.ru/Basesdoc/2/2867/index.htm)")
        scheme_key = f"{key}_scheme"
        elastic_bend = st.radio(
            "Схема трассировки",
            [False, True],
            index=int(parameters.get("elastic_bend", True)),
            format_func=lambda elastic: "9б · Естественный упругий изгиб" if elastic else "9а · Искусственное гнутьё",
            horizontal=True,
            key=scheme_key, on_change=save_parameter, args=("elastic_bend", scheme_key),
        )
        retreats = []
        if not width_retreat:
            left_bank, right_bank = st.columns(2, gap="small")
            for column, side, field in (
                (left_bank, "левого", "left_retreat"), (right_bank, "правого", "right_retreat"),
            ):
                with column:
                    retreats.append(number_parameter(
                        field, f"Расчётное отступление {side} берега, м", min_value=0.0, step=0.1, format=fmt("width"),
                        help="Введите 0, если отступление этого берега отсутствует.",
                    ))
        if width_retreat:
            maximum_width = number_parameter(
                "maximum_width", "Максимальная ширина между бровками на участке совмещения, м",
                min_value=0.001, step=1.0, format=fmt('width'),
            )
            retreats = [None, None]
            if all(crest is not None for crest in crests.values()):
                section_width = points[crests["Правая"]]["x"] - points[crests["Левая"]]["x"]
                st.caption(f"Ширина между бровками в створе: {section_width:{spec('width')}} м")
                if maximum_width is not None:
                    try:
                        retreat = retreat_from_widths(maximum_width, section_width)
                    except ValueError as exc:
                        notify.warning(str(exc))
                    else:
                        retreats = [retreat, retreat]
                        results.metric("Отступление каждой бровки по формуле (26)", f"{retreat:{spec('width')}} м")
        include_dunes = False
        if not mountain_method:
            dunes_key = f"{key}_include_dunes"
            include_dunes = st.checkbox(
                "Учитывать деформацию от гряд", value=parameters.get("include_dunes", True), key=dunes_key,
                on_change=save_parameter, args=("include_dunes", dunes_key),
            )
        if base is not None and (not isfinite(base) or base > lowest_bed):
            notify.error("Отметка глубинного размыва должна быть конечной и не выше наинизшей отметки существующего дна.")
        elif base is None or any(value is None for value in (*crests.values(), *retreats)):
            scour_line = horizontal_scour_line(bed_profile, adjusted if include_dunes else base)
            depth_instruction = "Рассчитайте отметку размыва" if mountain_method else "Укажите отметку глубинного размыва"
            bank_instruction = (
                "укажите обе бровки и максимальную ширину участка" if width_retreat
                else "укажите обе бровки и расчётное отступление каждого берега"
            )
            st.caption(f"{depth_instruction}, {bank_instruction}.")
        elif include_dunes and adjusted is None:
            notify.info("Укажите уровни воды для расчёта деформации от гряд или отключите её учёт в линии размыва.")
        else:
            try:
                left = bank_slope(source["points"], crests["Левая"], 1)
                right = bank_slope(source["points"], crests["Правая"], -1)
                scour_line = build_scour_line(
                    left, right, *retreats, lowest_bed, adjusted if include_dunes else base,
                    elastic_bend=elastic_bend, bed_profile=bed_profile,
                )
            except ValueError as exc:
                notify.warning(str(exc))

with chart:
    st.subheader("Поперечный профиль")
    has_survey_override = survey_override is not None and isfinite(survey_override)
    point_mode = state.get(crest_mode_key)
    if use_scheme or not mountain_method:
        with st.container(horizontal=True, gap="medium"):
            for bank, side in (("Левая", "левой"), ("Правая", "правой")) if use_scheme or reach_method else ():
                field = crest_fields[bank]
                render_crest_control(
                    key=f"{key}_{field}_actions", label=f"Выбрать точку {side} бровки",
                    reset_label=f"Сбросить ручной выбор {side} бровки",
                    active=point_mode == bank, can_reset=field in parameters,
                    on_change=change_crest_action, args=(bank,),
                )
            if vertical_method == "vsn":
                render_crest_control(
                    key=f"{key}_vertical_pick", label="Выбрать расчётную вертикаль",
                    active=point_mode == "vertical", on_change=change_crest_action, args=("vertical",),
                    edit_icon=True,
                )
        captions = []
        if vertical_method == "vsn":
            captions.append(f"Расчётная вертикаль — точка {index + 1}, пикетаж {x:{spec('station')}} м, отметка дна {bed:{spec('elevation')}} м")
        for bank, crest in crests.items() if use_scheme or reach_method else ():
            if crest is not None:
                origin = "выбрана вручную" if saved_point(source["points"], parameters.get(crest_fields[bank])) is not None else "из створа"
                captions.append(f"{bank} бровка — точка {crest + 1}, пикетаж {points[crest]['x']:{spec('station')}} м ({origin})")
        if captions:
            st.caption(" · ".join(captions))
        if point_mode == "vertical":
            st.caption("Щёлкните точку расчётной вертикали на профиле.")
        elif point_mode:
            st.caption(f"Щёлкните точку на профиле. Выбор: {point_mode.lower()} бровка.")
    render_profile_preview(
        points, source["sectors"], source["situation"], source["situation_borders"],
        key=f"{key}_chart", view_key=key,
        top_limit_anchor={"x": points[lowest_indices[0]]["x"], "y": base} if mountain_method and base is not None else None,
        calculation_vertical=vertical_anchor,
        design_water_level=water_level if water_level is not None and isfinite(water_level) else None,
        manual_water_elevation=survey_override if has_survey_override else profile.legacy_water_elevation,
        manual_waterline=True if has_survey_override else profile.manual_waterline,
        scour_line=scour_line,
        bank_crests=crests,
        targets=valid_indices if point_mode else (),
        on_point_select=save_profile_point,
    )
if scour_line:
    with st.expander("Профиль возможного размыва"):
        st.dataframe(
            pd.DataFrame(scour_line, columns=["Пикетаж, м", "Отметка, м"]),
            hide_index=True,
            column_config={
                "Пикетаж, м": st.column_config.NumberColumn(format=fmt('station')),
                "Отметка, м": st.column_config.NumberColumn(format=fmt('elevation')),
            },
        )


with st.expander("Методика расчёта"):
    if reach_method:
        st.latex(r"Z_{\min,\mathrm{ППР}} = Z_{\min,\mathrm{уч}} - k_h H_{\max,\mathrm{уч}} - 0{,}1 \cdot 1{,}3(H_{5\%} - H_\mathrm{съёмки}) - \delta")
        st.markdown(
            "1. **Выберите створы участка.** Для рек шириной менее 50 м при сокращённом объёме изысканий п. 9.4 "
            "ВСН 163-83 предусматривает определение максимальной глубины по продольному профилю в пределах рассматриваемой "
            "макроформы. В приложении выборка поперечников даёт оценку по имеющимся промерам. При наличии более полных "
            "данных продольного профиля введите уточнённые значения вручную.\n"
            r"2. **Проверьте исходные отметки.** $Z_{\min,\mathrm{уч}}$ — наименьшая отметка дна по выбранным створам. "
            r"Урез у минимума берётся из того же поперечника. $H_{\max,\mathrm{уч}}$ — наибольшая разность между "
            "урезом и дном среди промеров с известным урезом. Она может быть получена в другом створе. "
            "Если максимальная глубина не определилась, используется разность заданного уреза у минимума и отметки минимума. "
            "Ручной ввод каждого параметра имеет приоритет.\n"
            r"3. **Уточните поправки.** $k_h H_{\max,\mathrm{уч}}$ — расчётная высота гряд, $\delta$ — погрешность промеров. "
            r"Коэффициент $k_h$ и погрешность обосновывают для участка. Значения 0,13 и 0,02 м — редактируемые "
            "настройки метода. Формула (27) ВСН 163-83 задаёт дополнительную деформацию от переформирования гряд. "
            "Для неё используют уровни на дату съёмки и 5%-ной обеспеченности в проектном створе на одной расчётной вертикали. "
            "Поправки вычитаются из минимума дна без промежуточного округления.\n"
            "4. **Задайте границы ППР.** Горизонталь ограничивается введёнными пикетами или бровками с отступлениями, "
            "полученными умножением заданных скоростей на срок прогноза. Указанные углы задают откосы до пересечения "
            "с линией земли. При пустых полях границ горизонталь проходит между крайними пикетами съёмки.\n\n"
            "[ВСН 163-83, пп. 9.3–9.4 и 9.13](https://www.docload.ru/Basesdoc/2/2867/index.htm)"
        )
    elif mountain_method:
        render_mountain_references()
    else:
        render_vsn_references()
    if not reach_method:
        render_scour_line_references(use_scheme, width_retreat)
