"""Прогнозируемый профиль размыва и дополнительная донная деформация по ВСН 163-83."""

from math import isfinite

import pandas as pd
import streamlit as st

from hydraulic.longitudinal import station_distance, water_surface_slopes
from hydraulic.longitudinal_graph import WATER_SLOPE
from hydraulic.mountain_scour import mountain_depths
from hydraulic.profile_data import make_morfostvor
from hydraulic.profile_validation import is_number
from hydraulic.scour import (
    CHANNEL_PROCESSES,
    REDUCED_SURVEY_PROCESSES,
    VERTICAL_PROCESSES,
    build_scour_line,
    join_scour_line_to_bed,
    parse_scour_profile,
    retreat_from_widths,
)
from hydraulic.ui.profile_preview import render_profile_preview
from hydraulic.ui.project_ui import profile_calculation_signature


st.header("Деформации")
state = st.session_state
profile_id = state["active_profile_id"]
if profile_id is None:
    st.info("Добавьте створ на странице «Створ».")
    st.stop()

source = state["project_profiles"][profile_id]
key = f"deformations_{profile_id}"
parameters = state.setdefault("project_deformations", {}).setdefault(profile_id, {})
st.caption(f"Створ: {source['title']}")

points = [{"x": x, "y": y} for x, y in source["points"]]
valid_indices = [
    index for index, (x, y) in enumerate(source["points"])
    if x is not None and y is not None and isfinite(x) and isfinite(y)
]
if not valid_indices:
    st.info("Укажите пикетаж и отметку точки поперечного профиля.")
    st.stop()
lowest_bed = min(points[i]["y"] for i in valid_indices)
valid_points = set(valid_indices)
lowest_indices = [i for i in valid_indices if points[i]["y"] == lowest_bed]
bank_types = {"Левая": "бровка левая", "Правая": "бровка правая"}
crest_fields = {"Левая": "left_crest", "Правая": "right_crest"}
crest_mode_key = f"{key}_crest_mode"


def saved_point(field: str) -> int | None:
    coords = parameters.get(field)
    return next((i for i in valid_indices if list(source["points"][i]) == coords), None)


def save_parameter(field: str, widget_key: str, scale: float = 1) -> None:
    value = state[widget_key]
    if field == "vertical":
        value = list(source["points"][value])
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

def number_parameter(field: str, label: str, *, scale: float = 1, **kwargs):
    widget_key = f"{key}_{field}"
    if widget_key not in state:
        saved = parameters.get(field)
        state[widget_key] = saved * scale if saved is not None else None
    value = st.number_input(
        label, value=None, key=widget_key, on_change=save_parameter, args=(field, widget_key, scale), **kwargs,
    )
    return value / scale if value is not None else None


crests = {}
for bank, border_type in bank_types.items():
    candidates = [
        border["point"] for border in source["situation_borders"]
        if border["type"].strip().casefold() == border_type and border["point"] in valid_points
    ]
    bottom = lowest_indices[0 if bank == "Левая" else -1]
    automatic = min(candidates, key=lambda i: abs(points[i]["x"] - points[bottom]["x"]), default=None)
    override = saved_point(crest_fields[bank])
    crests[bank] = override if override is not None else automatic


def bank_slope(crest: int, step: int):
    """Берёт первый нисходящий отрезок от бровки в сторону русла, пропуская площадку."""
    end = crest + step
    while end in valid_points and points[end]["y"] == points[crest]["y"]:
        end += step
    if end not in valid_points or points[end]["y"] >= points[crest]["y"]:
        raise ValueError("От каждой бровки в направлении русла должен идти нисходящий склон.")
    start, end = sorted((crest, end))
    return source["points"][start], source["points"][end]

profile = make_morfostvor(source)
profile_water_level = profile.longitudinal_water_elevation


result = state.get("calculation_results_by_source", {}).get(profile_id, {})
calculated = result.get("calculated")
calculated_level = None
levels = None
if calculated is not None and result.get("calculation_key") == profile_calculation_signature(
    source, state["project_settings"]
):
    levels = calculated.levels_result
    probabilities = levels["P"].astype(str).str.strip().str.rstrip("%").str.replace(",", ".", regex=False)
    is_five_percent = pd.to_numeric(probabilities, errors="coerce").eq(5)
    five_percent = pd.to_numeric(levels.loc[is_five_percent, "H"], errors="coerce")
    candidates = five_percent[five_percent.map(isfinite)].unique()
    if len(candidates) == 1:
        calculated_level = float(candidates[0])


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


def render_mountain_method() -> tuple[float | None, list[dict]]:
    st.caption("Упрощённая зависимость для прямолинейного устойчивого аллювиального участка русла.")
    longitudinal = state.get("longitudinal_state", {})
    all_profiles = state["project_profiles"]
    selection = longitudinal.get("profiles", all_profiles)
    distances = longitudinal.get("stations", {})
    observations = {}
    if profile_id in selection:
        for selected_id in selection:
            if selected_id not in all_profiles:
                continue
            selected_profile = all_profiles[selected_id]
            distance = station_distance(selected_id, selected_profile, distances)
            if distance is not None:
                water = profile_water_level if selected_id == profile_id else make_morfostvor(
                    selected_profile
                ).longitudinal_water_elevation
                observations[selected_id] = (distance, water)
    slopes = water_surface_slopes(observations)
    slopes.update(longitudinal.get("slopes", {}))
    profile_slope = slopes.get(profile_id)
    st.subheader("Исходные данные")
    manual_slope = number_parameter(
        "mountain_slope", WATER_SLOPE, min_value=0.0, step=0.001, format="%.3f",
        placeholder=f"{profile_slope:.3f} с продольного профиля" if profile_slope is not None and profile_slope > 0 else "Введите уклон",
        help="Ручное значение заменяет уклон с продольного профиля. Очистите поле, чтобы вернуть автоподстановку.",
    )
    slope = manual_slope
    if slope is None:
        if profile_slope is not None and profile_slope > 0:
            slope = profile_slope
        elif profile_slope is not None:
            st.warning("Уклон свободной поверхности неположительный. Проверьте направление пикетажа и отметки или введите уклон вручную.")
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
                "mountain_coefficient", "Коэффициент K", min_value=0.0, step=0.01, format="%.3f",
                placeholder="Например, 0,38",
                help="Применяется ко всем расчётным расходам створа.",
            )
            st.caption("Пустое поле включает подбор по таблице 11.")

    if levels is None:
        st.info("Выполните гидравлический расчёт створа на странице «Расчёт».")
        return None, []
    if slope is None:
        return None, []
    if manual_coefficient is None and turbidity is None:
        automatic.caption("Для подбора K укажите мутность.")
        return None, []
    if armor is None and deposits is not None and turbidity is not None and 500 <= turbidity <= 10_000:
        armor = 1.8 * deposits
    if manual_coefficient is None and armor is None:
        automatic.caption("Укажите измеренный диаметр отмостки или исходные данные для формулы (5).")
        return None, []
    turbidity_g_per_l = turbidity / 1000 if turbidity is not None else None
    armor_m = armor / 1000 if armor is not None else None

    scenarios = [
        (
            f"{probability} · Q={discharge:g} м³/с · уровень {elevation:g} м",
            f"{probability} · Q={discharge:g} м³/с · уровень {elevation:.2f} м",
            discharge, elevation,
        )
        for probability, discharge, elevation in levels[["P", "Q", "H"]].itertuples(index=False, name=None)
        if isfinite(discharge) and discharge > 0 and isfinite(elevation)
    ]
    if not scenarios:
        st.info("В суммарной кривой нет расчётных случаев с положительным расходом и определённой отметкой воды.")
        return None, []

    if manual_coefficient is None:
        st.caption(f"Диаметр отмостки {armor:.3f} мм · мутность для таблицы 11 {turbidity_g_per_l:g} г/л")
    rows = {}
    for label, display_label, discharge, elevation in scenarios:
        try:
            if not isfinite(elevation):
                raise ValueError("Отметка воды должна быть конечной.")
            coefficient, depth, maximum_depth = mountain_depths(
                discharge, slope, turbidity_g_per_l, armor_m, coefficient=manual_coefficient,
            )
        except ValueError as exc:
            st.warning(f"{display_label}. {exc}")
            continue
        forecast = elevation - maximum_depth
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
        return None, []
    st.subheader("Результаты расчёта")
    st.caption("Расходы и отметки воды взяты из суммарной кривой Q(H) створа.")
    table = pd.DataFrame(rows.values())
    elevation_columns = {"Уровень, м", "Прогнозная отметка дна, м"}
    st.dataframe(
        table,
        hide_index=True,
        column_config={
            column: st.column_config.NumberColumn(format="%.2f" if column in elevation_columns else "%.3f")
            for column in table.select_dtypes(include="number").columns
        },
    )
    labels = sorted(rows, key=lambda label: rows[label]["Прогнозная отметка дна, м"])
    scenario_key = f"{key}_mountain_scenario"
    saved = parameters.get("mountain_scenario")
    selected = st.selectbox(
        "Расчётный случай для линии размыва", labels,
        index=labels.index(saved) if saved in rows else 0,
        format_func=lambda label: rows[label]["Расчётный случай"],
        key=scenario_key, on_change=save_parameter, args=("mountain_scenario", scenario_key),
    )
    st.metric("Размыв относительно наинизшей отметки дна", f"{rows[selected]['Вертикальный размыв, м']:.3f} м")
    left = crests["Левая"]
    right = crests["Правая"]
    if left is None or right is None or points[left]["x"] >= points[right]["x"]:
        left, right = valid_indices[0], valid_indices[-1]
    reference_lines = [
        {
            "x": points[left]["x"], "x2": points[right]["x"],
            "y": row["Прогнозная отметка дна, м"],
            "scenario": row["Расчётный случай"], "selected": label == selected,
        }
        for label, row in rows.items()
    ]
    return min(lowest_bed, rows[selected]["Прогнозная отметка дна, м"]), reference_lines


with st.sidebar:
    methods = {"vsn": "ВСН 163-83", "mountain_1972": "Устойчивые аллювиальные русла горных рек, 1972"}
    method_key = f"{key}_vertical_method"
    vertical_method = st.selectbox(
        "Методика расчёта вертикальных деформаций", list(methods),
        index=list(methods).index(parameters.get("vertical_method", "vsn")),
        format_func=methods.__getitem__, key=method_key,
        on_change=save_parameter, args=("vertical_method", method_key),
    )
    mountain_method = vertical_method == "mountain_1972"
    process_key = f"{key}_channel_process"
    processes = [None, *CHANNEL_PROCESSES]
    process = st.selectbox(
        "Тип руслового процесса", processes, index=processes.index(parameters.get("channel_process")),
        format_func=lambda value: CHANNEL_PROCESSES.get(value, "Не указан"),
        key=process_key, on_change=save_parameter, args=("channel_process", process_key),
    )
    reduced_survey = False
    if process in REDUCED_SURVEY_PROCESSES:
        reduced_key = f"{key}_reduced_survey"
        reduced_survey = st.checkbox(
            "Сокращённый объём изысканий", value=parameters.get("reduced_survey", False),
            key=reduced_key, on_change=save_parameter, args=("reduced_survey", reduced_key),
        )

chart = st.container()
inputs = st.container()
survey_override = None
vertical_anchor = None
with inputs:
    use_scheme = process in (None, "free_meandering") or reduced_survey
    width_retreat = reduced_survey and process in VERTICAL_PROCESSES
    if not use_scheme:
        state.pop(crest_mode_key, None)
    scour_levels = []
    if mountain_method:
        base, scour_levels = render_mountain_method()
        adjusted = None
    else:
        vertical_key = f"{key}_vertical"
        vertical = saved_point("vertical")
        index = st.selectbox(
            "Расчётная вертикаль",
            valid_indices,
            index=valid_indices.index(lowest_indices[0] if vertical is None else vertical),
            format_func=lambda i: f"Точка {i + 1} · {points[i]['x']:g} м · дно {points[i]['y']:.2f} м",
            key=vertical_key, on_change=save_parameter, args=("vertical", vertical_key),
        )
        x, bed = source["points"][index]
        survey_override = number_parameter(
            "survey",
            "Отметка уреза воды на дату съёмки, м",
            placeholder=f"{profile_water_level:.2f} из створа" if profile_water_level is not None else "Введите отметку",
            format="%.2f",
            help="Введите другую отметку для текущего расчёта. Очистите поле, чтобы снова использовать отметку из створа.",
        )
        surveyed_level = survey_override if survey_override is not None else profile_water_level
        vertical_anchor = {"x": x, "y": bed}
        st.markdown(
            "Дополнительная деформация дна от переформирования гряд · "
            "[ВСН 163-83, п. 9.13, формула (27)](https://www.docload.ru/Basesdoc/2/2867/index.htm)"
        )
        manual_level = number_parameter(
            "five_percent",
            "Отметка воды 5%-ной обеспеченности, м",
            placeholder=f"{calculated_level:.2f} из расчёта" if calculated_level is not None else "Введите отметку",
            format="%.2f",
        )
        water_level = manual_level if manual_level is not None else calculated_level
        base = number_parameter(
            "base",
            "Наинизшая отметка глубинного размыва до учёта гряд, м",
            format="%.2f",
            help="Введите наинизшую прогнозную отметку по результатам оценки многолетних и сезонных деформаций.",
        ) if use_scheme else None
        adjusted = None
        if surveyed_level is not None and water_level is not None:
            if not all(isfinite(level) for level in (surveyed_level, water_level)):
                st.warning("Введите конечные значения отметок воды.")
            elif not bed <= surveyed_level <= water_level:
                st.warning("На расчётной вертикали отметка дна должна быть не выше уровня съёмки, а уровень съёмки — не выше уровня 5%-ной обеспеченности.")
            else:
                st.latex(r"\Delta_{\mathrm{г}} = 0{,}1 \cdot 1{,}3 \cdot (H_{5\%} - H)")
                st.caption(f"Глубина при съёмке {surveyed_level - bed:.3f} м · при уровне 5% {water_level - bed:.3f} м")
                deformation = 0.1 * 1.3 * (water_level - surveyed_level)
                st.metric("Дополнительная деформация дна", f"{deformation:.3f} м")
                if base is not None and isfinite(base) and base <= lowest_bed:
                    adjusted = base - deformation
                    st.metric("Наинизшая отметка размыва с учётом гряд", f"{adjusted:.2f} м")

    st.subheader("Линия возможного размыва")
    scour_line = []
    bed_profile = [tuple(source["points"][index]) for index in valid_indices]
    if not use_scheme:
        if process in VERTICAL_PROCESSES:
            st.caption("Учитываются высотные деформации дна. Вставьте итоговый профиль глубинного размыва, полученный по совмещённым поперечникам с учётом сезонных деформаций и гряд.")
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
                st.warning(str(exc))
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
            key=scheme_key, on_change=save_parameter, args=("elastic_bend", scheme_key),
        )
        retreats = []
        for retreat_label, field in (("левого", "left_retreat"), ("правого", "right_retreat")):
            if not width_retreat:
                retreats.append(number_parameter(
                    field, f"Расчётное отступление {retreat_label} берега, м", min_value=0.0, step=0.1,
                    help="Введите 0, если отступление этого берега отсутствует.",
                ))
        if width_retreat:
            maximum_width = number_parameter(
                "maximum_width", "Максимальная ширина между бровками на участке совмещения, м",
                min_value=0.001, step=1.0, format="%.3f",
            )
            retreats = [None, None]
            if all(crest is not None for crest in crests.values()):
                section_width = points[crests["Правая"]]["x"] - points[crests["Левая"]]["x"]
                st.caption(f"Ширина между бровками в створе: {section_width:.3f} м")
                if maximum_width is not None:
                    try:
                        retreat = retreat_from_widths(maximum_width, section_width)
                    except ValueError as exc:
                        st.warning(str(exc))
                    else:
                        retreats = [retreat, retreat]
                        st.metric("Отступление каждой бровки по формуле (26)", f"{retreat:.3f} м")
        include_dunes = False
        if not mountain_method:
            dunes_key = f"{key}_include_dunes"
            include_dunes = st.checkbox(
                "Учитывать деформацию от гряд", value=parameters.get("include_dunes", True), key=dunes_key,
                on_change=save_parameter, args=("include_dunes", dunes_key),
            )
        if base is not None and (not isfinite(base) or base > lowest_bed):
            st.warning("Отметка глубинного размыва должна быть конечной и не выше наинизшей отметки существующего дна.")
        elif base is None or any(value is None for value in (*crests.values(), *retreats)):
            depth_instruction = "Рассчитайте отметку размыва" if mountain_method else "Укажите отметку глубинного размыва"
            bank_instruction = (
                "укажите обе бровки и максимальную ширину участка" if width_retreat
                else "укажите обе бровки и расчётное отступление каждого берега"
            )
            st.caption(f"{depth_instruction}, {bank_instruction}.")
        elif include_dunes and adjusted is None:
            st.info("Укажите уровни воды для расчёта деформации от гряд или отключите её учёт в линии размыва.")
        else:
            try:
                left = bank_slope(crests["Левая"], 1)
                right = bank_slope(crests["Правая"], -1)
                scour_line = build_scour_line(
                    left, right, *retreats, lowest_bed, adjusted if include_dunes else base,
                    elastic_bend=elastic_bend, bed_profile=bed_profile,
                )
            except ValueError as exc:
                st.warning(str(exc))

with chart:
    has_survey_override = survey_override is not None and isfinite(survey_override)
    st.subheader("Поперечный профиль")
    crest_mode = None
    if use_scheme:
        with st.container(horizontal=True, vertical_alignment="bottom", gap="small"):
            crest_mode = st.segmented_control(
                "Выбор бровки", list(crest_fields), key=crest_mode_key,
                format_func=lambda bank: f"{bank} бровка", wrap=True,
            )
            for bank, caption in (("Левая", "Сбросить левую бровку"), ("Правая", "Сбросить правую бровку")):
                if crest_fields[bank] in parameters:
                    st.button(caption, key=f"{key}_{crest_fields[bank]}_reset", on_click=reset_crest, args=(bank,))
        captions = []
        for bank, crest in crests.items():
            if crest is not None:
                origin = "выбрана вручную" if saved_point(crest_fields[bank]) is not None else "из створа"
                captions.append(f"{bank} бровка — точка {crest + 1}, пикетаж {points[crest]['x']:g} м ({origin})")
        if captions:
            st.caption(" · ".join(captions))
    if crest_mode:
        st.info(f"Щёлкните точку на профиле. Выбор: {crest_mode.lower()} бровка.")
    selected_crest = render_profile_preview(
        points, source["sectors"], source["situation"], source["situation_borders"],
        key=f"{key}_chart_{crest_mode}", view_key=key,
        top_limit_anchor=(
            {"x": points[lowest_indices[0]]["x"], "y": base}
            if mountain_method and base is not None else vertical_anchor
        ),
        manual_water_elevation=survey_override if has_survey_override else profile.legacy_water_elevation,
        manual_waterline=True if has_survey_override else profile.manual_waterline,
        scour_line=scour_line,
        scour_levels=scour_levels,
        bank_crests=crests,
        targets=valid_indices if crest_mode else (),
    )
    if crest_mode and selected_crest in valid_points:
        parameters[crest_fields[crest_mode]] = list(source["points"][selected_crest])
        state.pop(crest_mode_key)
        st.rerun()
    if mountain_method and base is not None:
        st.caption(
            "Горизонтальный пунктир показывает прогнозные отметки дна по расчётным случаям. "
            "Выбранный случай выделен. Точка отмечает принятую отметку для построения профиля."
        )
    elif vertical_anchor is not None:
        st.caption("Точка показывает выбранную расчётную вертикаль.")
    if scour_line:
        st.markdown("**Красный пунктир — профиль возможного размыва**")
        st.dataframe(
            pd.DataFrame(scour_line, columns=["Пикетаж, м", "Отметка, м"]),
            hide_index=True,
            column_config={
                "Пикетаж, м": st.column_config.NumberColumn(format="%.3f"),
                "Отметка, м": st.column_config.NumberColumn(format="%.2f"),
            },
        )


with st.expander("Методика расчёта"):
    if mountain_method:
        render_mountain_references()
    else:
        render_vsn_references()
    render_scour_line_references(use_scheme, width_retreat)
