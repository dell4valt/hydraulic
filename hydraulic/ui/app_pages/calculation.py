"""Streamlit-интерфейс для расчётного пакета hydraulic."""

from __future__ import annotations

import time

import streamlit as st

from hydraulic import config
from hydraulic.precision import COLUMNS, display, fmt
from hydraulic.profile_data import make_morfostvor
from hydraulic.project import SETTING_RANGES
from hydraulic.ui import notifications as notify
from hydraulic.ui.project_ui import (
    CALC_LABELS,
    SIDEBAR_SETTINGS,
    calculation_signature,
    profile_calculation_signature,
    sync_sidebar_settings,
)
from hydraulic.ui.page_layout import page_heading
from hydraulic.ui.profile_editing import (
    _cancel_profile_navigation, _confirm_profile_leave, _number_or_text, _save_profile,
)


def _edit_probabilities(data: dict, key: str) -> tuple[list, int | None]:
    st.markdown("#### Обеспеченности и расходы")
    st.caption("Отметьте одну строку для расчётного уровня высоких вод (РУВВ).")
    state = st.session_state
    draft_key = "profile_probability_draft"
    draft = state.get(draft_key)
    if draft is None or draft["profile_key"] != key or (
        draft["editor_key"] not in state and not draft.pop("pending", False)
    ):
        rows = [
            {"label": str(label), "flow": flow, "ruvv": index == data["design_water_level_index"]}
            for index, (label, flow) in enumerate(data["probability"])
        ]
        draft = {"profile_key": key, "editor_key": f"{key}_probability", "rows": rows, "revision": 0}
    state[draft_key] = draft

    editor_key = draft["editor_key"]
    frame = pd.DataFrame(draft["rows"], columns=["label", "flow", "ruvv"]).astype(
        {"label": "string", "flow": "Float64", "ruvv": "boolean"}
    )
    edited = st.data_editor(
        frame, key=editor_key, num_rows="dynamic", hide_index=True, width="stretch",
        height=min(325, 38 + 35 * (len(frame) + 1)),
        column_config={
            "label": st.column_config.TextColumn("P, %", help="Обеспеченность в процентах или текстовая метка"),
            "flow": st.column_config.NumberColumn("Q, м³/с", format=fmt("flow"), min_value=0.0, help="Расход воды"),
            "ruvv": st.column_config.CheckboxColumn("РУВВ", width=63, help="Расчётный уровень высоких вод"),
        },
    )
    rows = edited.astype(object).where(edited.notna(), None).to_dict("records")
    selected = [index for index, row in enumerate(rows) if row["ruvv"]]
    if len(selected) > 1:
        deleted = set(state[editor_key]["deleted_rows"])
        remaining = [row for index, row in enumerate(draft["rows"]) if index not in deleted]
        previous = next((index for index, row in enumerate(remaining) if row["ruvv"]), None)
        chosen = next(index for index in reversed(selected) if index != previous)
        for index, row in enumerate(rows):
            row["ruvv"] = index == chosen
        revision = draft["revision"] + 1
        state[draft_key] = {
            "profile_key": key, "editor_key": f"{key}_{revision}_probability", "rows": rows, "revision": revision,
            "pending": True,
        }
        st.rerun()

    probabilities = [[_number_or_text(row["label"]), row["flow"]] for row in rows]
    return probabilities, selected[0] if selected else None


def parameter_signature() -> tuple[object, ...]:
    """Возвращает значения параметров, которые могут запустить новый расчёт."""
    return tuple(st.session_state.get(key) for key in SIDEBAR_SETTINGS)


profiles = st.session_state["project_profiles"]
source_key = st.session_state["active_profile_id"]
if source_key is None:
    page_heading("Расчёт")
    notify.info("Создайте створ на странице «Створ» или импортируйте данные через «Проект» → «Настройки проекта».")
    st.stop()

import pandas as pd

source = profiles[source_key]
profile_name = source["title"]
actions = page_heading("Расчёт", profile_name)
status = actions.empty()


def render_source_preview(section: str) -> None:
    from hydraulic.ui.profile_preview import render_profile_preview

    key = f"calculation_{section}_{source_key}"
    render_profile_preview(
        [{"x": x, "y": y} for x, y in source["points"]],
        source["sectors"], source["situation"], source["situation_borders"],
        key=key, view_key=key, top_limits=source["top_limits"],
        manual_water_elevation=make_morfostvor(source).legacy_water_elevation,
        manual_waterline=source.get("manual_waterline"),
    )


with st.sidebar:
    sync_sidebar_settings(st.session_state["project_settings"])
    st.divider()
    st.markdown("**Параметры расчёта**")
    calc_type_label = st.selectbox(
        "Тип расчёта",
        CALC_LABELS,
        key="sidebar_calc_type",
        on_change="ignore",
    )
    shezi_type = st.selectbox(
        "Формула коэффициента Шези",
        config.SHEZI_TYPE_DEFAULTS,
        key="sidebar_shezi_type",
        on_change="ignore",
    )
    st.checkbox(
        "Расчёт с переливом через бровку",
        key="sidebar_overflow",
        on_change="ignore",
    )
    st.checkbox(
        "Использовать среднюю глубину вместо гидравлического радиуса",
        key="sidebar_use_depth",
        on_change="ignore",
    )
    st.divider()
    st.markdown("**Расчётные кривые**")
    st.checkbox(
        "Сглаживать расчётные кривые",
        key="sidebar_smooth_curve",
        on_change="ignore",
    )
    with st.expander("Параметры сглаживания", expanded=False):
        st.slider(
            "Порог обнаружения скачка",
            min_value=0.00,
            max_value=0.08,
            step=0.001,
            format="%0.3f",
            help="Минимальное отклонение от локального тренда как доля диапазона кривой.",
            key="sidebar_smoothing_tolerance",
            on_change="ignore",
        )
        st.slider(
            "Точек отрисовки на интервал",
            min_value=1,
            max_value=20,
            key="sidebar_smoothing_points",
            on_change="ignore",
        )
        st.slider(
            "Закрепить начальные точки",
            min_value=0,
            max_value=SETTING_RANGES["HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS"][1],
            key="sidebar_smoothing_preserve",
            on_change="ignore",
        )
        st.slider(
            "Ширина окна вокруг скачка",
            min_value=0,
            max_value=SETTING_RANGES["HYDRAULIC_CURVE_SMOOTHING_WINDOW"][1],
            key="sidebar_smoothing_window",
            on_change="ignore",
        )
        st.slider(
            "Сила сглаживания",
            min_value=0.0,
            max_value=1.0,
            step=0.05,
            key="sidebar_smoothing_strength",
            on_change="ignore",
        )

result_sections = ["Обзор", "Графики", "Таблицы"]
section_state_key = "active_calculation_section"
section_widget_key = "calculation_result_tabs"


def save_active_section() -> None:
    """Сохраняет выбранную вкладку при переходах между страницами приложения."""
    st.session_state[section_state_key] = st.session_state[section_widget_key]


if st.session_state.get(section_widget_key) not in result_sections:
    saved_section = st.session_state.get(section_state_key)
    st.session_state[section_widget_key] = saved_section if saved_section in result_sections else result_sections[0]

overview_tab, charts_tab, tables_tab = st.tabs(
    result_sections,
    key=section_widget_key,
    on_change=save_active_section,
)

with overview_tab:
    main_charts = st.columns([1.6, 1])
    summary_slot = main_charts[1].empty()
    probability_section = main_charts[1].container(border=True, gap="small")

state = st.session_state
editor_key = f"calculation_{state.get('project_generation', 0)}_{source_key}_{state.get('profile_editor_revision', 0)}"
with probability_section:
    probabilities, design_index = _edit_probabilities(source, editor_key)
baseline = [[_number_or_text(str(label)), flow] for label, flow in source["probability"]]
changed = probabilities != baseline or design_index != source["design_water_level_index"]
payload = {**source, "probability": probabilities, "design_water_level_index": design_index}
if changed:
    try:
        _save_profile(payload, source_key)
    except ValueError as exc:
        message = str(exc)
        if state.get("calculation_results_by_source", {}).get(source_key):
            message += " Результаты приведены для сохранённых расходов."
        notify.error(message, target=probability_section)
    else:
        source = profiles[source_key]
        changed = False
        if state.get("automatic_recalculation_enabled"):
            state["calculation_recalc_pending_since"] = time.monotonic()
        if not state.get("profile_leave_action") and not state.get("calculate_profile"):
            st.rerun()

if action := state.get("profile_leave_action"):
    if changed:
        _confirm_profile_leave(action, payload, source_key)
        st.stop()
    _cancel_profile_navigation()
    action()

calculate_clicked = actions.button(
    "Рассчитать", icon=":material/calculate:", type="primary", key="calculate_profile", disabled=changed,
)

settings = st.session_state["project_settings"]
calculation_key = profile_calculation_signature(source, settings)
results_by_source = st.session_state.setdefault("calculation_results_by_source", {})

current_result = results_by_source.get(source_key, {})
automatic_recalculation_enabled = st.session_state.get("automatic_recalculation_enabled", False)
settings_parameters_changed = st.session_state.pop("settings_parameters_changed", False)
if (
    automatic_recalculation_enabled
    and settings_parameters_changed
    and current_result.get("calculation_key") != calculation_key
    and st.session_state.get("automatic_recalculation_failed_key") != calculation_key
    and "calculation_recalc_pending_since" not in st.session_state
):
    # Применённые на странице настроек параметры обновляют текущий профиль.
    st.session_state["calculation_recalc_pending_since"] = time.monotonic()

automatic_recalculation_requested = st.session_state.pop("automatic_recalculation_requested", False)
if not changed and (calculate_clicked or (
    automatic_recalculation_requested and current_result.get("calculation_key") != calculation_key
)):
    st.session_state.pop("calculation_recalc_pending_since", None)
    st.session_state.pop("automatic_recalculation_failed_key", None)
    state.pop("calculation_failure", None)
    with notify.busy("Выполняется расчёт…", target=status):
        try:
            calculated = make_morfostvor(source)
            calculated.calculate()

            state.get("calculation_charts", {}).pop(source_key, None)
            results_by_source[source_key] = {
                "calculated": calculated,
                "calculation_key": calculation_key,
                "source_key": source_key,
                "context": {
                    "profile_name": profile_name,
                    "calc_type_label": calc_type_label,
                    "shezi_type": shezi_type,
                },
            }
            st.session_state["automatic_recalculation_enabled"] = True
        except Exception as exc:
            st.session_state["automatic_recalculation_failed_key"] = calculation_key
            state["calculation_failure"] = notify.reason(exc)
    current_result = results_by_source.get(source_key, current_result)

calculation_failed = st.session_state.get("automatic_recalculation_failed_key") == calculation_key
has_current_calculation = not calculation_failed and current_result.get("calculation_key") == calculation_key
if calculation_failed and not changed:
    detail = state.get("calculation_failure", "Проверьте исходные данные.")
    if current_result:
        detail += " Показаны результаты предыдущего расчёта."
    notify.error(f"Не удалось выполнить расчёт. {detail}")
if changed:
    notify.status("Требуется перерасчёт", target=status)
elif calculation_failed or not current_result:
    notify.status("Расчёт не выполнен", target=status)
elif has_current_calculation:
    notify.status("Расчёт актуален", target=status)
else:
    notify.status("Требуется перерасчёт", target=status)


@st.fragment(run_every=0.4)
def monitor_calculation_parameters() -> None:
    """Отслеживает параметры в фоне и обновляет расчёт после паузы во вводе."""
    signature = parameter_signature()
    previous_signature = st.session_state.get("observed_calculation_parameters")
    if previous_signature is None:
        st.session_state["observed_calculation_parameters"] = signature
    elif signature != previous_signature:
        st.session_state["observed_calculation_parameters"] = signature
        if st.session_state.get("automatic_recalculation_enabled", False):
            st.session_state["calculation_recalc_pending_since"] = time.monotonic()

    pending_since = st.session_state.get("calculation_recalc_pending_since")
    if pending_since is None or not st.session_state.get("automatic_recalculation_enabled", False):
        return

    if time.monotonic() - pending_since >= 0.8:
        st.session_state.pop("calculation_recalc_pending_since", None)
        st.session_state["automatic_recalculation_requested"] = True
        st.rerun()


if not changed:
    monitor_calculation_parameters()

calculated = current_result.get("calculated")
has_calculation = calculated is not None
has_same_source = has_calculation and current_result.get("source_key") == source_key
calculated_context = current_result.get("context", {})
has_selected_calculation = has_calculation and has_same_source
if has_selected_calculation and not has_current_calculation and not changed and not calculation_failed:
    notify.warning(f"Показаны прежние результаты для створа «{profile_name}».")


show_charts = has_selected_calculation and (overview_tab.open or charts_tab.open)
if show_charts:
    from hydraulic.ui.calculation_charts import CalculationCharts, remember_charts

    previews = state.setdefault("calculation_charts", {})
    charts = previews.pop(source_key, None)
    chart_key = calculation_signature([current_result["calculation_key"], settings])
    if charts is None or charts.calculation_key != chart_key:
        charts = CalculationCharts(chart_key)

    scour_line = ()
    parameters = state.get("project_deformations", {}).get(source_key)
    if has_current_calculation and parameters:
        from hydraulic.deformation_profile import profile_scour

        longitudinal = state.get("longitudinal_state", {})
        inputs = {key: longitudinal[key] for key in ("profiles", "stations", "slopes") if key in longitudinal}
        scour_line = profile_scour(source_key, calculated, parameters, profiles, inputs).line


if overview_tab.open:
    with overview_tab:
        if has_selected_calculation:
            levels = calculated.levels_result

            with main_charts[0]:
                with st.container(border=True, key=f"overview_profile_{source_key[:16]}"):
                    charts.profile(calculated, scour_line, model=True)
            with summary_slot.container():
                with st.container(border=True):
                    summary = "\n".join(
                        f"- **P{p}**: *{display(q, 'flow')}* м³/с, **H{p}:** *{display(h, 'elevation')}* м, "
                        f"**V{p}:** *{display(v, 'speed')}* м/с"
                        for p, q, h, v in levels[["P", "Q", "H", "V"]].itertuples(index=False, name=None)
                    )
                    st.markdown("#### Сводка расчёта")
                    st.markdown(
                        f"Створ: **{calculated_context.get('profile_name', '—')}**  \n "
                        f"Тип расчёта: **{calculated_context.get('calc_type_label', '—')}**  \n "
                        f"Формула Шези: **{calculated_context.get('shezi_type', '—')}**  \n "
                        f"Расчётных участков: **{len(calculated.sectors_result) - 1}**  \n "
                        f"Расчётных обеспеченностей: **{len(levels)}**  \n{summary}",
                    )

            with st.container(border=True):
                charts.curve(calculated, "fig_qwvh")

            def max_value(column: str) -> float:
                values = pd.to_numeric(levels[column], errors="coerce").dropna()
                return float(values.max()) if not values.empty else float("nan")

            metric_cols = st.columns(4)
            metric_cols[0].metric("Максимальный расход", f"{display(max_value('Q'), 'flow')} м³/с")
            metric_cols[1].metric("Наивысший уровень", f"{display(max_value('H'), 'elevation')} м")
            metric_cols[2].metric("Максимальная скорость", f"{display(max_value('V'), 'speed')} м/с")
            metric_cols[3].metric("Расчётные уровни", f"{len(levels)}")

            st.caption(f"Расчётных участков: {len(calculated.sectors_result)}")
        else:
            if not calculation_failed and not changed:
                notify.info("Задайте расходы и параметры расчёта, затем нажмите «Рассчитать».", target=summary_slot)
            with main_charts[0].container(border=True, key=f"overview_profile_{source_key[:16]}"):
                st.markdown("#### Поперечный профиль")
                render_source_preview("overview")

if charts_tab.open:
    with charts_tab:
        with st.container(key=f"selected_profile_charts_{source_key[:16]}"):
            if has_selected_calculation:
                chart_rows = [st.columns(2), st.columns(2)]
                for col, graph, title in [
                    (chart_rows[0][0], "fig_profile", "Поперечный профиль"),
                    (chart_rows[0][1], "fig_qh", "Гидравлическая кривая Q(H)"),
                    (chart_rows[1][0], "fig_qv", "Расход и скорость Q(V)"),
                    (chart_rows[1][1], "fig_qwvh", "Расход, площадь и скорость от уровня"),
                ]:
                    with col:
                        with st.container(border=True):
                            st.markdown(f"#### {title}")
                            if graph == "fig_profile":
                                charts.profile(calculated, scour_line, model=True)
                            else:
                                charts.curve(calculated, graph)
            else:
                if not calculation_failed and not changed:
                    notify.info("Расчётные графики появятся после расчёта профиля.")
                with st.container(border=True):
                    st.markdown(f"#### Поперечный профиль выбранного створа: {profile_name}")
                    render_source_preview("charts")

if show_charts:
    remember_charts(previews, source_key, charts)

if tables_tab.open:
    with tables_tab:
        if has_selected_calculation:
            st.markdown("#### Результаты расчётов")
            def formats(frame, labels=None):
                return {
                    label: st.column_config.NumberColumn(format=fmt(COLUMNS[field]))
                    for field, label in zip(frame.columns, frame.columns if labels is None else labels)
                    if field in COLUMNS
                }

            st.dataframe(calculated.levels_result, column_config=formats(calculated.levels_result), width="stretch", hide_index=True)

            st.markdown("#### Результаты расчётов по участкам (для РУВВ)")
            sector_results = calculated.sectors_result.rename(
                columns={
                    "name": "Участок",
                    "slope": "Уклон, ‰",
                    "roughness": "Шероховатость n",
                    "consumption": "Расход Q, м³/с",
                    "depth": "Средняя глубина, м",
                    "speed": "Скорость V, м/с",
                    "width": "Ширина, м",
                    "area": "Площадь, м²",
                }
            )
            st.dataframe(sector_results, column_config=formats(calculated.sectors_result, sector_results.columns), width="stretch", hide_index=True)

            full = st.expander("Полная таблица расчёта по уровням", expanded=False, on_change="rerun")
            if full.open:
                full_table = calculated.hydraulic_table.reset_index()
                full.dataframe(full_table, column_config=formats(full_table), width="stretch", hide_index=True)
        elif not calculation_failed and not changed:
            notify.info("Таблицы результатов появятся после расчёта профиля.")
