"""Streamlit-интерфейс для расчётного пакета hydraulic."""

from __future__ import annotations

import tempfile
import time
from pathlib import Path

import pandas as pd
import streamlit as st
from pathvalidate import sanitize_filename

from hydraulic import config
from hydraulic.precision import COLUMNS, display, fmt
from hydraulic.deformation_profile import profile_scour
from hydraulic.profile_data import make_morfostvor
from hydraulic.project import SETTING_RANGES
from hydraulic.ui.project_ui import (
    CALC_LABELS,
    calculation_signature,
    SIDEBAR_SETTINGS,
    profile_calculation_signature,
    sync_sidebar_settings,
)
from hydraulic.report import generate_morfostvor_report
from hydraulic.report_lib import insert_summary_QV_tables
from hydraulic.ui.page_layout import page_heading
from hydraulic.ui.profile_preview import render_profile_preview


def parameter_signature() -> tuple[object, ...]:
    """Возвращает значения параметров, которые могут запустить новый расчёт."""
    return tuple(st.session_state.get(key) for key in SIDEBAR_SETTINGS)


profiles = st.session_state["project_profiles"]
source_key = st.session_state["active_profile_id"]
if source_key is None:
    page_heading("Расчёт")
    st.info("Создайте створ на странице «Створ» или импортируйте данные через «Проект» → «Настройки проекта».")
    st.stop()

source = profiles[source_key]
profile_name = source["title"]
actions = page_heading("Расчёт", profile_name)
status = actions.empty()


def render_source_preview(section: str) -> None:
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
calculate_clicked = actions.button(
    "Рассчитать", icon=":material/calculate:", type="primary", key="calculate_profile",
)

if calculate_clicked or automatic_recalculation_requested:
    status.caption("Выполняется расчёт…")
    st.session_state.pop("calculation_recalc_pending_since", None)
    st.session_state.pop("calculation_recalc_toast_shown", None)
    st.session_state.pop("automatic_recalculation_failed_key", None)
    with st.spinner("Выполняется расчёт текущего профиля…"):
        try:
            calculated = make_morfostvor(source)
            calculated.calculate()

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
            st.toast("Расчёт профиля обновлён.", icon="✅")
        except Exception as exc:
            st.session_state["automatic_recalculation_failed_key"] = calculation_key
            st.session_state.pop("calculation_recalc_toast_shown", None)
            st.error(f"Не удалось выполнить расчёт: {exc}")
    current_result = results_by_source.get(source_key, current_result)

calculation_failed = st.session_state.get("automatic_recalculation_failed_key") == calculation_key
has_current_calculation = not calculation_failed and current_result.get("calculation_key") == calculation_key
if calculation_failed or not current_result:
    status.caption("Расчёт не выполнен")
elif has_current_calculation:
    status.caption("Расчёт актуален")
else:
    status.caption("Требуется перерасчёт")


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
            st.session_state.pop("calculation_recalc_toast_shown", None)

    pending_since = st.session_state.get("calculation_recalc_pending_since")
    if pending_since is None or not st.session_state.get("automatic_recalculation_enabled", False):
        return

    if not st.session_state.get("calculation_recalc_toast_shown"):
        st.toast("Параметры изменены. Профиль пересчитается после завершения ввода…", icon="⏳")
        st.session_state["calculation_recalc_toast_shown"] = True

    if time.monotonic() - pending_since >= 0.8:
        st.session_state.pop("calculation_recalc_pending_since", None)
        st.session_state.pop("calculation_recalc_toast_shown", None)
        st.session_state["automatic_recalculation_requested"] = True
        st.rerun()


monitor_calculation_parameters()

with st.sidebar:
    st.divider()
    st.markdown("**Отчёты**")
    report_clicked = st.button(
        "Создать отчёт по створу",
        width="stretch",
        disabled=not has_current_calculation,
        help=None if has_current_calculation else "Сначала выполните расчёт для текущих исходных данных.",
    )
    all_profiles_clicked = st.button("Рассчитать все створы и создать отчёт", width="stretch")

deformations = st.session_state.get("project_deformations", {})
longitudinal = st.session_state.get("longitudinal_state", {})
longitudinal_inputs = {key: longitudinal[key] for key in ("profiles", "stations", "slopes") if key in longitudinal}
report_context = calculation_signature([list(profiles.items()), deformations, longitudinal_inputs])
report_key = (calculation_key, report_context)

if report_clicked:
    report_name = f"{sanitize_filename(profile_name) or 'profile'}_профиль.docx"
    calculated = current_result["calculated"]
    try:
        with tempfile.TemporaryDirectory(prefix="hydraulic_report_") as temp_dir:
            output_path = Path(temp_dir) / "report.docx"
            config.TEMP_DIR_NAME = str(Path(temp_dir) / "images")
            scour = profile_scour(source_key, calculated, deformations.get(source_key), profiles, longitudinal_inputs)
            generate_morfostvor_report(calculated, str(output_path), scour_line=scour.line)
            report_bytes = output_path.read_bytes()
        current_result["report"] = report_bytes
        current_result["report_name"] = Path(report_name).name
        current_result["report_calculation_key"] = report_key
    except Exception as exc:
        st.error(f"Не удалось создать отчёт: {exc}")

if current_result.get("report"):
    with st.sidebar:
        stale_report = not has_current_calculation or current_result.get("report_calculation_key") != report_key
        if stale_report:
            st.caption("Отчёт по створу устарел. Сформируйте его заново.")
        st.download_button(
            "Скачать отчёт по створу",
            data=current_result["report"],
            file_name=current_result["report_name"],
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            width="stretch",
            disabled=stale_report,
            key=f"download_single_profile_report_{source_key[:12]}",
        )

if all_profiles_clicked or st.session_state.get("all_profiles_report"):
    all_calculation_key = (profile_calculation_signature(list(profiles.items()), settings), report_context)

if all_profiles_clicked:
    project_name = sanitize_filename(st.session_state["project_name"]) or "project"
    all_report_name = f"{project_name}_все_профили.docx"
    start_notice = st.toast("Расчёт всех профилей запущен, пожалуйста подождите…", icon="⏳", duration="infinite")
    with st.spinner("Выполняется расчёт всех профилей и формируется общий отчёт, пожалуйста подождите…"):
        try:
            with tempfile.TemporaryDirectory(prefix="hydraulic_all_profiles_") as temp_dir:
                output_path = Path(temp_dir) / "report.docx"
                config.TEMP_DIR_NAME = str(Path(temp_dir) / "images")
                calculated_profiles = []
                for profile_id, data in profiles.items():
                    morfostvor = make_morfostvor(data)
                    morfostvor.calculate()
                    scour = profile_scour(
                        profile_id, morfostvor, deformations.get(profile_id), profiles, longitudinal_inputs,
                    )
                    generate_morfostvor_report(morfostvor, str(output_path), scour_line=scour.line)
                    calculated_profiles.append(morfostvor)
                insert_summary_QV_tables(calculated_profiles, str(output_path))
                all_report_bytes = output_path.read_bytes()

            st.session_state["all_profiles_report"] = all_report_bytes
            st.session_state["all_profiles_report_name"] = all_report_name
            st.session_state["all_profiles_calculation_key"] = all_calculation_key
            start_notice.toast("Расчёт всех профилей завершён. Отчёт готов.", icon="✅", duration="short")
        except Exception as exc:
            start_notice.toast(f"Не удалось рассчитать все профили: {exc}", icon="❌", duration="long")
            st.error(f"Не удалось рассчитать все профили: {exc}")

if st.session_state.get("all_profiles_report"):
    with st.sidebar:
        stale_report = st.session_state.get("all_profiles_calculation_key") != all_calculation_key
        if stale_report:
            st.caption("Отчёт по всем створам устарел. Сформируйте его заново.")
        st.download_button(
            "Скачать отчёт по всем створам",
            data=st.session_state["all_profiles_report"],
            file_name=st.session_state["all_profiles_report_name"],
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            width="stretch",
            disabled=stale_report,
            key="download_all_profiles_report",
        )


calculated = current_result.get("calculated")
has_calculation = calculated is not None
has_same_source = has_calculation and current_result.get("source_key") == source_key
calculated_context = current_result.get("context", {})
has_selected_calculation = has_calculation and has_same_source
if has_selected_calculation and not has_current_calculation:
    st.warning(
        f"Параметры или исходные данные створа «{profile_name}» изменились. "
        "Нажмите «Рассчитать», чтобы обновить результаты."
    )


def render_calculated_profile():
    profile = calculated.fig_profile
    scour = profile_scour(
        source_key, calculated, deformations.get(source_key), profiles, longitudinal_inputs,
    ) if has_current_calculation else None
    with profile.with_scour_line(scour.line if scour else ()) as figure:
        st.pyplot(figure, use_container_width=True)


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

if overview_tab.open:
    with overview_tab:
        if has_selected_calculation:
            levels = calculated.levels_result

            main_charts = st.columns([1.6, 1])
            with main_charts[0]:
                with st.container(border=True, key=f"overview_profile_{source_key[:16]}"):
                    render_calculated_profile()
            with main_charts[1]:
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
                st.pyplot(calculated.fig_qwvh.fig, use_container_width=True)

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
            st.info("Задайте параметры в боковой панели и нажмите «Рассчитать».")
            with st.container(border=True, key=f"overview_profile_{source_key[:16]}"):
                st.markdown("#### Поперечный профиль")
                render_source_preview("overview")

if charts_tab.open:
    with charts_tab:
        with st.container(key=f"selected_profile_charts_{source_key[:16]}"):
            if has_selected_calculation:
                chart_rows = [st.columns(2), st.columns(2)]
                for col, graph, title in [
                    (chart_rows[0][0], calculated.fig_profile, "Поперечный профиль"),
                    (chart_rows[0][1], calculated.fig_qh, "Гидравлическая кривая Q(H)"),
                    (chart_rows[1][0], calculated.fig_qv, "Расход и скорость Q(V)"),
                    (chart_rows[1][1], calculated.fig_qwvh, "Расход, площадь и скорость от уровня"),
                ]:
                    with col:
                        with st.container(border=True):
                            st.markdown(f"#### {title}")
                            if graph is calculated.fig_profile:
                                render_calculated_profile()
                            else:
                                st.pyplot(graph.fig, use_container_width=True)
            else:
                st.info("Расчётные графики появятся после расчёта профиля.")
                with st.container(border=True):
                    st.markdown(f"#### Поперечный профиль выбранного створа: {profile_name}")
                    render_source_preview("charts")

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

            st.dataframe(calculated.levels_result, column_config=formats(calculated.levels_result), use_container_width=True, hide_index=True)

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
            st.dataframe(sector_results, column_config=formats(calculated.sectors_result, sector_results.columns), use_container_width=True, hide_index=True)

            with st.expander("Полная таблица расчёта по уровням", expanded=False):
                full_table = calculated.hydraulic_table.reset_index()
                st.dataframe(full_table, column_config=formats(full_table), use_container_width=True, hide_index=True)
        else:
            st.info("Таблицы результатов появятся после расчёта профиля.")
