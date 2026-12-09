"""Streamlit-интерфейс для расчётного пакета hydraulic."""

from __future__ import annotations

import tempfile
import time
from pathlib import Path

import pandas as pd
import streamlit as st
from pathvalidate import sanitize_filename

from hydraulic import config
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
from hydraulic.ui.profile_preview import render_profile_preview


def parameter_signature() -> tuple[object, ...]:
    """Возвращает значения параметров, которые могут запустить новый расчёт."""
    return tuple(st.session_state.get(key) for key in SIDEBAR_SETTINGS)


profiles = st.session_state["project_profiles"]
source_key = st.session_state["active_profile_id"]
if source_key is None:
    st.info("Создайте створ на странице «Створ» или импортируйте данные через «Проект» → «Настройки проекта».")
    st.stop()

source = profiles[source_key]
profile_name = source["title"]
points = pd.DataFrame(source["points"], columns=["Пикетаж", "Отметка"])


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
    st.header("Расчёт")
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

with st.sidebar:
    st.divider()
    calculate_clicked = st.button("Рассчитать текущий профиль", type="primary", width="stretch")

automatic_recalculation_requested = st.session_state.pop("automatic_recalculation_requested", False)
if calculate_clicked:
    st.session_state.pop("calculation_recalc_pending_since", None)
    st.session_state.pop("calculation_recalc_toast_shown", None)
if automatic_recalculation_requested:
    calculate_clicked = True

if calculate_clicked:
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
    report_clicked = st.button(
        "Создать отчёт по текущему профилю",
        width="stretch",
        disabled=current_result.get("calculation_key") != calculation_key,
    )
    all_profiles_clicked = st.button("Рассчитать все профили и создать отчёт", width="stretch")
    st.divider()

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
        if current_result.get("report_calculation_key") != report_key:
            st.caption("Отчёт сформирован по предыдущим результатам расчёта.")
        st.download_button(
            "Скачать отчёт по текущему профилю",
            data=current_result["report"],
            file_name=current_result["report_name"],
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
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
        if st.session_state.get("all_profiles_calculation_key") != all_calculation_key:
            st.caption("Отчёт сформирован по предыдущим результатам расчёта.")
        st.download_button(
            "Скачать отчёт по всем профилям",
            data=st.session_state["all_profiles_report"],
            file_name=st.session_state["all_profiles_report_name"],
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
            key="download_all_profiles_report",
        )


calculated = current_result.get("calculated")
has_calculation = calculated is not None
has_current_calculation = has_calculation and current_result.get("calculation_key") == calculation_key
has_same_source = has_calculation and current_result.get("source_key") == source_key
calculated_context = current_result.get("context", {})
has_selected_calculation = has_calculation and has_same_source
if has_selected_calculation and not has_current_calculation:
    st.warning(
        f"Параметры или исходные данные створа «{profile_name}» изменились. "
        "Пересчитайте профиль, чтобы обновить результаты."
    )


def render_calculated_profile():
    profile = calculated.fig_profile
    scour = profile_scour(
        source_key, calculated, deformations.get(source_key), profiles, longitudinal_inputs,
    ) if has_current_calculation else None
    with profile.with_scour_line(scour.line if scour else ()) as figure:
        st.pyplot(figure, use_container_width=True)


# Заголовок приложения
with st.container(horizontal=True, vertical_alignment="center", gap="small"):
    with st.container(horizontal=True, vertical_alignment="center", gap="small"):
        with st.container(gap=None):
            st.markdown(f"**🌊 Hydraulic**")

            if has_selected_calculation:
                st.caption(
                    f"Створ: {calculated_context.get('profile_name', '—')}  ·  "
                    f"Тип расчёта: {calculated_context.get('calc_type_label', '—')}  ·  "
                    f"Формула Шези: {calculated_context.get('shezi_type', '—')}"
                )
            else:
                st.caption("Расчёт поперечного профиля")

        controls = st.container(
            horizontal=True,
            horizontal_alignment="right",
            vertical_alignment="center",
            width="content",
        )

result_sections = ["Обзор", "Графики", "Таблицы", "Исходные данные"]
section_state_key = "active_calculation_section"
section_widget_key = "calculation_result_tabs"


def save_active_section() -> None:
    """Сохраняет выбранную вкладку при переходах между страницами приложения."""
    st.session_state[section_state_key] = st.session_state[section_widget_key]


if section_widget_key not in st.session_state:
    st.session_state[section_widget_key] = st.session_state.get(section_state_key, result_sections[0])

overview_tab, charts_tab, tables_tab, source_tab = st.tabs(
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
                    # st.markdown("#### Поперечный профиль")
                    render_calculated_profile()
            with main_charts[1]:
                with st.container(border=True):
                    # st.markdown("#### Гидравлическая кривая Q(H)")
                    # st.pyplot(calculated.fig_qh.fig, use_container_width=True)
                    st.markdown(f"#### Краткий бриф")
                    st.markdown(
                        f"Створ: **{calculated_context.get('profile_name', '—')}**  \n "
                        f"Тип расчёта: **{calculated_context.get('calc_type_label', '—')}**  \n "
                        f"Формула Шези: **{calculated_context.get('shezi_type', '—')}**  \n "
                        f"Расчётных участков: **{len(calculated.sectors_result) - 1}**  \n "
                        f"Расчётных обеспеченностей: **{len(levels)}**  {', '.join(f' \n - **P{p}**: *{q}* м³/с, **H{p}:** *{h}* м, **V{p}:** *{v}* м/с' for p, q, h, v in zip(levels['P'], levels['Q'], levels['H'].round(2), levels['V'].round(2)))}",
                    )

            with st.container(border=True):
                st.pyplot(calculated.fig_qwvh.fig, use_container_width=True)

            def max_value(column: str) -> float:
                values = pd.to_numeric(levels[column], errors="coerce").dropna()
                return float(values.max()) if not values.empty else float("nan")

            metric_cols = st.columns(4)
            metric_cols[0].metric("Максимальный расход", f"{max_value('Q'):,.2f} м³/с")
            metric_cols[1].metric("Наивысший уровень", f"{max_value('H'):,.2f} м")
            metric_cols[2].metric("Максимальная скорость", f"{max_value('V'):,.2f} м/с")
            metric_cols[3].metric("Расчётные уровни", f"{len(levels)}")

            st.caption(f"Расчётных участков: {len(calculated.sectors_result)}")
        else:
            st.info("Настройте расчёт слева и нажмите «Рассчитать текущий профиль», чтобы построить dashboard.")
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
            st.dataframe(calculated.levels_result, use_container_width=True, hide_index=True)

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
            st.dataframe(sector_results, use_container_width=True, hide_index=True)

            with st.expander("Полная таблица расчёта по уровням", expanded=False):
                st.dataframe(calculated.hydraulic_table.reset_index(), use_container_width=True, hide_index=True)
        else:
            st.info("Таблицы результатов появятся после расчёта профиля.")

if source_tab.open:
    with source_tab:
        st.caption(f"Створ: {profile_name}")
        with st.container(border=True):
            render_source_preview("source")
        st.markdown("#### Координаты профиля")
        st.dataframe(points, hide_index=True)
        st.markdown("#### Расчётные участки")
        st.dataframe(pd.DataFrame(source["sectors"]).rename(columns={
            "name": "Участок", "start_point": "Первая точка", "end_point": "Последняя точка",
            "roughness": "Шероховатость n", "slope": "Уклон, ‰",
        }), hide_index=True)
        st.markdown("#### Обеспеченности")
        probabilities = pd.DataFrame(
            [(str(label), flow) for label, flow in source["probability"]],
            columns=["Обеспеченность", "Расход, м³/с"],
        )
        st.dataframe(probabilities, hide_index=True)
