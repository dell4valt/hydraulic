"""Streamlit-интерфейс для расчётного пакета hydraulic."""

from __future__ import annotations

import io
import hashlib
import tempfile
import time
from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from openpyxl import load_workbook

import hydraulic.config as config
from hydraulic import profile
from hydraulic.graph import GraphFH, GraphProfile, GraphQF, GraphQH, GraphQHV, GraphQV, GraphQWVH, GraphVH
from hydraulic.report import generate_morfostvor_report


PARAMETER_WIDGET_KEYS = (
    "sidebar_calc_type",
    "sidebar_shezi_type",
    "sidebar_overflow",
    "sidebar_use_depth",
    "sidebar_smooth_curve",
    "sidebar_smoothing_tolerance",
    "sidebar_smoothing_points",
    "sidebar_smoothing_preserve",
    "sidebar_smoothing_window",
    "sidebar_smoothing_strength",
)


def parameter_signature() -> tuple[object, ...]:
    """Возвращает значения параметров, которые могут запустить новый расчёт."""
    return tuple(st.session_state.get(key) for key in PARAMETER_WIDGET_KEYS)


@st.cache_data(show_spinner=False)
def read_sheet_names(file_bytes: bytes) -> list[str]:
    workbook = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    try:
        return workbook.sheetnames
    finally:
        workbook.close()


@st.cache_data(show_spinner=False)
def read_sheet_preview(file_bytes: bytes, sheet_name: str) -> pd.DataFrame:
    return pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, header=None, engine="openpyxl")


def render_profile(data: pd.DataFrame) -> None:
    """Рисует координаты сечения, которые расчётное ядро читает из A:B начиная со 2 строки."""
    if data.shape[1] < 2:
        st.info("На листе не найдены две первые колонки координат профиля.")
        return

    points = data.iloc[1:, :2].copy()
    points.columns = ["Пикетаж", "Отметка"]
    points["Пикетаж"] = pd.to_numeric(points["Пикетаж"], errors="coerce")
    points["Отметка"] = pd.to_numeric(points["Отметка"], errors="coerce")
    points = points.dropna()
    if len(points) < 2:
        st.info("Не удалось определить точки профиля в колонках A и B.")
        return

    fig, ax = plt.subplots(figsize=(10, 4.2))
    ax.fill_between(points["Пикетаж"], points["Отметка"], points["Отметка"].min(), color="#b9e5f5", alpha=0.55)
    ax.plot(points["Пикетаж"], points["Отметка"], color="#126782", linewidth=2)
    ax.scatter(points["Пикетаж"], points["Отметка"], color="#126782", s=15, zorder=3)
    ax.set_xlabel("Пикетаж, м")
    ax.set_ylabel("Отметка, м")
    ax.grid(True, color="#dce5e9", linewidth=0.7)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    st.pyplot(fig, use_container_width=True)
    plt.close(fig)


def rebuild_saved_graphs(calculated) -> None:
    """Восстанавливает фигуры кэшированных расчётов после перехода на независимые графики."""
    calculated.fig_profile = GraphProfile(calculated)
    calculated.fig_qh = GraphQH(calculated)
    calculated.fig_qhv = GraphQHV(calculated)
    calculated.fig_qv = GraphQV(calculated)
    calculated.fig_vh = GraphVH(calculated)
    calculated.fig_qf = GraphQF(calculated)
    calculated.fig_fh = GraphFH(calculated)
    calculated.fig_qwvh = GraphQWVH(calculated)

    profile_graph = calculated.fig_profile
    if config.PROFILE_WET_PERIMETER:
        profile_graph.draw_wet_perimeter()
    if calculated.top_limit:
        profile_graph.draw_top_limit(calculated.top_limit, text=calculated.top_limit_description)
    if calculated.erosion_limit and len(calculated.erosion_limit_coord) == 2:
        profile_graph.draw_erosion_limit(
            calculated.erosion_limit,
            calculated.erosion_limit_coord[0],
            calculated.erosion_limit_coord[1],
        )
    elif calculated.erosion_limit and len(calculated.erosion_limit_coord) == 4:
        profile_graph.draw_erosion_limit(
            calculated.erosion_limit,
            calculated.erosion_limit_coord[0],
            calculated.erosion_limit_coord[1],
            calculated.erosion_limit_coord[2],
            calculated.erosion_limit_coord[3],
        )
    elif calculated.erosion_limit:
        profile_graph.draw_erosion_limit(calculated.erosion_limit)

    profile_graph.draw_levels_on_profile(calculated.levels_result, calculated.waterline)
    profile_graph._update_limit()
    if calculated.waterline and not isinstance(calculated.waterline, str):
        profile_graph.draw_waterline(round(calculated.waterline, 2), color="blue", linestyle="-")


sidebar_defaults = {
    "sidebar_calc_type": {1: "Вода", 2: "Водокаменный селевой поток", 3: "Грязекаменный селевой поток"}.get(
        config.CALC_TYPE, "Вода"
    ),
    "sidebar_shezi_type": config.SHEZI_TYPE,
    "sidebar_overflow": config.OVERFLOW,
    "sidebar_use_depth": config.USE_H_INSTEAD_R,
    "sidebar_smooth_curve": config.HYDRAULIC_CURVE_SMOOTHED,
    "sidebar_smoothing_tolerance": float(config.HYDRAULIC_CURVE_SMOOTHING_TOLERANCE),
    "sidebar_smoothing_points": int(config.HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL),
    "sidebar_smoothing_preserve": int(config.HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS),
    "sidebar_smoothing_window": int(config.HYDRAULIC_CURVE_SMOOTHING_WINDOW),
    "sidebar_smoothing_strength": float(config.HYDRAULIC_CURVE_SMOOTHING_STRENGTH),
}
for setting_name, default_value in sidebar_defaults.items():
    st.session_state.setdefault(setting_name, default_value)


file_bytes = st.session_state.get("uploaded_workbook_bytes")
uploaded_name = st.session_state.get("uploaded_workbook_name")
if file_bytes is None or uploaded_name is None:
    st.info("Загрузите Excel-файл через боковую панель, чтобы просмотреть поперечный профиль и настроить расчёт.")
    st.stop()

try:
    sheet_names = read_sheet_names(file_bytes)
except Exception as exc:
    st.error(f"Не удалось открыть Excel-файл: {exc}")
    st.stop()

if not sheet_names:
    st.error("В книге нет листов для расчёта.")
    st.stop()

with st.sidebar:
    st.header("Расчёт")
    previous_sheet = st.session_state.get("selected_sheet_name")
    sheet_index = sheet_names.index(previous_sheet) if previous_sheet in sheet_names else 0
    sheet_name = st.selectbox(
        "Расчётный створ",
        sheet_names,
        index=sheet_index,
        key="calculation_sheet_select",
    )
    st.session_state["selected_sheet_name"] = sheet_name
    calc_type_label = st.selectbox(
        "Тип расчёта",
        ["Вода", "Водокаменный селевой поток", "Грязекаменный селевой поток"],
        key="sidebar_calc_type",
        on_change="ignore",
    )
    shezi_type = st.selectbox(
        "Формула коэффициента Шези",
        config.SHEZI_TYPE_DEFAULTS,
        key="sidebar_shezi_type",
        on_change="ignore",
    )
    overflow = st.checkbox(
        "Расчёт с переливом через бровку",
        key="sidebar_overflow",
        on_change="ignore",
    )
    use_depth = st.checkbox(
        "Использовать среднюю глубину вместо гидравлического радиуса",
        key="sidebar_use_depth",
        on_change="ignore",
    )
    smooth_curve = st.checkbox(
        "Сглаживать расчётные кривые",
        key="sidebar_smooth_curve",
        on_change="ignore",
    )
    with st.expander("Параметры сглаживания", expanded=False):
        smoothing_tolerance = st.slider(
            "Порог обнаружения скачка",
            min_value=0.00,
            max_value=0.08,
            step=0.001,
            format="%0.3f",
            help="Минимальное отклонение от локального тренда как доля диапазона кривой.",
            key="sidebar_smoothing_tolerance",
            on_change="ignore",
        )
        smoothing_points = st.slider(
            "Точек отрисовки на интервал",
            min_value=1,
            max_value=20,
            key="sidebar_smoothing_points",
            on_change="ignore",
        )
        smoothing_preserve = st.slider(
            "Закрепить начальные точки",
            min_value=0,
            max_value=10,
            key="sidebar_smoothing_preserve",
            on_change="ignore",
        )
        smoothing_window = st.slider(
            "Ширина окна вокруг скачка",
            min_value=0,
            max_value=10,
            key="sidebar_smoothing_window",
            on_change="ignore",
        )
        smoothing_strength = st.slider(
            "Сила сглаживания",
            min_value=0.0,
            max_value=1.0,
            step=0.05,
            key="sidebar_smoothing_strength",
            on_change="ignore",
        )

calc_type = ["Вода", "Водокаменный селевой поток", "Грязекаменный селевой поток"].index(calc_type_label) + 1
calculation_key = hashlib.sha256(
    file_bytes
    + (
        f"{sheet_name}|{calc_type}|{shezi_type}|{overflow}|{use_depth}|{smooth_curve}|"
        f"{smoothing_tolerance}|{smoothing_points}|{smoothing_preserve}|"
        f"{smoothing_window}|{smoothing_strength}|{config.PRC_CALCS_AFTER_MAX_Q}|"
        f"{config.PROFILE_LEVELS_TABLE}|{config.PROFILE_LEVELS_TABLE_LINES}|{config.PROFILE_WATER_LEVEL_NOTE}|"
        f"{config.PROFILE_LEVELS_TITLE}|{config.PROFILE_SECTOR_LABEL}|{config.PROFILE_SECTOR_FILL}|"
        f"{config.PROFILE_SECTOR_BOTTOM_LINE}|{config.PROFILE_WATER_FILL}|{config.PROFILE_WET_PERIMETER}|"
        f"{config.PROFILE_WET_PERIMETER_NUM}|{config.PROFILE_EROSION_LIMIT}|{config.PROFILE_EROSION_LIMIT_FULL}|"
        f"{config.PROFILE_SIMPLIFY_POINTS}|{config.PROFILE_TOP_LIMIT}|{config.HYDRAULIC_CURVE}|"
        f"{config.HYDRAULIC_CURVE_RAW_POINTS_ALPHA}|{config.HYDRAULIC_CURVE_LEVELS}|"
        f"{config.HYDRAULIC_AND_SPEED_CURVE}|{config.SPEED_CURVE}|{config.SPEED_CURVE_LEVELS}|"
        f"{config.SPEED_VH_CURVE}|{config.AREA_CURVE}|{config.AREA_FH_CURVE}|{config.QWVH_CURVE}|"
        f"{config.CURVE_HIDE_GRID}|{config.GRAPHICS_TITLES}|{config.GRAPHICS_TITLES_TEXT}|"
        f"{config.DOC_TABLE_SHORT}|"
        f"{config.SITUATION_COLORS}|{config.REWRITE_DOC_FILE}|"
        f"{config.ALTITUDE_SYSTEM}|{config.COLOR}|{config.FONT_SIZE}|{config.LINE_WIDTH}|"
        f"{config.TRANSPARENCY}|{config.PADDING}|{config.STRING}"
    ).encode()
).hexdigest()
# Последний расчёт сохраняем, чтобы показать его как устаревший до пересчёта.
source_key = hashlib.sha256(file_bytes + sheet_name.encode()).hexdigest()
results_by_source = st.session_state.setdefault("calculation_results_by_source", {})

# Переносим ранее сохранённый единичный расчёт в хранилище по створу.
legacy_source_key = st.session_state.get("calculated_source_key")
if st.session_state.get("calculated_profile") is not None and legacy_source_key:
    results_by_source.setdefault(
        legacy_source_key,
        {
            "calculated": st.session_state["calculated_profile"],
            "calculation_key": st.session_state.get("calculation_key"),
            "source_key": legacy_source_key,
            "context": st.session_state.get("calculated_context", {}),
        },
    )

# Старые экземпляры хранили общие Matplotlib-фигуры; пересоздаём их один раз,
# чтобы уже сохранённые результаты тоже стали независимыми.
if st.session_state.get("calculation_graphs_version") != 2:
    for saved_result in results_by_source.values():
        saved_calculation = saved_result.get("calculated")
        if saved_calculation is not None:
            rebuild_saved_graphs(saved_calculation)
    st.session_state["calculation_graphs_version"] = 2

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

try:
    preview = read_sheet_preview(file_bytes, sheet_name)
except Exception as exc:
    st.error(f"Не удалось прочитать лист «{sheet_name}»: {exc}")
    st.stop()
with st.sidebar:
    st.divider()
    calculate_clicked = st.button("Рассчитать текущий профиль", type="primary", use_container_width=True)
    report_clicked = st.button(
        "Создать отчёт по текущему профилю",
        use_container_width=True,
        disabled=current_result.get("calculation_key") != calculation_key,
    )
    all_profiles_clicked = st.button("Рассчитать все профили и создать отчёт", use_container_width=True)
    st.divider()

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
            with tempfile.TemporaryDirectory(prefix="hydraulic_") as temp_dir:
                input_path = Path(temp_dir) / Path(uploaded_name).name
                input_path.write_bytes(file_bytes)

                config.CALC_TYPE = calc_type
                config.SHEZI_TYPE = shezi_type
                config.OVERFLOW = overflow
                config.USE_H_INSTEAD_R = use_depth
                config.HYDRAULIC_CURVE_SMOOTHED = smooth_curve
                config.HYDRAULIC_CURVE_SMOOTHING_TOLERANCE = smoothing_tolerance
                config.HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL = smoothing_points
                config.HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS = smoothing_preserve
                config.HYDRAULIC_CURVE_SMOOTHING_WINDOW = smoothing_window
                config.HYDRAULIC_CURVE_SMOOTHING_STRENGTH = smoothing_strength
                config.SAVE_REPORT = False
                config.PROFILE_SAVE_PICTURES = False
                config.CURVE_SAVE_PICTURES = False

                calculated = profile.Morfostvor()
                calculated.read_xls(str(input_path), sheet_names.index(sheet_name))
                calculated.calculate()

            results_by_source[source_key] = {
                "calculated": calculated,
                "calculation_key": calculation_key,
                "source_key": source_key,
                "context": {
                    "workbook_name": uploaded_name,
                    "sheet_name": sheet_name,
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

if report_clicked:
    report_name = f"{Path(uploaded_name).stem}_профиль.docx"
    calculated = current_result["calculated"]
    try:
        with tempfile.TemporaryDirectory(prefix="hydraulic_report_") as temp_dir:
            output_path = Path(temp_dir) / Path(report_name).name
            generate_morfostvor_report(calculated, str(output_path))
            report_bytes = output_path.read_bytes()
        current_result["report"] = report_bytes
        current_result["report_name"] = Path(report_name).name
        current_result["report_calculation_key"] = calculation_key
    except Exception as exc:
        st.error(f"Не удалось создать отчёт: {exc}")

if current_result.get("report"):
    with st.sidebar:
        if current_result.get("report_calculation_key") != calculation_key:
            st.caption("Отчёт сформирован по предыдущим результатам расчёта.")
        st.download_button(
            "Скачать отчёт по текущему профилю",
            data=current_result["report"],
            file_name=current_result["report_name"],
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
            key=f"download_single_profile_report_{source_key[:12]}",
        )

if all_profiles_clicked:
    all_report_name = f"{Path(uploaded_name).stem}_все_профили.docx"
    start_notice = st.toast("Расчёт всех профилей запущен, пожалуйста подождите…", icon="⏳", duration="infinite")
    with st.spinner("Выполняется расчёт всех профилей и формируется общий отчёт, пожалуйста подождите…"):
        try:
            with tempfile.TemporaryDirectory(prefix="hydraulic_all_profiles_") as temp_dir:
                input_path = Path(temp_dir) / Path(uploaded_name).name
                output_path = Path(temp_dir) / all_report_name
                input_path.write_bytes(file_bytes)

                config.CALC_TYPE = calc_type
                config.SHEZI_TYPE = shezi_type
                config.OVERFLOW = overflow
                config.USE_H_INSTEAD_R = use_depth
                config.HYDRAULIC_CURVE_SMOOTHED = smooth_curve
                config.HYDRAULIC_CURVE_SMOOTHING_TOLERANCE = smoothing_tolerance
                config.HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL = smoothing_points
                config.HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS = smoothing_preserve
                config.HYDRAULIC_CURVE_SMOOTHING_WINDOW = smoothing_window
                config.HYDRAULIC_CURVE_SMOOTHING_STRENGTH = smoothing_strength
                config.SAVE_REPORT = True
                config.PROFILE_SAVE_PICTURES = False
                config.CURVE_SAVE_PICTURES = False

                profile.xls_calculate_hydraulic(str(input_path), str(output_path))
                all_report_bytes = output_path.read_bytes()

            st.session_state["all_profiles_report"] = all_report_bytes
            st.session_state["all_profiles_report_name"] = all_report_name
            st.session_state["all_profiles_calculation_key"] = calculation_key
            start_notice.toast("Расчёт всех профилей завершён. Отчёт готов.", icon="✅", duration="short")
        except Exception as exc:
            start_notice.toast(f"Не удалось рассчитать все профили: {exc}", icon="❌", duration="long")
            st.error(f"Не удалось рассчитать все профили: {exc}")

if st.session_state.get("all_profiles_report"):
    with st.sidebar:
        if st.session_state.get("all_profiles_calculation_key") != calculation_key:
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
has_selected_calculation = has_calculation and has_same_source and calculated_context.get("sheet_name") == sheet_name
if has_selected_calculation and not has_current_calculation:
    previous_workbook = calculated_context.get("workbook_name", "предыдущего файла")
    previous_sheet = calculated_context.get("sheet_name", "предыдущего створа")
    st.warning(
        "Параметры или исходные данные изменились. Ниже сохранены результаты последнего расчёта "
        f"для файла «{previous_workbook}», листа «{previous_sheet}». Пересчитайте профиль, чтобы обновить их."
    )

# Заголовок приложения
with st.container(horizontal=True, vertical_alignment="center", gap="small"):
    with st.container(horizontal=True, vertical_alignment="center", gap="small"):
        with st.container(gap=None):
            st.markdown(f"**🌊 Hydraulic**")

            if has_selected_calculation:
                st.caption(
                    f"Створ: {calculated_context.get('sheet_name', '—')}  ·  "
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
                    st.pyplot(calculated.fig_profile.fig, use_container_width=True)
            with main_charts[1]:
                with st.container(border=True):
                    # st.markdown("#### Гидравлическая кривая Q(H)")
                    # st.pyplot(calculated.fig_qh.fig, use_container_width=True)
                    st.markdown(f"#### Краткий бриф")
                    st.markdown(
                        f"Створ: **{calculated_context.get('sheet_name', '—')}**  \n "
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
                render_profile(preview)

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
                            st.pyplot(graph.fig, use_container_width=True)
            else:
                st.info("Расчётные графики появятся после расчёта профиля.")
                with st.container(border=True):
                    st.markdown(f"#### Поперечный профиль выбранного створа: {sheet_name}")
                    render_profile(preview)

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
        st.caption(f"Файл: {uploaded_name}  ·  Лист: {sheet_name}")
        with st.container(border=True):
            # st.markdown("#### Исходный профиль")
            # render_profile(preview)
            if has_selected_calculation:
                st.pyplot(calculated.fig_profile.fig, use_container_width=True)
            else:
                render_profile(preview)
        with st.expander("Предварительный просмотр листа Excel", expanded=False):
            st.dataframe(preview, use_container_width=True, hide_index=True)
