"""Состояние проекта и его элементы управления в Streamlit."""

import hashlib
import json
from functools import partial
from contextlib import contextmanager
from copy import deepcopy
from threading import RLock
from uuid import uuid4

import streamlit as st

from hydraulic import config
from hydraulic.profile_data import read_excel_profiles, validate_profile_data
from hydraulic.project import DEFAULT_SETTINGS, LONGITUDINAL_DRAWING_SETTINGS, Project


CALC_LABELS = ["Вода", "Водокаменный селевой поток", "Грязекаменный селевой поток"]
SIDEBAR_SETTINGS = {
    "sidebar_calc_type": "CALC_TYPE",
    "sidebar_shezi_type": "SHEZI_TYPE",
    "sidebar_overflow": "OVERFLOW",
    "sidebar_use_depth": "USE_H_INSTEAD_R",
    "sidebar_smooth_curve": "HYDRAULIC_CURVE_SMOOTHED",
    "sidebar_smoothing_tolerance": "HYDRAULIC_CURVE_SMOOTHING_TOLERANCE",
    "sidebar_smoothing_points": "HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL",
    "sidebar_smoothing_preserve": "HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS",
    "sidebar_smoothing_window": "HYDRAULIC_CURVE_SMOOTHING_WINDOW",
    "sidebar_smoothing_strength": "HYDRAULIC_CURVE_SMOOTHING_STRENGTH",
}
_CONFIG_LOCK = RLock()
_CALCULATION_STATE_KEYS = (
    "calculation_results_by_source", "calculation_charts", "settings_parameters_changed", "longitudinal_state",
    "automatic_recalculation_enabled", "automatic_recalculation_requested", "automatic_recalculation_failed_key",
    "observed_calculation_parameters", "calculation_recalc_pending_since", "calculation_recalc_toast_shown",
    "all_profiles_report", "all_profiles_report_name", "all_profiles_calculation_key",
)


def calculation_signature(data) -> str:
    return hashlib.sha256(json.dumps(data, ensure_ascii=False, sort_keys=True).encode()).hexdigest()


def profile_calculation_signature(data, settings: dict) -> str:
    profile_settings = {name: value for name, value in settings.items() if name not in (*LONGITUDINAL_DRAWING_SETTINGS, "EXPORT_SHEET_FORMAT", "EXPORT_LONGITUDINAL_SHEET_FORMAT", "EXPORT_FIRST_FORM", "EXPORT_NEXT_FORM")}
    return calculation_signature([data, profile_settings])


def sync_sidebar_settings(settings: dict, *, replace: bool = False) -> None:
    for key, name in SIDEBAR_SETTINGS.items():
        if replace or key not in st.session_state:
            value = settings[name]
            st.session_state[key] = CALC_LABELS[value - 1] if name == "CALC_TYPE" else value


def effective_settings() -> dict:
    settings = st.session_state.get("project_settings", DEFAULT_SETTINGS).copy()
    settings.setdefault("EXPORT_LONGITUDINAL_SHEET_FORMAT", settings["EXPORT_SHEET_FORMAT"])
    for key, name in SIDEBAR_SETTINGS.items():
        if key in st.session_state:
            value = st.session_state[key]
            settings[name] = CALC_LABELS.index(value) + 1 if name == "CALC_TYPE" else value
    return settings


def save_applied_settings() -> None:
    settings = {name: deepcopy(getattr(config, name)) for name in DEFAULT_SETTINGS}
    st.session_state["project_settings"] = settings
    sync_sidebar_settings(settings, replace=True)


@contextmanager
def use_project_settings(settings: dict):
    """Изолирует настройки сессии при вызовах библиотеки с общей конфигурацией."""
    with _CONFIG_LOCK:
        names = (*settings, "TEMP_DIR_NAME")
        original = {name: getattr(config, name) for name in names}
        try:
            for name, value in deepcopy(settings).items():
                setattr(config, name, value)
            yield
        finally:
            for name, value in original.items():
                setattr(config, name, value)


def initialize_project_state() -> None:
    state = st.session_state
    state.setdefault("project_name", "Новый проект")
    state.setdefault("project_profiles", {})
    state.setdefault("active_profile_id", None)


def mark_profiles_changed():
    st.session_state["profile_project_changed"] = True
    st.session_state.pop("profile_export_id", None)


def add_project_profiles(profiles: list[dict]) -> None:
    state = st.session_state
    added = {uuid4().hex: data for data in profiles}
    state["project_profiles"].update(added)
    state["active_profile_id"] = next(iter(added))
    mark_profiles_changed()


def delete_project_profile(profile_id: str) -> None:
    state = st.session_state
    profiles = state["project_profiles"]
    index = list(profiles).index(profile_id)
    del profiles[profile_id]
    if state["active_profile_id"] == profile_id:
        remaining = list(profiles)
        state["active_profile_id"] = remaining[min(index, len(remaining) - 1)] if remaining else None
    state.get("project_deformations", {}).pop(profile_id, None)
    state.get("calculation_results_by_source", {}).pop(profile_id, None)
    longitudinal = state.get("longitudinal_state", {})
    for field in ("stations", "slopes"):
        longitudinal.get(field, {}).pop(profile_id, None)
    if profile_id in longitudinal.get("profiles", []):
        longitudinal["profiles"].remove(profile_id)
    longitudinal.get("results", {}).pop(profile_id, None)
    for field in ("all_profiles_report", "all_profiles_report_name", "all_profiles_calculation_key"):
        state.pop(field, None)
    mark_profiles_changed()


def _activate_profile(profile_id):
    st.session_state["active_profile_id"] = profile_id
    st.session_state.pop("new_profile_draft", None)
    st.rerun()


def _request_profile(profile_id, guard_edits, refresh_page):
    state = st.session_state
    if guard_edits:
        state["profile_leave_action"] = partial(_activate_profile, profile_id)
    else:
        state["active_profile_id"] = profile_id
        if refresh_page:
            state["refresh_profile_page"] = True


def render_profile_selector(key="profile_select", *, refresh_page=False, guard_edits=False):
    state = st.session_state
    profiles = state["project_profiles"]
    if not profiles:
        return
    ids = list(profiles)
    labels = {item: f"{i}. {profiles[item]['title']}" for i, item in enumerate(ids, 1)}
    draft = guard_edits and state.get("new_profile_draft")
    active = None if draft else state["active_profile_id"]
    state[key] = active

    def select():
        _request_profile(state[key], guard_edits, refresh_page)

    sidebar = key == "profile_select"
    row = st.container(horizontal=True, gap="xsmall", key=f"profile_switch_{key}" if not sidebar else "profile_switch")
    index = ids.index(active) if active in ids else len(ids)

    def arrow(offset, label, help_text, shortcut):
        target = index + offset
        enabled = 0 <= target < len(ids)
        row.button(label, key=f"{key}_{offset}", help=help_text, disabled=not enabled, shortcut=shortcut,
                   on_click=_request_profile, args=(ids[target] if enabled else None, guard_edits, refresh_page))

    if sidebar:
        arrow(-1, "‹", "Предыдущий створ", "Left")
    row.selectbox("Створ", ids, format_func=labels.__getitem__, index=None, required=True, placeholder="Новый створ",
                  key=key, on_change=select, label_visibility="collapsed" if sidebar else "visible")
    if sidebar:
        arrow(1, "›", "Следующий створ", "Right")
    if refresh_page and state.pop("refresh_profile_page", False):
        st.rerun()


def replace_project(project: Project) -> None:
    state = st.session_state
    for key in tuple(state):
        if (
            key.startswith(("cfg_", "project_cfg_", "project_page_", "profile_json_", "deformations_"))
            or key == "project_name_input"
            or key in _CALCULATION_STATE_KEYS
        ):
            del state[key]
    state.pop("new_profile_draft", None)
    state.pop("project_dialog", None)
    state.pop("project_profile_removals", None)
    state.pop("project_profile_list_order", None)
    state.pop("profile_project_changed", None)
    state.pop("project_name_changed", None)
    state.pop("profile_copy", None)
    state.pop("profile_export_id", None)
    state["project_settings"] = project.settings
    sync_sidebar_settings(project.settings, replace=True)
    state["project_name"] = project.name
    state["project_profiles"] = project.profiles
    state.pop("export_profile_choices", None)
    state["project_export_options"] = deepcopy(project.export_options)
    state["project_deformations"] = deepcopy(project.deformations) if project.deformations is not None else {}
    state["active_profile_id"] = project.selected_profile
    longitudinal = {
        "stations": project.longitudinal_stations.copy(),
        "slopes": project.longitudinal_slopes.copy(),
        "results": {},
    }
    if project.longitudinal_profiles is not None:
        longitudinal["profiles"] = project.longitudinal_profiles.copy()
    if project.longitudinal_levels is not None:
        longitudinal["levels"] = project.longitudinal_levels.copy()
    state["longitudinal_state"] = longitudinal
    state["project_generation"] = state.get("project_generation", 0) + 1


def render_project_imports(*, key_prefix: str = "") -> bool:
    state = st.session_state
    generation = state.get("project_generation", 0)
    imported = False
    st.subheader("Импорт исходных данных")
    excel, json_files = st.columns(2)
    with excel:
        workbook = st.file_uploader(
            "Книга Excel со створами", type=["xlsx", "xlsm"], key=f"{key_prefix}excel_import_{generation}",
        )
        if st.button("Добавить створы из Excel", disabled=workbook is None, key=f"{key_prefix}import_excel_submit"):
            try:
                with use_project_settings(DEFAULT_SETTINGS):
                    profiles = [data for _, data in read_excel_profiles(workbook.getvalue())]
            except Exception as exc:
                st.error(f"Не удалось импортировать створы: {exc}")
            else:
                add_project_profiles(profiles)
                state.pop("new_profile_draft", None)
                st.toast(f"Добавлено створов: {len(profiles)}.")
                imported = True

    with json_files:
        uploads = st.file_uploader(
            "JSON-файлы створов", type=["json"], accept_multiple_files=True,
            key=f"{key_prefix}profile_json_upload_{generation}",
        )
        if st.button("Добавить створы из JSON", disabled=not uploads, key=f"{key_prefix}import_json_submit"):
            profiles = []
            for upload in uploads:
                try:
                    profiles.append(validate_profile_data(json.loads(upload.getvalue())))
                except (ValueError, RecursionError) as exc:
                    st.error(f"Не удалось импортировать «{upload.name}»: {exc}")
                    break
            else:
                add_project_profiles(profiles)
                state.pop("new_profile_draft", None)
                st.toast(f"Добавлено створов: {len(profiles)}.")
                imported = True
    return imported
