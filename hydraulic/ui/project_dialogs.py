"""Настройки проекта и их модальное окно."""

import streamlit as st

from hydraulic.ui.project_ui import (
    effective_settings,
    render_profile_selector,
    render_project_imports,
    use_project_settings,
)
from hydraulic.ui.settings_ui import render_settings_form


def _close_dialog() -> None:
    st.session_state.pop("project_dialog", None)
    st.rerun()


@st.dialog("Настройки проекта", width="large", dismissible=False)
def _project_settings() -> None:
    render_project_settings(modal=True)
    if st.button("Закрыть", key="project_settings_close"):
        _close_dialog()


def _rename_project(key: str) -> None:
    state = st.session_state
    name = state[key].strip()
    if name:
        state["project_name"] = name
        other_key = "project_page_name_input" if key == "project_name_input" else "project_name_input"
        state.pop(other_key, None)


def render_project_settings(*, modal: bool) -> None:
    state = st.session_state
    prefix = "project_" if modal else "project_page_"
    name_key = f"{prefix}name_input"
    config_prefix = f"{prefix}cfg_"
    project_tab, calculation_tab = st.tabs(["Проект", "Настройки расчёта и оформления"])
    with project_tab:
        name = st.text_input(
            "Название проекта", value=state["project_name"],
            key=name_key, on_change=_rename_project, args=(name_key,),
        ).strip()
        if not name:
            st.error("Введите название проекта.")

        if render_project_imports(key_prefix="" if modal else prefix):
            st.rerun()
        st.caption(f"Створов в проекте: {len(state['project_profiles'])}")
        render_profile_selector(f"{prefix}profile_select", refresh_page=modal)

    with calculation_tab, use_project_settings(effective_settings()):
        if render_settings_form(key_prefix=config_prefix):
            for key in tuple(state):
                if not key.startswith(config_prefix) and key.startswith(("cfg_", "project_cfg_", "project_page_cfg_")):
                    del state[key]
            st.toast("Настройки сохранены.")
            st.rerun()


def render_project_dialog() -> None:
    if st.session_state.get("project_dialog") == "settings":
        _project_settings()
