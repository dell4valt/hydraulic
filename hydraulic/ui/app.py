"""Точка входа и навигация многостраничного Streamlit-приложения."""

from functools import partial
from pathlib import Path

import streamlit as st

from hydraulic.ui.project_dialogs import render_project_dialog
from hydraulic.ui.project_files import process_project_menu, render_project_menu
from hydraulic.ui.project_ui import (
    effective_settings,
    initialize_project_state,
    render_profile_selector,
    use_project_settings,
)


def run() -> None:
    pages_directory = Path(__file__).with_name("app_pages")
    st.set_page_config(page_title="Hydraulic", page_icon="🌊", layout="wide", initial_sidebar_state="expanded")

    calculation_page = st.Page(
        pages_directory / "calculation.py",
        title="Расчёт",
        icon=":material/water_drop:",
        default=True,
    )
    settings_page = st.Page(
        pages_directory / "settings.py",
        title="Настройки",
        icon=":material/settings:",
    )
    profiles_page = st.Page(
        pages_directory / "profiles.py",
        title="Створы",
        icon=":material/terrain:",
    )

    project_page = st.Page(
        pages_directory / "project.py",
        title="Проект",
        visibility="hidden",
    )
    menu_pages = [calculation_page, profiles_page, settings_page]
    pages = [*menu_pages, project_page]
    page = st.navigation(pages, position="hidden")

    initialize_project_state()
    editing_profiles = page.url_path == profiles_page.url_path
    if not editing_profiles:
        st.session_state.pop("profile_leave_action", None)
    project_export = process_project_menu()
    with st.container(horizontal=True, vertical_alignment="center", gap="xxsmall"):
        render_project_menu(project_export)
        for destination in menu_pages:
            if editing_profiles and destination is not profiles_page:
                if st.button(destination.title, icon=destination.icon, type="tertiary",
                             key=f"profile_leave_for_{destination.url_path}"):
                    st.session_state["profile_leave_action"] = partial(st.switch_page, destination)
            else:
                st.page_link(destination, width="content")

    settings = effective_settings()
    st.session_state["project_settings"] = settings
    render_project_dialog()

    with st.sidebar:
        st.caption(st.session_state["project_name"])
        if st.session_state["project_profiles"]:
            render_profile_selector()
        else:
            st.caption("В проекте пока нет створов.")
    with use_project_settings(settings):
        page.run()
