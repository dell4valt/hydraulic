"""Точка входа и навигация многостраничного Streamlit-приложения."""

from base64 import b64encode
from functools import partial
from html import escape
from pathlib import Path

import streamlit as st

from hydraulic.ui.page_layout import page_toolbar, render_layout_style
from hydraulic.ui.project_dialogs import render_project_dialog
from hydraulic.ui.project_files import process_project_menu, render_project_menu
from hydraulic.project_settings import use_project_settings
from hydraulic.ui.project_ui import (
    effective_settings,
    initialize_project_state,
    render_profile_selector,
)


_ICON = Path(__file__).with_name("brand") / "icon.svg"
_ICON_URL = "data:image/svg+xml;base64," + b64encode(_ICON.read_bytes()).decode("ascii")


_PAGE_MENU_STYLE = """
<style>
.st-key-page_menu button[data-testid="stBaseButton-tertiary"] {
    min-height: 0;
    padding: 0.25rem 0.4rem;
    gap: 0.45rem;
    border: 0;
    border-radius: var(--st-button-radius, 0.4rem);
    color: var(--st-text-color, inherit);
    font-weight: normal;
    text-decoration: none;
    white-space: nowrap;
}
.st-key-page_menu button[data-testid="stBaseButton-tertiary"],
.st-key-page_menu button[data-testid="stBaseButton-tertiary"] p {
    font-size: 0.875rem;
    line-height: 1.5;
}
.st-key-page_menu button[data-testid="stBaseButton-tertiary"] [data-testid="stIconMaterial"] {
    font-size: 1rem;
}
.st-key-page_menu button[data-testid="stBaseButton-tertiary"]:is(:enabled:hover, :disabled) {
    color: inherit;
    background: color-mix(in srgb, currentColor 8%, transparent);
}
.st-key-page_menu button[data-testid="stBaseButton-tertiary"]:disabled {
    box-shadow: none;
    opacity: 1;
    cursor: default;
}
</style>
"""


def run() -> None:
    pages_directory = Path(__file__).with_name("app_pages")
    st.set_page_config(page_title="Hydraulic", page_icon=_ICON, layout="wide", initial_sidebar_state="expanded")
    render_layout_style()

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
        title="Створ",
        icon=":material/terrain:",
    )

    longitudinal_page = st.Page(
        pages_directory / "longitudinal.py",
        title="Продольный профиль",
        icon=":material/show_chart:",
    )
    project_page = st.Page(
        pages_directory / "project.py",
        title="Проект",
        visibility="hidden",
    )
    deformations_page = st.Page(
        pages_directory / "deformations.py",
        title="Деформации",
        icon=":material/landslide:",
    )
    export_page = st.Page(
        pages_directory / "export.py", title="Экспорт", icon=":material/file_download:",
    )
    menu_pages = [profiles_page, calculation_page, deformations_page, longitudinal_page, export_page, settings_page]
    pages = [*menu_pages, project_page]
    page = st.navigation(pages, position="hidden")

    initialize_project_state()
    from hydraulic.project import shared_export_options

    state = st.session_state
    state["project_export_options"] = shared_export_options(
        state.get("project_export_options", {}), state.get("active_profile_id")
    )
    editing_profiles = page.url_path == profiles_page.url_path or (
        page.url_path == calculation_page.url_path and bool(state["project_profiles"])
    )
    if not editing_profiles:
        st.session_state.pop("profile_leave_action", None)
    st.html(_PAGE_MENU_STYLE)
    project_export = process_project_menu(guard_edits=editing_profiles)
    header = st.container(key="workspace_header", gap="xsmall")
    with header.container(key="page_menu", horizontal=True, vertical_alignment="center", gap="xsmall"):
        render_project_menu(project_export)
        for destination in menu_pages:
            active = page.url_path == destination.url_path
            if st.button(
                destination.title, icon=destination.icon, type="tertiary", disabled=active,
                key=f"page_menu_{destination.url_path or 'home'}",
            ):
                if editing_profiles:
                    st.session_state["profile_leave_action"] = partial(st.switch_page, destination)
                else:
                    st.switch_page(destination)

    settings = effective_settings()
    st.session_state["project_settings"] = settings
    render_project_dialog()

    with st.sidebar, st.container(key="project_context", gap="xsmall"):
        with st.container(key="brand", horizontal=True, vertical_alignment="center", gap="xsmall"):
            st.html(f'<img src="{_ICON_URL}" width="28" height="28" alt="">', width="content")
            st.markdown("Hydraulic", width="content")
        with st.container(key="project_name_row", horizontal=True, vertical_alignment="center", gap="xsmall"):
            st.text(st.session_state["project_name"])
            if st.session_state.get("project_name_changed") or st.session_state.get("profile_project_changed"):
                message = "Проект изменён · Сохраните проект в файл"
                st.html(
                    '<span class="hydraulic-project-warning" role="img" tabindex="0" '
                    'aria-describedby="hydraulic-project-warning-text" aria-label="Изменения проекта">'
                    '<span aria-hidden="true">warning</span></span>'
                    f'<span id="hydraulic-project-warning-text" role="tooltip">{escape(message)}</span>',
                    width="content",
                )
        if page.url_path in (profiles_page.url_path, calculation_page.url_path, deformations_page.url_path):
            if st.session_state["project_profiles"]:
                render_profile_selector(guard_edits=editing_profiles)
    with use_project_settings(settings), page_toolbar(header):
        page.run()
