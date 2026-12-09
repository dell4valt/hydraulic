"""Действия с проектом, запрошенные браузерным меню."""

from copy import deepcopy

import streamlit as st
from pathvalidate import sanitize_filename

from hydraulic.project import DEFAULT_SETTINGS, Project, dump_project, load_project
from hydraulic.ui.project_menu import render_file_menu
from hydraulic.ui.project_ui import effective_settings, replace_project, use_project_settings


def _create_project() -> None:
    replace_project(Project("Новый проект", deepcopy(DEFAULT_SETTINGS), {}))
    st.session_state.pop("project_dialog", None)
    st.toast("Проект создан.")
    st.switch_page("hydraulic/ui/app_pages/project.py")


def _receive_menu_request() -> None:
    st.session_state["project_menu_request"] = st.session_state["project_menu"].get("request")


def process_project_menu() -> dict | None:
    state = st.session_state
    request = state.pop("project_menu_request", None)
    if not isinstance(request, dict):
        return None

    action = request.get("action")
    if action == "create":
        _create_project()
    elif action == "settings":
        state["project_dialog"] = "settings"
    elif action == "open" and isinstance(request.get("text"), str):
        try:
            with use_project_settings(DEFAULT_SETTINGS):
                project = load_project(request["text"].encode("utf-8"))
        except (ValueError, UnicodeError) as exc:
            st.error(str(exc))
        else:
            replace_project(project)
            state.pop("project_dialog", None)
            st.toast("Проект открыт.")
    elif action == "save" and isinstance(request.get("id"), str):
        profiles = state["project_profiles"]
        longitudinal = state.get("longitudinal_state", {})
        selected = longitudinal.get("profiles")
        project = Project(
            state["project_name"], effective_settings(), profiles, state["active_profile_id"],
            longitudinal_profiles=None if selected is None else [key for key in selected if key in profiles],
            longitudinal_levels=longitudinal.get("levels"),
            deformations={
                key: values for key, values in state.get("project_deformations", {}).items()
                if key in profiles and values
            } or None,
            longitudinal_slopes={
                key: slope for key, slope in longitudinal.get("slopes", {}).items() if key in profiles
            },
            longitudinal_stations={
                key: distance for key, distance in longitudinal.get("stations", {}).items() if key in profiles
            },
        )
        return {"id": request["id"], "filename": _project_filename(), "text": dump_project(project).decode("utf-8")}
    elif action == "error" and isinstance(request.get("message"), str):
        st.error(request["message"])
    return None


def _project_filename() -> str:
    return f"{sanitize_filename(st.session_state['project_name']) or 'project'}.hydraulic.json"


def render_project_menu(export: dict | None) -> None:
    upload_limit = (st.get_option("server.maxUploadSize") * 4 + 2) // 3 + 1
    message_limit = st.get_option("server.maxMessageSize") - 1
    render_file_menu({
        "filename": _project_filename(),
        "maximumSize": max(0, min(upload_limit, message_limit)) * 1024**2,
        "export": export,
    }, on_request=_receive_menu_request)
