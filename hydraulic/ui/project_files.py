"""Действия с проектом, запрошенные браузерным меню."""

from copy import deepcopy
from functools import partial

import streamlit as st
from pathvalidate import sanitize_filename

from hydraulic.project import DEFAULT_SETTINGS, Project, dump_project, load_project
from hydraulic.ui import notifications as notify
from hydraulic.ui.project_menu import render_file_menu
from hydraulic.project_settings import use_project_settings
from hydraulic.ui.project_ui import effective_settings, replace_project


def _create_project() -> None:
    replace_project(Project("Новый проект", deepcopy(DEFAULT_SETTINGS), {}))
    st.switch_page("hydraulic/ui/app_pages/project.py")


def _receive_menu_request() -> None:
    st.session_state["project_menu_request"] = st.session_state["project_menu"].get("request")


def _resume_project_request(request):
    st.session_state["confirmed_project_request"] = request
    st.rerun()


def _cancel_replacement():
    st.session_state.pop("pending_replacement", None)


@st.dialog("Заменить текущий проект?", on_dismiss=_cancel_replacement)
def _confirm_replacement():
    st.write("Проект изменён. Чтобы сохранить его в файл, отмените переход и выберите «Проект → Сохранить».")
    controls = st.container(horizontal=True)
    if controls.button("Отмена", key="cancel_replacement"):
        _cancel_replacement()
        st.rerun()
    if controls.button("Заменить без сохранения"):
        request = st.session_state.pop("pending_replacement")
        st.session_state["replacement_approved"] = True
        _resume_project_request(request)


def process_project_menu(*, guard_edits=False) -> dict | None:
    state = st.session_state
    request = state.pop("confirmed_project_request", None)
    if request is None:
        request = state.pop("project_menu_request", None)
        if guard_edits and isinstance(request, dict) and request.get("action") in ("create", "open", "settings"):
            state["profile_leave_action"] = partial(_resume_project_request, request)
            return None
    if "pending_replacement" in state:
        _confirm_replacement()
        return None
    if not isinstance(request, dict):
        return None

    action = request.get("action")
    if action in ("create", "open") and not state.pop("replacement_approved", False) and (
        state.get("profile_project_changed") or state.get("project_name_changed")
    ):
        state["pending_replacement"] = request
        _confirm_replacement()
        return None
    if action == "create":
        _create_project()
    elif action == "settings":
        state["project_dialog"] = True
    elif action == "open" and isinstance(request.get("text"), str):
        try:
            with notify.busy("Открывается проект…"), use_project_settings(DEFAULT_SETTINGS):
                project = load_project(request["text"].encode("utf-8"))
        except (ValueError, UnicodeError) as exc:
            detail = notify.reason(exc)
            notify.error(detail if detail.startswith("Не удалось") else f"Не удалось открыть проект. {detail}")
        else:
            replace_project(project)
            notify.success("Проект открыт")
    elif action == "save" and isinstance(request.get("id"), str):
        profiles = state["project_profiles"]
        longitudinal = state.get("longitudinal_state", {})
        selected = longitudinal.get("profiles")
        project = Project(
            state["project_name"], effective_settings(), profiles, state["active_profile_id"],
            longitudinal_profiles=None if selected is None else [key for key in selected if key in profiles],
            longitudinal_levels=longitudinal.get("levels"),
            export_options=state.get("project_export_options", {}),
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
        state["profile_export_id"] = request["id"]
        return {"id": request["id"], "filename": _project_filename(), "text": dump_project(project).decode("utf-8")}
    elif action == "exported" and request.get("id") and request["id"] == state.get("profile_export_id"):
        state.pop("profile_export_id", None)
        state.pop("profile_project_changed", None)
        state.pop("project_name_changed", None)
    elif action == "error" and isinstance(request.get("message"), str):
        notify.error(request["message"])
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
