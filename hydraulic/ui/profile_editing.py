"""Общие элементы редактирования и сохранения данных створа."""

from math import isfinite

import streamlit as st

from hydraulic.profile_data import validate_profile_data
from hydraulic.ui import notifications as notify
from hydraulic.ui.project_ui import add_project_profiles, mark_profiles_changed


def _number_or_text(value: str | None) -> float | str | None:
    if value is None:
        return None
    try:
        number = float(value.replace(",", "."))
    except ValueError:
        return value
    return number if isfinite(number) else value


def _save_profile(payload: dict, profile_id: str | None, *, reset_editor: bool = True) -> None:
    if payload["design_water_level_index"] is None:
        raise ValueError("Отметьте строку РУВВ в таблице обеспеченностей и расходов.")
    updated = validate_profile_data(payload)
    state = st.session_state
    if profile_id is None:
        add_project_profiles([updated])
        state.pop("profile_copy", None)
        state.pop("new_profile_draft", None)
    else:
        state["project_profiles"][profile_id] = updated
        mark_profiles_changed()
    if reset_editor:
        state["profile_editor_revision"] = state.get("profile_editor_revision", 0) + 1



def _cancel_profile_navigation() -> None:
    st.session_state.pop("profile_leave_action", None)


@st.dialog("Несохранённые изменения створа", on_dismiss=_cancel_profile_navigation)
def _confirm_profile_leave(action, payload: dict, profile_id: str | None) -> None:
    st.write("В створе есть несохранённые изменения. Сохраните их или продолжите без сохранения.")
    controls = st.container(horizontal=True)
    if controls.button("Отмена", key="profile_leave_cancel"):
        _cancel_profile_navigation()
        st.rerun()
    if controls.button("Сохранить", type="primary", key="profile_leave_save"):
        try:
            _save_profile(payload, profile_id)
        except ValueError as exc:
            notify.error(f"Не удалось сохранить створ. {exc}")
        else:
            _cancel_profile_navigation()
            action()
    if controls.button("Продолжить без сохранения", key="profile_leave_discard"):
        state = st.session_state
        state.pop("new_profile_draft", None)
        state.pop("profile_copy", None)
        state["profile_editor_revision"] = state.get("profile_editor_revision", 0) + 1
        _cancel_profile_navigation()
        action()
