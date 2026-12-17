"""Страница настроек расчёта и оформления."""

from contextlib import nullcontext

import streamlit as st

from hydraulic.project import DEFAULT_SETTINGS
from hydraulic.ui.map_settings import render_map_settings
from hydraulic.ui.page_layout import page_heading
from hydraulic.project_settings import use_project_settings
from hydraulic.ui.settings_ui import SETTINGS_CATEGORIES, render_settings_form


_DRAFT_KEY = "cfg_settings_draft"
_REVISION_KEY = "cfg_settings_revision"


def close_reset():
    st.session_state.pop("confirm_settings_reset", None)


@st.dialog("Восстановить настройки по умолчанию?", on_dismiss=close_reset)
def confirm_reset():
    st.write("Значения по умолчанию подставятся во всех категориях. Чтобы применить их к проекту, сохраните настройки.")
    controls = st.container(horizontal=True)
    if controls.button("Отмена"):
        close_reset()
        st.rerun()
    if controls.button("Восстановить", type="primary"):
        close_reset()
        revision = st.session_state.get(_REVISION_KEY, 0) + 1
        for key in tuple(st.session_state):
            if key.startswith("cfg_"):
                del st.session_state[key]
        st.session_state[_REVISION_KEY] = revision
        st.session_state["cfg_restore_defaults"] = True
        st.rerun()


actions = page_heading("Настройки")
with st.sidebar:
    st.divider()
    categories = {**SETTINGS_CATEGORIES, "map": "Карта"}
    category = st.segmented_control(
        "Категории настроек", list(categories),
        default="calculation", required=True, width="stretch",
        format_func=categories.__getitem__, key="settings_category",
        label_visibility="collapsed",
    )
    if category != "map":
        st.divider()
        if st.button("Восстановить по умолчанию", icon=":material/restart_alt:", width="stretch"):
            st.session_state["confirm_settings_reset"] = True
if category == "map":
    render_map_settings()
    st.stop()

if st.session_state.get("confirm_settings_reset"):
    confirm_reset()

saved_settings = st.session_state["project_settings"]
for key, value in st.session_state.get(_DRAFT_KEY, {}).items():
    if key not in st.session_state:
        st.session_state[key] = value
restore_context = use_project_settings(DEFAULT_SETTINGS) if st.session_state.get("cfg_restore_defaults") else nullcontext()
revision = st.session_state.get(_REVISION_KEY, 0)
prefix = f"cfg_reset_{revision}_" if revision else "cfg_"
with restore_context:
    saved = render_settings_form(key_prefix=prefix, category=category, actions=actions, saved_settings=saved_settings)

if saved:
    for key in tuple(st.session_state):
        if key.startswith("cfg_") and key != _REVISION_KEY:
            del st.session_state[key]
    st.toast("Настройки сохранены в проекте.")
    st.rerun()

st.session_state[_DRAFT_KEY] = {
    key: value for key, value in st.session_state.items()
    if key.startswith("cfg_") and key != _DRAFT_KEY
}
