"""Страница настроек расчёта и оформления."""

import streamlit as st

from hydraulic.ui.settings_ui import render_settings_form


if render_settings_form():
    st.toast("Настройки сохранены.", icon="✅")
    st.rerun()
