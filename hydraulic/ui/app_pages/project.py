"""Страница параметров проекта и импорта створов."""

import streamlit as st

from hydraulic.ui.project_dialogs import render_project_settings


st.title("Проект")
render_project_settings(modal=False)
