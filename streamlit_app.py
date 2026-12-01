"""Точка входа и навигация многостраничного Streamlit-приложения."""

import streamlit as st


st.set_page_config(page_title="Hydraulic", page_icon="🌊", layout="wide")

calculation_page = st.Page(
    "hydraulic/pages/calculation.py",
    title="Расчёт",
    icon=":material/water_drop:",
    default=True,
)
settings_page = st.Page(
    "hydraulic/pages/settings.py",
    title="Настройки",
    icon=":material/settings:",
)

page = st.navigation([calculation_page, settings_page], position="top")

# Общий загрузчик находится в точке входа, поэтому остаётся активным при смене страниц.
with st.sidebar:
    st.header("Исходные данные")
    uploaded_workbook = st.file_uploader(
        "Excel-файл",
        type=["xlsx", "xlsm"],
        help="Формат листа должен соответствовать шаблону hydraulic.",
        key="shared_workbook_upload",
    )

if uploaded_workbook is None:
    st.session_state.pop("uploaded_workbook_bytes", None)
    st.session_state.pop("uploaded_workbook_name", None)
else:
    st.session_state["uploaded_workbook_bytes"] = uploaded_workbook.getvalue()
    st.session_state["uploaded_workbook_name"] = uploaded_workbook.name

page.run()
