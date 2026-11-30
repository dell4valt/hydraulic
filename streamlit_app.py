"""Точка входа и навигация многостраничного Streamlit-приложения."""

import streamlit as st


st.set_page_config(page_title="Hydraulic", page_icon="🌊", layout="wide")
# st.markdown(
#     """
#     <style>
#     [data-testid="stHeader"] { background: transparent; }
#     [data-testid="stHeader"] [aria-current="page"] {
#         background-color: transparent !important;
#     }
#     [data-testid="stHeader"] [aria-current="page"]:hover {
#         background-color: var(--secondary-background-color) !important;
#     }
#     .block-container { max-width: 1600px; padding-top: 1.25rem; padding-bottom: 3rem; }
#     .hydraulic-brand { font-size: 1.3rem; font-weight: 700; line-height: 1.2; margin: 0; }
#     [data-testid="stMetric"] {
#         background: #ffffff; border: 1px solid #e5e9f0; border-radius: 14px;
#         padding: 1rem 1.1rem; box-shadow: 0 2px 8px rgba(27, 39, 61, 0.035);
#     }
#     [data-testid="stMetricLabel"] { color: #64748b; font-size: 0.86rem; }
#     [data-testid="stMetricValue"] { color: #172033; font-weight: 700; }
#     [data-testid="stTabs"] [role="tablist"] { gap: 0.35rem; }
#     [data-testid="stTabs"] button[role="tab"] { border-radius: 9px 9px 0 0; padding: 0.65rem 1rem; }
#     div[data-testid="stVerticalBlockBorderWrapper"] {
#         background: #fff; border-color: #e5e9f0; border-radius: 14px;
#         box-shadow: 0 2px 8px rgba(27, 39, 61, 0.035);
#     }
#     </style>
#     """,
#     unsafe_allow_html=True,
# )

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
