"""Точка входа Streamlit для Hydraulic."""

import os

# Streamlit строит графики в рабочем потоке без окон графической системы macOS.
os.environ["MPLBACKEND"] = "Agg"

from hydraulic.ui.app import run


run()
