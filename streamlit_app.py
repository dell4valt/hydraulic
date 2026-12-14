"""Точка входа Streamlit для Hydraulic."""

import matplotlib

# Streamlit строит графики в рабочем потоке без окон графической системы macOS.
matplotlib.use("Agg")

from hydraulic.ui.app import run


run()
