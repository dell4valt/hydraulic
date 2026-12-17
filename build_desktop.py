"""Сборка приложения для текущей ОС из корня репозитория."""

import sys

from PyInstaller.__main__ import run


if __name__ == "__main__":
    icon = "Hydraulic.ico" if sys.platform == "win32" else "Hydraulic.icns"
    run([
        "--name", "Hydraulic", "--windowed", "--onedir",
        "--icon", f"hydraulic/ui/brand/{icon}",
        "--log-level", "WARN",
        "--add-data", "streamlit_app.py:.",
        "--add-data", ".streamlit/config.toml:.streamlit",
        "--collect-all", "hydraulic",
        "--collect-all", "streamlit",
        "--collect-data", "report",
        "--collect-data", "ezdxf",
        "desktop.py",
    ])
