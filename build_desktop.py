"""Сборка приложения для текущей ОС из корня репозитория."""

from PyInstaller.__main__ import run


if __name__ == "__main__":
    run([
        "--name", "Hydraulic", "--windowed", "--onedir",
        "--log-level", "WARN",
        "--add-data", "streamlit_app.py:.",
        "--add-data", ".streamlit/config.toml:.streamlit",
        "--collect-all", "hydraulic",
        "--collect-all", "streamlit",
        "--collect-data", "report",
        "--collect-data", "ezdxf",
        "desktop.py",
    ])
