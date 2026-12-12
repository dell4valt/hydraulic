from pathlib import Path

from streamlit.testing.v1 import AppTest

from hydraulic.project import DEFAULT_SETTINGS, Project, dump_project
from hydraulic.ui.map_settings import browser_keys


def test_map_category_preserves_project_draft():
    app = AppTest.from_file(str(Path(__file__).parents[1] / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/settings.py").run()
    app.segmented_control(key="settings_category").set_value("precision").run()
    app.number_input(key="cfg_DECIMALS_elevation").set_value(4).run()
    app.segmented_control(key="settings_category").set_value("map").run()
    assert not app.exception
    assert any("в этом браузере" in caption.value for caption in app.caption)
    assert not any(b.label == "Восстановить по умолчанию" for b in app.button)
    app.segmented_control(key="settings_category").set_value("precision").run()
    assert not app.exception
    assert app.number_input(key="cfg_DECIMALS_elevation").value == 4
    assert app.session_state["project_settings"]["DECIMALS"] == DEFAULT_SETTINGS["DECIMALS"]


def test_server_map_defaults_are_not_project_settings(monkeypatch):
    monkeypatch.setenv("HYDRAULIC_YANDEX_MAPS_KEY", " yandex_test_key ")
    monkeypatch.setenv("HYDRAULIC_GOOGLE_MAPS_KEY", "google_test_key")
    keys = browser_keys()
    assert keys == {"yandex": "yandex_test_key", "google": "google_test_key"}
    payload = dump_project(Project("Проект", DEFAULT_SETTINGS, {}))
    assert all(value.encode() not in payload for value in keys.values())
