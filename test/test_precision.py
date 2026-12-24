import json
from copy import deepcopy

import pytest
from docx import Document
from streamlit.testing.v1 import AppTest

from hydraulic.precision import display, station_label
from hydraulic.profile_data import make_morfostvor, validate_profile_data
from hydraulic.project import DEFAULT_SETTINGS, Project, dump_project, load_project
from hydraulic.report import generate_morfostvor_report
from hydraulic.project_settings import use_project_settings


def test_precision_project_roundtrip():
    settings = deepcopy(DEFAULT_SETTINGS)
    settings["DECIMALS"].update(station=0, elevation=4)
    data = dump_project(Project("Проект", settings, {}))
    with use_project_settings(load_project(data).settings):
        assert station_label(99.98) == "1+00"
        assert display(10.12345, "elevation") == "10.1235"
    doc = json.loads(data)
    for invalid in [True, -1, 7, 1.5]:
        doc["settings"]["DECIMALS"]["station"] = invalid
        with pytest.raises(ValueError):
            load_project(json.dumps(doc).encode())
    del doc["settings"]["DECIMALS"]
    assert load_project(json.dumps(doc).encode()).settings == DEFAULT_SETTINGS


def test_precision_settings_page():
    app = AppTest.from_file("../streamlit_app.py", default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/settings.py").run()
    app.segmented_control(key="settings_category").set_value("precision").run()
    app.number_input(key="cfg_DECIMALS_elevation").set_value(4).run()
    next(b for b in app.button if b.label == "Сохранить настройки").click().run()
    assert not app.exception
    assert app.session_state["project_settings"]["DECIMALS"]["elevation"] == 4


def test_precision_docx(tmp_path):
    settings = deepcopy(DEFAULT_SETTINGS)
    settings["DECIMALS"].update(station=1, elevation=4, roughness=5, slope=2, flow=1)
    settings["TEMP_DIR_NAME"] = str(tmp_path / "fig")
    data = validate_profile_data({
        "title": "Проверочный створ", "points": [[0, 100], [5.123, 95.1234], [15, 95], [20, 100]],
        "sectors": [{"name": "Русло", "start_point": 0, "end_point": 3, "roughness": 0.03123, "slope": 1.2345}],
        "probability": [[5, 3]], "design_water_level_index": 0, "dh": 10,
    })
    path = tmp_path / "report.docx"
    with use_project_settings(settings):
        model = make_morfostvor(data)
        model.calculate()
        footer = model.fig_profile.ax_bottom.texts
        labels = model.fig_profile.ax_bottom_overlay.texts
        distance_y = next(t.get_position()[1] for t in labels if t.get_text().strip() == "Расстояние")
        assert [t.get_text() for t in footer if t.get_position()[1] == distance_y] == ["5.1", "9.9", "5.0"]
        generate_morfostvor_report(model, str(path), rewrite=True)
        assert model.x[1] == 5.123
    cells = {cell.text for table in Document(path).tables for row in table.rows for cell in row.cells}
    assert {"0+05.1", "95.1234", "0.03123", "1.23", "3.0"} <= cells
