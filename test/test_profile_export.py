from io import StringIO
from pathlib import Path
import re

import ezdxf
import pytest
from ezdxf.math import Vec2
from matplotlib import pyplot as plt

from hydraulic.longitudinal_graph import LongitudinalStation, longitudinal_profile_figures
from hydraulic.profile_data import make_morfostvor, read_excel_profiles

pytest.importorskip("gostdxf")
from hydraulic.profile_export import FrameText, export_profile, sheet_format


def read_drawing(drawing):
    doc = ezdxf.read(StringIO(drawing.dxf.decode("utf-8")))
    audit = doc.audit()
    assert not audit.errors and not audit.fixes
    assert doc.units == ezdxf.units.MM
    assert drawing.pdf.startswith(b"%PDF")
    media = re.search(rb"/MediaBox\s*\[\s*0 0 ([\d.]+) ([\d.]+)", drawing.pdf)
    assert [float(x) * 25.4 / 72 for x in media.groups()] == pytest.approx([drawing.width, drawing.height])
    model = doc.modelspace()
    assert {line.dxf.lineweight for line in model.query("LWPOLYLINE")} == {30, 50}
    assert {line.dxf.lineweight for line in model.query('LWPOLYLINE[layer=="П-ПРОФИЛЬ"]')} == {30, 50}
    assert any("123-ИГМИ" in t.text for t in model.query("MTEXT"))
    return model


def test_cross_section_dxf_has_left_column_with_borders():
    workbook = Path(__file__).parents[1] / "example/example_profile.xlsx"
    profile = make_morfostvor(read_excel_profiles(workbook.read_bytes())[0][1])
    profile.calculate()
    graph = profile.fig_profile
    try:
        model = read_drawing(export_profile(graph.fig, graph.ax, 20, 10, FrameText(shifr="123-ИГМИ"),
                                            base="A2, альбомный", footer=graph.ax_bottom_overlay))
        labels = {t.dxf.text: t.dxf.insert for t in model.query("TEXT")}
        x, y, _ = labels["Отм. земли"]
        assert x == pytest.approx(labels["Пикеты"].x)
        assert x < graph.ax.bbox.x0 * 25.4 / 72
        borders = [line.get_points("xy") for line in model.query('LWPOLYLINE[layer=="П-ПРОФИЛЬ"]')]
        vertical = {a for points in borders if len(points) == 2 for (a, b), (c, d) in [points]
                    if a == c and min(b, d) < y < max(b, d)}
        assert min(vertical) < x < max(vertical)
        assert sum(len(points) == 2 and points[0][0] < x < points[1][0] for points in borders) >= 3
    finally:
        plt.close(graph.fig)


def test_longitudinal_distances_in_millimeters():
    stations = [LongitudinalStation(1, 0, {"Низшее дно": 11}), LongitudinalStation(2, 500, {"Низшее дно": 9})]
    figure, = longitudinal_profile_figures(stations, ["Низшее дно"], horizontal_scale=1000)
    drawing = export_profile(figure, figure.axes[0], 1000, 20, FrameText(shifr="123-ИГМИ"))
    assert (drawing.width, drawing.height, drawing.multiplier) == (840, 297, 2)
    model = read_drawing(drawing)
    spans = [Vec2(line[-1][:2]) - Vec2(line[0][:2])
             for line in model.query('LWPOLYLINE[layer=="П-ПРОФИЛЬ"]')]
    assert any(tuple(span) == pytest.approx([500, -100]) for span in spans)


def test_no_metric_scale_without_distinct_distances():
    station = LongitudinalStation(1, None, {"Низшее дно": 1})
    with pytest.raises(ValueError, match="расстояния"):
        longitudinal_profile_figures([station], ["Низшее дно"], horizontal_scale=500)
    with pytest.raises(ValueError, match="масштаба"):
        sheet_format(6000, 300, "A3, книжный")
    with pytest.raises(ValueError, match="высоте"):
        sheet_format(300, 300, "A3, альбомный")
    assert sheet_format(420, 250, "A3, альбомный")[1] == 1
    assert sheet_format(421, 250, "A3, альбомный")[1] == 2


def test_centimeter_scales_on_multiple_a3():
    stations = [LongitudinalStation(1, 0, {"Низшее дно": 20}), LongitudinalStation(2, 50, {"Низшее дно": 10})]
    figure, = longitudinal_profile_figures(stations, ["Низшее дно"], horizontal_scale=100)
    drawing = export_profile(figure, figure.axes[0], 100, 200, FrameText(shifr="123-ИГМИ"), base="A3, альбомный")
    assert (drawing.width, drawing.height, drawing.multiplier) == (840, 297, 2)
    model = read_drawing(drawing)
    assert any("A3×2" in t.text for t in model.query("MTEXT"))
    spans = [Vec2(line[-1][:2]) - Vec2(line[0][:2]) for line in model.query('LWPOLYLINE[layer=="П-ПРОФИЛЬ"]')]
    assert any(tuple(span) == pytest.approx([500, -50]) for span in spans)


def test_export_settings_compatibility():
    from hydraulic.project import DEFAULT_SETTINGS, Project, dump_project, load_project
    from hydraulic.ui.project_ui import profile_calculation_signature

    settings = DEFAULT_SETTINGS.copy()
    assert settings["LONGITUDINAL_SHEET_FORMAT"] == settings["EXPORT_LONGITUDINAL_SHEET_FORMAT"] == "A3, альбомный"
    assert settings["DECIMALS"]["station"] == settings["DECIMALS"]["elevation"] == 2
    settings.pop("EXPORT_SHEET_FORMAT")
    project = load_project(dump_project(Project("Проект", settings, {})))
    assert project.settings["EXPORT_SHEET_FORMAT"] == "A3, альбомный"
    project.settings["EXPORT_SHEET_FORMAT"] = "A4, книжный"
    assert load_project(dump_project(project)).settings["EXPORT_SHEET_FORMAT"] == "A4, книжный"
    assert profile_calculation_signature({}, project.settings) == profile_calculation_signature({}, DEFAULT_SETTINGS)


def test_export_from_profile_tabs():
    from streamlit.testing.v1 import AppTest

    root = Path(__file__).parents[1]
    app = AppTest.from_file(str(root / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/export.py").run()
    assert [tab.label for tab in app.tabs][-2:] == ["Продольный профиль", "Поперечный профиль"]
    assert app.info
    profiles = read_excel_profiles((root / "example/example_profile.xlsx").read_bytes())
    app.session_state["project_profiles"] = {str(i): dict(data, title=f"ПК {i}") for i, (_, data) in enumerate(profiles)}
    app.session_state["active_profile_id"] = "0"
    for tab, setting in [
        ("Поперечный профиль", "EXPORT_SHEET_FORMAT"),
        ("Продольный профиль", "EXPORT_LONGITUDINAL_SHEET_FORMAT"),
    ]:
        app.session_state["export_tabs"] = tab
        app.run()
        next(field for field in app.selectbox if field.label == "Формат листа").select("A3, альбомный").run()
        assert app.session_state["project_settings"][setting] == "A3, альбомный"
        next(b for b in app.button if b.label == "Рассчитать уровни").click().run()
        next(n for n in app.number_input if n.label.startswith("По горизонтали")).set_value(100)
        next(n for n in app.number_input if n.label.startswith("По вертикали")).set_value(200)
        next(b for b in app.button if b.label == "Подготовить DXF и PDF").click().run()
        assert not app.exception and not app.error
        assert {"Скачать DXF", "Скачать PDF"} <= {b.label for b in app.get("download_button")}
        sizes, dxf, pdf = app.session_state["prepared_profile_export"][1]
        assert dxf and pdf.startswith(b"%PDF")
        assert sizes and all(h == 297 and w == multiplier * 420 for w, h, multiplier in sizes)
        next(n for n in app.number_input if n.label.startswith("По вертикали")).set_value(250).run()
        assert "Скачать PDF" not in {b.label for b in app.get("download_button")}
