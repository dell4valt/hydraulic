import json
from pathlib import Path
from unittest.mock import patch
from types import SimpleNamespace

import pytest
from streamlit.testing.v1 import AppTest

from hydraulic.profile_data import validate_profile_data
from hydraulic.project import DEFAULT_SETTINGS, Project, dump_project, load_project
from hydraulic.ui.profile_location import profile_arms, profile_marks


def test_axis_between_crests_or_midpoint():
    points = [[-20, 7], [5, 6], [10, 1], [25, 6], [100, 8]]
    borders = [{"type": "Бровка левая", "point": 1}, {"type": "бровка правая", "point": 3}]
    assert profile_arms(points, borders) == [35, 85]
    assert profile_arms(points, borders[:1]) == [60, 60]
    assert profile_arms(points, []) == [60, 60]
    assert profile_arms(points + [[150, 8]], borders) == [35, 135]
    assert profile_arms([[0, 1], [None, 2]], []) is None


def test_marks_use_chainage_and_combine_shared_boundaries():
    points = [[-20, 7], [5, 6], [10, 1], [25, 6], [100, 8]]
    borders = [{"type": "Бровка левая", "point": 1}, {"type": "бровка правая", "point": 3}]
    sectors = [{"start_point": i, "end_point": j} for i, j in [(0, 1), (1, 2), (2, 4)]]
    marks = profile_marks(points, borders, sectors, profile_arms(points, borders))
    assert [(m["offset"], m["crest"], m["boundary"]) for m in marks] == [
        (-10, True, True), (-5, False, True), (10, True, False),
    ]
    assert [m["offset"] for m in profile_marks(points, [], sectors, profile_arms(points, []))] == [-35, -30]


def test_water_marks_follow_situation_and_manual_intersections():
    points = [[0, 4], [10, 2], [20, 0], [30, 2], [40, 4]]
    situation = [{"type": "УВ", "start_point": 1, "end_point": 3}]
    arms = profile_arms(points, [])
    marks = profile_marks(points, [], [], arms, situation, "1,0", False)
    assert [m["offset"] for m in marks] == [-10, 10]
    assert all(m["water"] for m in marks)
    shared = profile_marks(points, [], [{"end_point": 1}], arms, situation)
    assert shared[0] == {"offset": -10, "crest": False, "boundary": True, "water": True}
    manual = profile_marks(points, [], [], arms, situation, "1,0", True)
    assert [m["offset"] for m in manual] == [-5, 5]
    assert not profile_marks(points, [], [], arms, [], "1,0", False)
    assert not profile_marks(points, [], [], arms, [], 5, True)


def test_location_editor_and_project_roundtrip():
    app = AppTest.from_file(str(Path(__file__).parents[1] / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()

    def click(label):
        next(b for b in app.button if b.label == label).click().run()
        assert not app.exception

    click("Новый створ")
    with patch("hydraulic.ui.profile_location._MAP", return_value=SimpleNamespace(cancel=False, point=[43.5, 42.7, 126.75])) as component:
        click("Выбрать на карте")
        assert component.call_args.kwargs["data"]["arms"] == [5, 5]
    with patch("hydraulic.ui.profile_location._MAP", return_value=SimpleNamespace(cancel=True, point=None)):
        click("Выбрать на карте")
        assert not app.get("dialog")
    click("Сохранить створ")
    key = app.session_state["active_profile_id"]
    profile = app.session_state["project_profiles"][key]
    assert profile["azimuth"] == 126.75
    assert profile["coords"] == "43.50000000, 42.70000000"
    data = dump_project(Project("Проект", DEFAULT_SETTINGS, {key: profile}, key))
    assert load_project(data).profiles[key] == profile
    legacy = json.loads(data)
    del legacy["profiles"][0]["parameters"]["azimuth"]
    restored = load_project(json.dumps(legacy).encode()).profiles[key]
    assert restored["coords"] == profile["coords"]
    assert restored["azimuth"] is None
    for invalid in [-1, 360, True, float("nan")]:
        with pytest.raises(ValueError, match="Азимут"):
            validate_profile_data(dict(profile, azimuth=invalid))
