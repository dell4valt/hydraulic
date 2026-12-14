from pathlib import Path
from unittest.mock import patch

from matplotlib import pyplot as plt
from streamlit.testing.v1 import AppTest

from hydraulic.profile_data import read_excel_profiles
from hydraulic.ui import calculation_charts


ROOT = Path(__file__).resolve().parents[1]


def test_result_tabs_reuse_previews_until_recalculation():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    _, profile = read_excel_profiles((ROOT / "example/example_profile.xlsx").read_bytes())[0]
    app.session_state["project_profiles"] = {"a": profile}
    app.session_state["active_profile_id"] = "a"
    app.run()
    figures = plt.get_fignums()
    with patch.object(calculation_charts, "_png", wraps=calculation_charts._png) as render:
        app.button(key="calculate_profile").click().run()
        assert not app.exception and not app.error
        assert plt.get_fignums() == figures
        assert render.call_count == 2
        for tab in ("Графики", "Таблицы", "Обзор", "Графики"):
            app.session_state["calculation_result_tabs"] = tab
            app.run()
            assert not app.exception and not app.error
            assert render.call_count == 4
        app.button(key="calculate_profile").click().run()
        assert not app.exception and not app.error
        assert render.call_count == 8


def test_changed_scour_line_replaces_only_profile_preview():
    from unittest.mock import MagicMock

    charts = calculation_charts.CalculationCharts("result")
    graph = MagicMock()
    line = [[1, 2], [3, 4]]
    with patch.object(calculation_charts, "_png", side_effect=[b"curve", b"first", b"second", b"empty"]), \
            patch.object(calculation_charts.st, "image") as image:
        charts.curve(graph)
        charts.profile(graph, line)
        charts.profile(graph, line)
        line[0][1] = 0
        charts.profile(graph, line)
        charts.profile(graph, [])
        charts.curve(graph)
        assert [call.args[0] for call in image.call_args_list] == [
            b"curve", b"first", b"first", b"second", b"empty", b"curve",
        ]
