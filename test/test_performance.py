"""Регрессии зависимостей расчёта, экспорта и времени жизни графиков."""

from copy import deepcopy
from pathlib import Path
from unittest.mock import patch

from streamlit.testing.v1 import AppTest

from hydraulic.profile_data import make_morfostvor, read_excel_profiles
from hydraulic.project import DEFAULT_SETTINGS
from hydraulic.ui.project_ui import profile_calculation_signature


ROOT = Path(__file__).resolve().parents[1]


def examples():
    return dict(read_excel_profiles((ROOT / "example/example_profile.xlsx").read_bytes()))


def test_plot_settings_do_not_invalidate_hydraulics():
    settings = deepcopy(DEFAULT_SETTINGS)
    expected = profile_calculation_signature({}, settings)
    settings["COLOR"]["water_line"] = "#123456"
    settings["FONT_SIZE"]["title"] += 1
    settings["DOC_TABLE_SHORT"] = not settings["DOC_TABLE_SHORT"]
    assert profile_calculation_signature({}, settings) == expected
    for name in ("OVERFLOW", "HYDRAULIC_CURVE_SMOOTHED", "USE_H_INSTEAD_R"):
        assert profile_calculation_signature({}, {**settings, name: not settings[name]}) != expected
    settings["PRC_CALCS_AFTER_MAX_Q"] += 1
    assert profile_calculation_signature({}, settings) != expected


def test_calculation_builds_figures_on_demand_and_isolates_inputs():
    source = examples()["1"]
    before = deepcopy(source)
    model = make_morfostvor(source)
    with patch("hydraulic.graph.GraphQH") as graph:
        model.calculate()
        assert not any(name.startswith("fig_") for name in vars(model))
        assert model.fig_qh is model.fig_qh
        graph.assert_called_once_with(model)
        model.calculate()
        assert "fig_qh" not in vars(model)
    model.x[0] += 1
    model.probability[0][1] += 1
    model.top_limits.append({})
    model.erosion_limit_coord.append(1)
    assert source == before


def test_export_recalculates_only_edited_profile_and_clears_on_replace():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    profiles = examples()
    app.session_state["project_profiles"] = profiles
    app.session_state["active_profile_id"] = "1"
    app.switch_page("hydraulic/ui/app_pages/export.py").run()
    app.multiselect[0].set_value(list(profiles)).run()

    def export():
        next(b for b in app.button if b.label == "Создать отчёт Word").click().run()
        assert not app.exception and not app.error

    with patch("hydraulic.report.hydraulic_report", return_value=b"docx") as report:
        export()
        first = report.call_args.args[-1]
        app.session_state["project_name"] = "Переименовано"
        profiles["2"]["points"][0][1] += 0.01
        export()
        second = report.call_args.args[-1]
        assert first["1"] is second["1"]
        assert first["2"] is not second["2"]
        app.session_state["project_menu_request"] = {"action": "create"}
        app.run()
        assert not app.exception
        assert "export_word" not in app.session_state
        assert "calculation_results_by_source" not in app.session_state


def test_lazy_chart_uses_calculated_mode_and_current_altitude_system():
    from hydraulic.project_settings import use_project_settings

    model = make_morfostvor(examples()["1"])
    with use_project_settings({"OVERFLOW": True, "HYDRAULIC_CURVE_SMOOTHED": False}):
        model.calculate()
    with use_project_settings({"OVERFLOW": False, "HYDRAULIC_CURVE_SMOOTHED": True, "ALTITUDE_SYSTEM": "БС77"}):
        assert model.overflow and not model.curves_smoothed
        assert model.fig_qh.ax.get_ylabel() == "H, м БС77"
        model.calculate(levels_only=True)
        assert not model.smoothed_curve_tables
        assert model.sectors_result.empty


def test_chart_cache_is_bounded_and_prefers_recent_profiles():
    from hydraulic.ui.calculation_charts import CalculationCharts, remember_charts

    cache = {}
    for key in "abcade":
        item = CalculationCharts(key)
        item._profile = b"123"
        remember_charts(cache, key, item)
    assert list(cache) == list("cade")
    item._curves["qh"] = b"123"
    remember_charts(cache, "e", item, budget=9)
    assert list(cache) == list("de")
    remember_charts(cache, "e", item, budget=4)
    assert list(cache) == ["d"]
