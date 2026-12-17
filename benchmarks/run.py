"""Run from repository root with python -m benchmarks.run MODE [fixture]."""
import cProfile
import gc
import hashlib
import json
import os
import sys
import tracemalloc
from contextlib import redirect_stdout
from pathlib import Path
from statistics import median
from tempfile import TemporaryDirectory
from time import perf_counter

os.environ.setdefault("MPLBACKEND", "Agg")
book = Path("example/example_profile.xlsx")
metrics = {}


def measure(name, action, n=3):
    times = []
    for _ in range(n):
        start = perf_counter()
        result = action()
        times.append((perf_counter() - start) * 1000)
    metrics[name] = round(median(times), 3)
    return result


def rss():
    if sys.platform == "win32":
        return None
    import resource
    return round(resource.getrusage(resource.RUSAGE_SELF).ru_maxrss /
                 (1024**2 if sys.platform == "darwin" else 1024), 1)


def large():
    from hydraulic.profile_data import validate_profile_data
    return validate_profile_data(dict(
        title="Тест", points=[[i / 10, abs(i - 500) / 100 + (i % 7) / 500] for i in range(1001)],
        sectors=[dict(name=f"S{i}", start_point=i*50, end_point=i*50+50,
                      roughness=0.035, slope=1.5) for i in range(20)],
        dh=1, probability=[[5, 120], [1, 200]], design_water_level_index=1,
    ))


def calculate(data, levels=False):
    from hydraulic.profile_data import make_morfostvor
    profile = make_morfostvor(data)
    profile.calculate(levels_only=levels)
    return profile


def reference(profiles):
    from hydraulic import config
    from hydraulic.project_settings import use_project_settings
    from hydraulic.deformation_profile import profile_scour
    cases = [(p, {}) for p in (*profiles.values(), large())]
    for i, formula in enumerate(config.SHEZI_TYPE_DEFAULTS):
        cases.append((profiles["2"], dict(SHEZI_TYPE=formula, CALC_TYPE=i % 3 + 1,
                      OVERFLOW=bool(i % 2), HYDRAULIC_CURVE_SMOOTHED=i != 2,
                      HYDRAULIC_CURVE_SMOOTHING_WINDOW=i)))
    for index, (data, settings) in enumerate(cases):
        with use_project_settings(settings):
            p = calculate(data)
            frames = [p.hydraulic_table, p.levels_result, p.sectors_result,
                      *p.smoothed_hydraulic_tables.values(), *p.smoothed_curve_tables.values()]
            line = profile_scour("a", p, {"base": min(p.y)-1, "include_dunes": False}, {"a": data}, {}).line
            assert line
            raw = [f.reset_index().to_dict("split") for f in frames]
            metrics[index] = hashlib.sha256(json.dumps([raw, line], default=str).encode()).hexdigest()


def parallel(profiles):
    """Include process startup, input serialization and return of numerical tables."""
    from concurrent.futures import ProcessPoolExecutor
    from multiprocessing import get_context

    data = list(profiles.values())
    calculate(data[0])
    measure("sequential", lambda: list(map(calculate, data)))

    def spawn():
        with ProcessPoolExecutor(2, mp_context=get_context("spawn")) as pool:
            return list(pool.map(calculate, data))

    measure("spawn", spawn)
    with ProcessPoolExecutor(2, mp_context=get_context("spawn")) as pool:
        list(pool.map(calculate, data))
        measure("pool", lambda: list(pool.map(calculate, data)))


def bench(profiles):
    from hydraulic.deformation_profile import profile_scour
    data = profiles["1"]
    p = measure("one", lambda: calculate(data))
    measure("levels", lambda: calculate(data, True))
    measure("batch", lambda: [calculate(d) for d in profiles.values()])
    big = large()
    measure("large", lambda: calculate(big))
    measure("large_levels", lambda: calculate(big, True))
    params = dict(base=min(p.y)-1, survey=min(p.y)+1, five_percent=min(p.y)+2)
    assert measure("scour", lambda: profile_scour("1", p, params, profiles, {}), 101).line
    gc.collect()
    tracemalloc.start()
    batch = [calculate(d) for d in profiles.values()]
    metrics["batch_peak_MiB"] = round(tracemalloc.get_traced_memory()[1]/2**20, 2)
    tracemalloc.stop()
    metrics["rss_MiB"] = rss()
    from hydraulic.graph import GraphQH
    from hydraulic.longitudinal_graph import LongitudinalStation, longitudinal_profile_figures
    stations = [LongitudinalStation(i, i*500, {"Низшее дно": min(profile.y)}) for i, profile in enumerate(batch)]
    measure("long", lambda: longitudinal_profile_figures(stations, ["Низшее дно"], horizontal_scale=1000))
    measure("qh", lambda: GraphQH(p))
    measure("cross", p.build_profile_figure)
    measure("word", lambda: word(data))
    from hydraulic import profile_export as export
    from unittest.mock import patch
    pdf = export._pdf_from_dxf
    def drawing():
        graph = p.build_profile_figure()
        with patch.object(export, "_pdf_from_dxf", lambda *args: args):
            return export.export_profile(graph.fig, graph.ax, 20, 10, export.FrameText(shifr="123"),
                                         footer=graph.ax_bottom_overlay).pdf
    args = measure("cross_dxf", drawing)
    assert measure("pdf", lambda: pdf(*args)).startswith(b"%PDF")


def word(data):
    from hydraulic.report import generate_morfostvor_report
    from hydraulic.project_settings import use_project_settings
    with TemporaryDirectory() as folder, use_project_settings({"TEMP_DIR_NAME": str(Path(folder) / "images")}):
        path = Path(folder)/"result.docx"
        generate_morfostvor_report(calculate(data), str(path))
        assert path.read_bytes().startswith(b"PK")


def ui(fixture):
    from streamlit.testing.v1 import AppTest
    app = AppTest.from_file(str(Path("streamlit_app.py").resolve()), default_timeout=90)
    def run():
        app.run()
        assert not app.exception and app.button
    measure("empty", run, 1)
    metrics["ready"] = round((perf_counter()-start)*1000, 2)
    metrics["empty_MiB"] = rss()
    measure("rerun", run)
    from hydraulic.project import load_project
    def load():
        project = load_project(fixture)
        app.session_state["project_profiles"] = project.profiles
        app.session_state["active_profile_id"] = "1"
        run()
    measure("open_ui", load, 1)
    measure("load", lambda: load_project(fixture))
    app.button(key="calculate_profile").click()
    measure("first_calc_ui", run, 1)
    if mode == "switch":
        app.button(key="profile_select_1").click()
        run()
        app.button(key="calculate_profile").click()
        run()
    else:
        measure("first_word", lambda: word(load_project(fixture).profiles["1"]), 1)

    def change():
        app.button(key="profile_select_1").click()
        run()
        app.button(key="profile_select_-1").click()
        run()
    if mode == "switch":
        app.button(key="profile_select_-1").click()
        run()
        measure("calculated_pair", change)
        return
    measure("switch_pair", change)
    def pages():
        for name in ("settings", "calculation"):
            app.switch_page(f"hydraulic/ui/app_pages/{name}.py")
            run()
    measure("pages_pair", pages)
    app.switch_page("hydraulic/ui/app_pages/export.py")
    run()
    app.multiselect[0].set_value(["1", "2"])
    run()
    next(b for b in app.button if b.label == "Создать отчёт Word").click()
    measure("combined_word_ui", run, 1)
    assert app.session_state["export_word"][1].startswith(b"PK")


if __name__ == "__main__":
    start = perf_counter()
    mode = sys.argv[1]
    with redirect_stdout(sys.stderr):
        if mode == "server":
            from desktop import local_server
            with local_server():
                metrics["health"] = round((perf_counter()-start)*1000, 2)
        elif mode in ("ui", "switch"):
            ui(Path(sys.argv[2]).read_bytes())
        else:
            from hydraulic.profile_data import read_excel_profiles
            profiles = dict(read_excel_profiles(book.read_bytes()))
            if mode == "fixture":
                from hydraulic.project import Project, DEFAULT_SETTINGS, dump_project
                Path(sys.argv[2]).write_bytes(dump_project(Project("Example", DEFAULT_SETTINGS, profiles, "1")))
            elif mode == "reference":
                reference(profiles)
                expected = json.loads(Path(__file__).with_name("reference.json").read_text())
                assert {str(k): v for k, v in metrics.items()} == expected, metrics
            elif mode == "parallel":
                parallel(profiles)
            elif mode == "profile":
                cProfile.run("calculate(large())", sys.argv[2])
            elif mode == "bench":
                bench(profiles)
            else:
                raise ValueError(mode)
    print(json.dumps(metrics))
