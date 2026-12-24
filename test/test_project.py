import io
import json
from base64 import b64encode
from datetime import date
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from zipfile import ZipFile

import pandas as pd
import pytest
from docx import Document
from PIL import Image
from pyarrow.ipc import open_stream
from streamlit.components.v2.bidi_component.main import _make_trigger_id
from streamlit.testing.v1 import AppTest

from hydraulic import config
from hydraulic.profile_data import read_excel_profiles
from hydraulic.project import DEFAULT_SETTINGS, Project, dump_project, load_project
from hydraulic.ui.project_ui import profile_calculation_signature


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def click(app, label):
    next(button for button in app.button if button.label == label).click().run()
    assert not app.exception


def edit_profile_table(app, table, *, edited_rows=None, added_rows=None, deleted_rows=None, save=False):
    # AppTest does not expose data editor inputs. Send the same widget state as the browser.
    widgets = app._tree.get_widget_states()
    editor = next(frame for frame in app.dataframe if frame.proto.id.endswith(f"_{table}"))
    widget = widgets.widgets.add(id=editor.proto.id)
    widget.string_value = json.dumps({
        "edited_rows": edited_rows or {}, "added_rows": added_rows or [], "deleted_rows": deleted_rows or [],
    })
    app._run(widgets)
    assert not app.exception
    if save:
        click(app, "Сохранить створ")


def project_action(app, action, **fields):
    # AppTest exercises the request dispatcher. The browser component emits the same request.
    app.session_state["project_menu_request"] = {"action": action, **fields}
    app.run()
    assert not app.exception


def save_project(app):
    with patch("hydraulic.ui.project_files.render_file_menu") as menu:
        project_action(app, "save", id="test-save")
    export = menu.call_args.args[0]["export"]
    assert export["id"] == "test-save"
    assert export["filename"].endswith(".hydraulic.json")
    assert "project_dialog" not in app.session_state
    return export["text"].encode("utf-8")


def test_mountain_scour_uses_and_restores_manual_coefficient():
    profile_id = "section"
    source = read_excel_profiles((ROOT / "example/example_profile.xlsx").read_bytes())[0][1]
    initial = Project("Размыв", DEFAULT_SETTINGS, {profile_id: source}, profile_id, deformations={
        profile_id: {
            "vertical_method": "mountain_1972",
            "mountain_slope": 0.009,
            "mountain_discharge": 230,
            "mountain_water_level": 669.29,
        },
    })
    page = "hydraulic/ui/app_pages/deformations.py"

    def open_deformations(data):
        app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
        project_action(app, "open", text=data.decode("utf-8"))
        app.switch_page(page).run()
        assert not app.exception
        assert not any(widget.key in {
            f"deformations_{profile_id}_mountain_discharge",
            f"deformations_{profile_id}_mountain_water_level",
        } for widget in app.number_input)
        assert any("Выполните гидравлический расчёт" in message.value for message in app.info) or not any(
            "K" in frame.value.columns for frame in app.dataframe
        )
        data = app.session_state["project_profiles"][profile_id]
        app.session_state["calculation_results_by_source"] = {
            profile_id: {
                "calculated": SimpleNamespace(levels_result=pd.DataFrame({
                    "P": [1, 5], "Q": [230, 120], "H": [669.29, 668.72],
                })),
                "calculation_key": profile_calculation_signature(data, app.session_state["project_settings"]),
            },
        }
        app.run()
        assert not app.exception
        return app

    def result(app):
        return next(frame.value for frame in app.dataframe if "K" in frame.value.columns)

    app = open_deformations(dump_project(initial))
    method_key = f"deformations_{profile_id}_vertical_method"
    process_key = f"deformations_{profile_id}_channel_process"
    vertical_label = "Выбрать расчётную вертикаль"
    survey_key = f"deformations_{profile_id}_survey"
    assert app.sidebar.selectbox(key=process_key).label == "Тип руслового процесса"
    def profile_controls():
        return {
            json.loads(item.proto.json)["label"]: item.proto for item in app.get("bidi_component")
            if item.proto.component_name.endswith("hydraulic_crest_control")
        }

    assert vertical_label not in profile_controls()
    assert not any(widget.key == survey_key for widget in app.number_input)
    assert app.expander[-1].label == "Методика расчёта"
    crest_key = f"deformations_{profile_id}_crest_mode"
    def crest_control(side):
        return profile_controls()[f"Выбрать точку {side} бровки"]

    def crest_action(side, action):
        widgets = app._tree.get_widget_states()
        trigger = widgets.widgets.add(id=_make_trigger_id(crest_control(side).id, "events"))
        trigger.json_trigger_value = json.dumps([{"event": "action", "value": action}])
        app._run(widgets)
        assert not app.exception

    chart_id = app.get("vega_lite_chart")[0].proto.id
    for bank, side, field, point_index in (
        ("Левая", "левой", "left_crest", 0),
        ("Правая", "правой", "right_crest", len(source["points"]) - 1),
    ):
        assert not json.loads(crest_control(side).json)["canReset"]
        crest_action(side, "pick")
        assert app.session_state[crest_key] == bank
        chart = app.get("vega_lite_chart")[0]
        assert chart.proto.id == chart_id
        widgets = app._tree.get_widget_states()
        widgets.widgets.add(id=chart.proto.id).string_value = json.dumps({
            "selection": {"sector_point": [{"index": point_index}]},
        })
        app._run(widgets)
        assert not app.exception
        assert app.session_state["project_deformations"][profile_id][field] == source["points"][point_index]
        assert crest_key not in app.session_state
        assert json.loads(crest_control(side).json)["canReset"]
        assert app.get("vega_lite_chart")[0].proto.id == chart_id

    crest_action("левой", "pick")
    crest_action("левой", "reset")
    assert crest_key not in app.session_state
    assert "left_crest" not in app.session_state["project_deformations"][profile_id]
    assert app.session_state["project_deformations"][profile_id]["right_crest"] == source["points"][-1]
    assert not json.loads(crest_control("левой").json)["canReset"]
    crest_action("правой", "reset")
    assert "right_crest" not in app.session_state["project_deformations"][profile_id]

    app.sidebar.selectbox(key=method_key).set_value("vsn").run()
    controls = profile_controls()
    assert list(controls)[-1] == vertical_label
    widgets = app._tree.get_widget_states()
    trigger = widgets.widgets.add(id=_make_trigger_id(controls[vertical_label].id, "events"))
    trigger.json_trigger_value = json.dumps([{"event": "action", "value": "pick"}])
    app._run(widgets)
    assert app.session_state[crest_key] == "vertical"
    widgets = app._tree.get_widget_states()
    widgets.widgets.add(id=chart_id).string_value = json.dumps({
        "selection": {"sector_point": [{"index": 1}]},
    })
    app._run(widgets)
    assert not app.exception
    assert app.session_state["project_deformations"][profile_id]["vertical"] == source["points"][1]
    app.number_input(key=survey_key).set_value(2.25).run()
    app.sidebar.selectbox(key=method_key).set_value("mountain_1972").run()
    assert vertical_label not in profile_controls()
    assert not any(widget.key == survey_key for widget in app.number_input)
    app.sidebar.selectbox(key=method_key).set_value("vsn").run()
    assert app.number_input(key=survey_key).value == 2.25
    app.sidebar.selectbox(key=method_key).set_value("mountain_1972").run()

    app.number_input(key=f"deformations_{profile_id}_mountain_coefficient").set_value(0.38).run()
    assert result(app)["K"].tolist() == [0.38, 0.38]
    assert result(app)["Расход, м³/с"].tolist() == [230, 120]
    assert result(app)["Максимальная глубина, м"].iloc[0] == pytest.approx(3.905113284)

    saved = save_project(app)
    assert load_project(saved).deformations[profile_id]["mountain_coefficient"] == 0.38
    reopened = open_deformations(saved)
    assert result(reopened)["K"].tolist() == [0.38, 0.38]

    reopened.number_input(key=f"deformations_{profile_id}_mountain_turbidity").set_value(750)
    reopened.number_input(key=f"deformations_{profile_id}_mountain_armor").set_value(60)
    reopened.number_input(key=f"deformations_{profile_id}_mountain_coefficient").set_value(None).run()
    assert not reopened.exception
    assert result(reopened)["K"].tolist() == [0.33, 0.33]


def test_project_restores_manual_longitudinal_inputs_and_can_reset_them():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    next(widget for widget in app.text_input if widget.label == "Название створа").set_value("ПК 1").run()
    click(app, "Сохранить створ")
    profile_id = app.session_state["active_profile_id"]

    page = "hydraulic/ui/app_pages/longitudinal.py"
    distance_column = "Расстояние вдоль русла, м"
    slope_column = "Уклон свободной поверхности, ‰"

    def distance_table(instance):
        return next(frame for frame in instance.dataframe if "_distance_table_" in frame.proto.id)

    def edit_inputs(instance, changes):
        widgets = instance._tree.get_widget_states()
        widget = widgets.widgets.add(id=distance_table(instance).proto.id)
        widget.string_value = json.dumps({
            "edited_rows": {"0": changes}, "added_rows": [], "deleted_rows": [],
        })
        instance._run(widgets)
        assert not instance.exception

    app.switch_page(page).run()
    assert distance_table(app).value[distance_column].tolist() == [100.0]
    edit_inputs(app, {distance_column: 0, slope_column: 2.56})
    assert distance_table(app).value[distance_column].tolist() == [0.0]
    erosion_column = "Предельный размыв"
    app.session_state["project_profiles"][profile_id]["erosion_limit"] = -0.5
    app.session_state["project_deformations"] = {
        profile_id: {"channel_process": "limited_meandering", "scour_profile": {"limited_meandering": "1 -2\n4 -2"}},
    }
    saved = save_project(app)
    assert load_project(saved).longitudinal_stations == {profile_id: 0}
    assert load_project(saved).longitudinal_slopes == {profile_id: 0.00256}

    reopened = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    project_action(reopened, "open", text=saved.decode("utf-8"))
    reopened.switch_page(page).run()
    assert distance_table(reopened).value[distance_column].tolist() == [0.0]

    assert distance_table(reopened).value[slope_column].tolist() == [2.56]

    next(widget for widget in reopened.multiselect if widget.label == "Отображаемые уровни").select(erosion_column).run()
    assert distance_table(reopened).value[erosion_column].tolist() == [-2.0]
    reopened.session_state["project_deformations"] = {
        profile_id: {"base": -1.0, "survey": 0.0, "five_percent": 1.0},
    }
    reopened.run()
    assert distance_table(reopened).value[erosion_column].tolist() == pytest.approx([-1.13])
    reopened.session_state["project_deformations"] = {}
    reopened.run()
    assert distance_table(reopened).value[erosion_column].tolist() == [-0.5]

    edit_inputs(reopened, {distance_column: None, slope_column: None})
    assert distance_table(reopened).value[distance_column].tolist() == [100.0]
    assert distance_table(reopened).value[slope_column].isna().all()
    cleared_project = load_project(save_project(reopened))
    assert cleared_project.longitudinal_stations == {}
    assert cleared_project.longitudinal_slopes == {}

    old_document = json.loads(saved)
    del old_document["longitudinal_stations"]
    del old_document["longitudinal_slopes"]
    old_project = load_project(json.dumps(old_document).encode("utf-8"))
    assert old_project.longitudinal_stations == {}
    assert old_project.longitudinal_slopes == {}


def test_profile_selects_one_design_water_level_in_probability_table():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    assert not any(frame.proto.id.endswith("_probability") for frame in app.dataframe)
    next(field for field in app.text_input if field.label == "Название створа").set_value("Другой створ")
    click(app, "Сохранить створ")
    app.switch_page("hydraulic/ui/app_pages/calculation.py").run()
    edit_profile_table(app, "probability", added_rows=[
        {"label": "0,5", "flow": 1.5}, {"label": "Паводок", "flow": 3},
    ])
    assert not app.error
    profile_id = app.session_state["active_profile_id"]
    assert not any(button.label == "Сохранить расходы" for button in app.button)
    edit_profile_table(app, "probability", edited_rows={1: {"ruvv": True}})
    table = next(frame for frame in app.dataframe if frame.proto.id.endswith("_probability"))
    assert list(table.value.columns) == ["label", "flow", "ruvv"]
    assert table.value["ruvv"].tolist() == [False, True, False]
    saved = app.session_state["project_profiles"][profile_id]
    assert saved["design_water_level_index"] == 1
    assert saved["title"] == "Другой створ"
    assert saved["probability"] == [[1, 2], [0.5, 1.5], ["Паводок", 3]]

    edit_profile_table(app, "probability", deleted_rows=[0])
    assert not app.error
    assert app.session_state["project_profiles"][profile_id]["design_water_level_index"] == 0
    edit_profile_table(app, "probability", edited_rows={0: {"ruvv": False}})
    assert "Отметьте строку РУВВ" in app.error[0].value


def test_calculation_notifications_survive_reruns_without_duplicate_toasts():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    source = read_excel_profiles((ROOT / "example/example_profile.xlsx").read_bytes())[0][1]
    project = Project("Проверка", DEFAULT_SETTINGS, {"a": source}, "a")
    with patch("streamlit.toast") as toast:
        project_action(app, "open", text=dump_project(project).decode())
        toast.assert_called_once_with("Проект открыт", icon=":material/check_circle:", duration="short")
        toast.reset_mock()
        app.run()
        with patch("hydraulic.profile.Morfostvor.calculate", side_effect=RuntimeError("internal detail")):
            click(app, "Рассчитать")
        for _ in range(2):
            assert len(app.error) == 1 and not app.info
            assert "Не удалось выполнить расчёт" in app.error[0].value
            assert "internal detail" not in app.error[0].value
            assert app.error[0].proto.icon == ":material/error:"
            app.run()
        click(app, "Рассчитать")
        assert not app.error
        def summary():
            return next(m.value for m in app.markdown if "Расчётных обеспеченностей:" in m.value)

        previous_summary = summary()
        flow = source["probability"][0][1] + 1
        with patch("hydraulic.profile.Morfostvor.calculate") as calculate:
            edit_profile_table(app, "probability", edited_rows={0: {"flow": flow}})
            assert summary() == previous_summary
            assert app.session_state["project_profiles"]["a"]["probability"][0][1] == flow
            app.run()
            assert "Требуется перерасчёт" in [c.value for c in app.caption]
            calculate.assert_not_called()
        click(app, "Рассчитать")
        assert not app.exception and not app.error
        assert summary() != previous_summary
        assert [c.value for c in app.caption].count("Расчёт актуален") == 1
        toast.assert_not_called()


def test_level_calculation_groups_failures_and_keeps_completed_profiles():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    source = read_excel_profiles((ROOT / "example/example_profile.xlsx").read_bytes())[0][1]
    profiles = {key: {**source, "title": key} for key in ("Первый", "Второй", "Третий")}
    project = Project("Уровни", DEFAULT_SETTINGS, profiles, "Первый")
    project_action(app, "open", text=dump_project(project).decode())
    app.switch_page("hydraulic/ui/app_pages/longitudinal.py").run()

    def calculate(profile, *, levels_only):
        assert levels_only
        profile.levels_result = pd.DataFrame({"H": [1.] * len(source["probability"])})

    def partial_calculation(profile, *, levels_only):
        if profile.title != "Первый":
            raise ValueError("Проверьте отметки.")
        calculate(profile, levels_only=levels_only)

    with patch("hydraulic.profile.Morfostvor.calculate", autospec=True, side_effect=partial_calculation):
        click(app, "Рассчитать уровни")
    assert len(app.error) == 1
    assert "Второй" in app.error[0].value and "Третий" in app.error[0].value
    assert set(app.session_state["longitudinal_state"]["results"]) == {"Первый"}
    with patch("hydraulic.profile.Morfostvor.calculate", autospec=True, side_effect=calculate) as retry:
        click(app, "Рассчитать уровни")
    assert retry.call_count == 2
    assert not app.error
    assert any(item.value == "Расчёт уровней актуален" for item in app.caption)


def test_profile_json_link_imports_into_empty_project():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    assert not app.sidebar.get("bidi_component")
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    links, = app.sidebar.get("bidi_component")
    assert json.loads(links.proto.json)["export"] is None

    def upload(text):
        widgets = app._tree.get_widget_states()
        widget = widgets.widgets.add(id=_make_trigger_id(links.proto.id, "events"))
        widget.json_trigger_value = json.dumps([{"event": "request", "value": {"text": text}}])
        app._run(widgets)
        assert not app.exception

    upload("invalid")
    assert app.sidebar.error
    assert not app.session_state["project_profiles"]
    upload(json.dumps({
        "title": "Из JSON", "dh": 1.5, "points": [[0, 1], [1, 0]],
        "sectors": [{"name": "Русло", "start_point": 0, "end_point": 1, "roughness": 0.04, "slope": 1}],
        "probability": [[1, 2]], "design_water_level_index": 0,
    }))
    selected = app.session_state["active_profile_id"]
    assert app.session_state["project_profiles"][selected]["title"] == "Из JSON"
    assert not app.sidebar.error
    links, = app.sidebar.get("bidi_component")
    assert json.loads(links.proto.json)["export"]["filename"] == "Из JSON.json"
    next(field for field in app.text_input if field.label == "Название створа").set_value("Новое имя").run()
    click(app, "Сохранить створ")
    assert app.session_state["project_profiles"][selected]["title"] == "Новое имя"
    assert app.session_state["project_profiles"][selected]["dh"] == 1.5


def test_page_menu_keeps_the_same_buttons_on_all_pages():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    labels = ["Створ", "Расчёт", "Деформации", "Продольный профиль", "Экспорт", "Настройки"]
    click(app, "Створ")
    for active, destination in zip(labels, labels[1:] + labels[:1]):
        menu = [button for button in app.button if button.key and button.key.startswith("page_menu_")]
        assert [button.label for button in menu] == labels
        assert [button.label for button in menu if button.proto.disabled] == [active]
        click(app, destination)


def test_leaving_profile_prompts_only_for_unsaved_changes():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    click(app, "Настройки")
    assert app.get("dialog")
    click(app, "Сохранить")
    profile_id = app.session_state["active_profile_id"]
    assert app.session_state["project_profiles"][profile_id]["title"] == "Новый створ"
    assert not app.get("dialog")

    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    next(field for field in app.text_input if field.label == "Название створа").set_value("Правка")
    click(app, "Настройки")
    assert app.get("dialog")
    click(app, "Продолжить без сохранения")
    assert not app.get("dialog")

    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    assert next(field for field in app.text_input if field.label == "Название створа").value == "Новый створ"
    click(app, "Настройки")
    assert not app.get("dialog")


def test_leaving_profile_with_invalid_edits_keeps_the_dialog_open():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    click(app, "Сохранить створ")
    app.switch_page("hydraulic/ui/app_pages/calculation.py").run()
    edit_profile_table(app, "probability", edited_rows={0: {"ruvv": False}})
    click(app, "Настройки")
    click(app, "Сохранить")
    assert app.get("dialog")
    assert "Отметьте строку РУВВ" in app.error[0].value
    click(app, "Продолжить без сохранения")
    assert not app.get("dialog")
    assert not app.session_state.get("new_profile_draft")
    assert next(iter(app.session_state["project_profiles"].values()))["design_water_level_index"] == 0


@pytest.mark.parametrize("confirm, expected_title", [
    ("Сохранить", "Правка"),
    ("Продолжить без сохранения", "Новый створ"),
])
def test_new_profile_prompts_before_replacing_unsaved_edits(confirm, expected_title):
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    assert not app.get("dialog")
    click(app, "Сохранить створ")
    profile_id = app.session_state["active_profile_id"]

    next(field for field in app.text_input if field.label == "Название створа").set_value("Правка")
    click(app, "Новый створ")
    assert app.get("dialog")
    assert not app.session_state.get("new_profile_draft")
    click(app, confirm)

    assert not app.get("dialog")
    assert app.session_state["new_profile_draft"]
    assert app.session_state["project_profiles"][profile_id]["title"] == expected_title
    assert next(field for field in app.text_input if field.label == "Название створа").value == "Новый створ"


def chart_heading(app):
    return next(item.value for item in app.markdown if item.value.startswith("Редактировать на графике"))


def test_profile_adds_multiple_upper_boundaries_from_situation_editor():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    app.segmented_control[0].set_value("Ситуация").run()
    app.segmented_control[3].set_value("Произвольная линия").run()
    assert app.segmented_control[3].proto.options[-1].content_icon == ":material/horizontal_rule:"
    for label, value in (("Отметка, м", 3.2), ("Начальный пикетаж, м", 1.0), ("Конечный пикетаж, м", 8.0)):
        next(field for field in app.number_input if field.label == label).set_value(value)
    next(field for field in app.text_input if field.label == "Описание линии").set_value("Мост")
    click(app, "Добавить линию")

    def line_event(value):
        component = next(item for item in app.get("bidi_component")
                         if item.proto.component_name.endswith("hydraulic_profile_point_click"))
        assert json.loads(component.proto.json)["free"]
        widgets = app._tree.get_widget_states()
        trigger = widgets.widgets.add(id=_make_trigger_id(component.proto.id, "events"))
        trigger.json_trigger_value = json.dumps([{"event": "point", "value": value}])
        app._run(widgets)
        assert not app.exception

    assert not any(field.label == "Способ создания" for field in app.radio)
    for x, y, description in ((7, 4, "Новый настил"), (2, 5, "  Настил  ")):
        line_event({"x": x, "y": y, "description": description})
        assert next(field for field in app.text_input if field.label == "Описание линии").value == description
        if x == 7:
            assert next(field for field in app.number_input if field.label == "Отметка, м").value == 4
            assert next(field for field in app.number_input if field.label == "Начальный пикетаж, м").value == 7

    line_event({"pick": 0})
    labels = [field.label for field in app.main if field.type in ("selectbox", "text_input", "number_input")]
    start = labels.index("Произвольная линия")
    assert labels[start:start + 5] == [
        "Произвольная линия", "Описание линии", "Отметка, м", "Начальный пикетаж, м", "Конечный пикетаж, м",
    ]
    assert next(field for field in app.selectbox if field.label == "Произвольная линия").value == 0
    assert chart_heading(app) == "Редактировать на графике :gray[· Линия №1 Мост]"
    next(field for field in app.text_input if field.label == "Описание линии").set_value("   ").run()
    assert chart_heading(app) == "Редактировать на графике :gray[· Линия №1]"
    assert any(dataset.name == "selected_limit" for dataset in app.get("vega_lite_chart")[0].proto.datasets)
    for field, value, label in (("start_x", 1.15, "Начальный пикетаж, м"),
                                ("end_x", 8.44, "Конечный пикетаж, м"), ("elevation", 3.7, "Отметка, м")):
        line_event({"move": 0, "field": field, "value": value})
        assert next(widget for widget in app.number_input if widget.label == label).value == value
        next(widget for widget in app.segmented_control if widget.options == ["Отменить"]).set_value("Отменить").run()
        assert not app.exception
        assert next(widget for widget in app.number_input if widget.label == label).value != value
    next(field for field in app.number_input if field.label == "Отметка, м").set_value(3.5)
    next(field for field in app.text_input if field.label == "Описание линии").set_value("Пролёт моста")
    app.run()
    assert chart_heading(app) == "Редактировать на графике :gray[· Линия №1 Пролёт моста]"
    assert not app.exception

    chart = app.get("vega_lite_chart")[0].proto
    dataset = next(dataset for dataset in chart.datasets if dataset.name == "profile_top_limits")
    assert open_stream(dataset.data.data).read_all().to_pylist() == [
        {"x": 1.0, "x2": 8.0, "y": 3.5, "description": "Пролёт моста"},
        {"x": 2.0, "x2": 7.0, "y": 4.0, "description": "Настил"},
    ]
    click(app, "Сохранить створ")
    profile_id = app.session_state["active_profile_id"]
    assert app.session_state["project_profiles"][profile_id]["top_limits"] == [
        {"elevation": 3.5, "start_x": 1.0, "end_x": 8.0, "description": "Пролёт моста"},
        {"elevation": 4.0, "start_x": 2.0, "end_x": 7.0, "description": "Настил"},
    ]
    app.segmented_control[0].set_value("Ситуация").run()
    app.segmented_control[3].set_value("Произвольная линия").run()
    next(field for field in app.segmented_control if field.label == "Действие с линией").set_value("Редактировать").run()
    next(field for field in app.selectbox if field.label == "Произвольная линия").set_value(1).run()
    click(app, "Удалить линию")
    table = next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_top_limits"))
    assert table["description"].tolist() == ["Пролёт моста"]
    click(app, "Сохранить створ")
    assert app.session_state["project_profiles"][profile_id]["top_limits"] == [
        {"elevation": 3.5, "start_x": 1.0, "end_x": 8.0, "description": "Пролёт моста"},
    ]


def test_profile_preview_updates_before_saving():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")

    edit_profile_table(
        app, "points", edited_rows={1: {"y": -1}}, deleted_rows=[0],
        added_rows=[{"x": 12, "y": 3}, {"x": 13}],
    )
    chart = app.get("vega_lite_chart")[0]
    spec = json.loads(chart.proto.spec)
    assert not chart.proto.HasField("data")
    dataset = next(dataset for dataset in chart.proto.datasets if dataset.name == spec["data"]["name"])
    points = open_stream(dataset.data.data).read_all().to_pylist()
    assert points == [
        {"index": 0, "x": 5, "y": -1},
        {"index": 1, "x": 10, "y": 2},
        {"index": 2, "x": 12, "y": 3},
    ]
    assert not app.session_state["project_profiles"]


def test_profile_preview_shows_situation_below_profile():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    edit_profile_table(app, "situation", added_rows=[
        {"type": "лес", "start_point": 0, "end_point": 1},
        {"type": "УВ", "start_point": 0, "end_point": 2},
        {"type": " вода ", "start_point": 1, "end_point": 2},
    ])
    edit_profile_table(app, "borders", added_rows=[{"type": "бровка правая", "point": 1}])

    chart = app.get("vega_lite_chart")[0]
    spec = json.loads(chart.proto.spec)
    fill = next(layer for layer in spec["layer"] if layer.get("data", {}).get("name") == "situation_areas")
    assert fill["encoding"]["y2"] == {"value": "height"}
    assert "params" not in fill
    datasets = {dataset.name: open_stream(dataset.data.data).read_all().to_pylist() for dataset in chart.proto.datasets}
    assert [(point["x"], point["fill"]) for point in datasets["situation_areas"] if point["type"] == "лес"] == [
        (0, "limegreen"), (5, "limegreen"),
    ]
    assert [(row["x"], row["y"], row["x2"], row["y2"]) for row in datasets["situation_waterlines"]] == [
        (0, 2, 10, 2), (5, 0, 10, 2),
    ]
    assert spec["layer"][-1]["mark"]["color"] == "#1e90ff"
    assert {marker["direction"] for marker in datasets["situation_markers"]} == {"left"}
    markers = next(layer for layer in spec["layer"] if layer.get("data", {}).get("name") == "situation_markers")
    assert markers["encoding"]["shape"]["scale"]["range"] == ["M0,-1L-1.5,0L0,1Z", "M0,-1L1.5,0L0,1Z"]
    assert len(datasets["situation_markers"]) == 9
    assert not app.session_state["project_profiles"]


def test_profile_edits_points_on_chart_and_preserves_references():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    edit_profile_table(app, "situation", added_rows=[{"type": "лес", "start_point": 1, "end_point": 2}])
    edit_profile_table(app, "borders", added_rows=[{"type": "бровка левая", "point": 1}])
    app.segmented_control[0].set_value("Точки профиля").run()

    def point_event(**value):
        component = next(item for item in app.get("bidi_component")
                         if item.proto.component_name.endswith("hydraulic_profile_point_click"))
        widgets = app._tree.get_widget_states()
        trigger = widgets.widgets.add(id=_make_trigger_id(component.proto.id, "events"))
        trigger.json_trigger_value = json.dumps([{"event": "point", "value": value}])
        app._run(widgets)
        assert not app.exception

    def table(suffix):
        return next(frame.value for frame in app.dataframe if frame.proto.id.endswith(f"_{suffix}"))

    before_move = app.get("vega_lite_chart")[0].proto.id
    drag = dict(move=1, origin={"x": 5, "y": 0}, dx=1, dy=0.5)
    point_event(**drag)
    assert table("points").iloc[1].tolist() == [6, 0.5]
    point_event(move=1, origin={"x": 6, "y": 0.5}, dx=0.5, dy=0.3)
    assert table("points").iloc[1].tolist() == [6.5, 0.8]
    assert app.get("vega_lite_chart")[0].proto.id == before_move
    point_event(**drag)
    assert table("points").iloc[1].tolist() == [6.5, 0.8]

    chart = app.get("vega_lite_chart")[0]
    assert json.loads(chart.proto.spec)["usermeta"]["embedOptions"]["renderer"] == "svg"
    frame = next(item for item in app.get("bidi_component") if item.proto.component_name.endswith("hydraulic_profile_chart_view"))

    assert not any(widget.label == "Точки на графике" for widget in app.segmented_control)
    point_event(x=3, y=1.1)
    assert app.session_state["profile_point_selection"]["indices"] == [1]
    assert chart_heading(app) == "Редактировать на графике :gray[· Точка № 1]"
    assert table("points")["x"].tolist() == [0, 3, 6.5, 10]
    assert app.get("vega_lite_chart")[0].proto.id == chart.proto.id
    assert any(item.proto.id == frame.proto.id for item in app.get("bidi_component"))
    assert table("points").iloc[1]["y"] == 1.1
    assert table("sectors")["end_point"].tolist() == [3]
    assert table("situation")["start_point"].tolist() == [2]
    assert table("borders")["point"].tolist() == [2]

    point_event(x=8, y=1.3)
    assert table("points")["x"].tolist() == [0, 3, 6.5, 8, 10]
    next(field for field in app.text_input if field.label == "Пикетаж, м").set_value("8,125")
    next(field for field in app.text_input if field.label == "Отметка, м").set_value("0.75")
    click(app, "Задать координаты")
    assert table("points").iloc[3].tolist() == [8.125, 0.75]
    next(widget for widget in app.segmented_control if widget.options == ["Отменить"]).set_value("Отменить").run()
    assert table("points").iloc[3].tolist() == [8, 1.3]
    point_event(pick=1)
    point_event(pick=3, range=True)
    assert app.session_state["profile_point_selection"]["indices"] == [1, 2, 3]
    assert chart_heading(app) == "Редактировать на графике :gray[· Выбрано точек: 3]"
    point_event(move=2, origin={"x": 6.5, "y": 0.8}, dx=4, dy=1)
    assert table("points")["x"].tolist() == [0, 5, 8.5, 10, 10]
    assert table("points")["y"].tolist() == [2, 2.1, 1.8, 2.3, 2]
    assert app.session_state["profile_point_selection"]["indices"] == [1, 2, 3]
    next(widget for widget in app.segmented_control if widget.options == ["Отменить"]).set_value("Отменить").run()
    assert table("points")["x"].tolist() == [0, 3, 6.5, 8, 10]
    point_event(pick=1)
    point_event(pick=3, range=True)
    point_event(pick=0, toggle=True)
    assert next(button for button in app.button if button.label == "Удалить выбранные точки").proto.disabled
    point_event(pick=None)
    assert app.session_state["profile_point_selection"]["indices"] == []
    assert chart_heading(app) == "Редактировать на графике"
    point_event(pick=1)
    point_event(pick=3, toggle=True)
    next(field for field in app.text_input if field.label == "Смещение X, м").set_value("3")
    click(app, "Сместить точки")
    assert any("соседние пикетажи" in message.value for message in app.warning)
    next(field for field in app.text_input if field.label == "Смещение X, м").set_value("-0,5")
    next(field for field in app.text_input if field.label == "Смещение Y, м").set_value("1")
    click(app, "Сместить точки")
    assert table("points")["x"].tolist() == [0, 2.5, 6.5, 7.5, 10]
    assert table("points")["y"].tolist() == [2, 2.1, 0.8, 2.3, 2]
    assert next(button for button in app.button if button.label == "Удалить выбранные точки").proto.shortcut.lower() == "delete"
    click(app, "Удалить выбранные точки")
    for label, count in (("Отменить", 5), ("Повторить", 3)):
        next(widget for widget in app.segmented_control if widget.options == [label]).set_value(label).run()
        assert not app.exception
        assert len(next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_points"))) == count
    click(app, "Сохранить створ")
    assert not app.error
    saved = app.session_state["project_profiles"][app.session_state["active_profile_id"]]
    assert saved["points"] == [[0, 2], [6.5, 0.8], [10, 2]]
    assert saved["situation"][0]["start_point"] == saved["situation_borders"][0]["point"] == 1

    assert not any(frame.proto.id.endswith("_erosion") for frame in app.dataframe)
    assert not any(field.label in ("Отметка границы размыва, м", "Отметка верхней границы, м")
                   for field in app.number_input)
    saved.update(erosion_limit_coord=[1, 3], erosion_limit=-1, top_limit=4)
    edit_profile_table(app, "top_limits", added_rows=[
        {"elevation": 3, "start_x": 2, "end_x": 4, "description": "Настил"},
    ])
    app.segmented_control[0].set_value("Точки профиля").run()
    for destination, expected in ((-2, [0, 8.5, 12]), (-1, [0, 9.5, 13])):
        point_event(move=0, origin={"x": 0, "y": 2}, dx=destination, dy=0)
        assert table("points")["x"].tolist() == expected
    assert table("top_limits")[["start_x", "end_x"]].iloc[0].tolist() == [5, 7]
    click(app, "Сохранить створ")
    saved = app.session_state["project_profiles"][app.session_state["active_profile_id"]]
    assert saved["erosion_limit_coord"] == [4, 6]
    assert saved["erosion_limit"] == -1 and saved["top_limit"] == 4


def test_profile_edits_situation_on_chart():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    click(app, "Сохранить створ")
    profile_id = app.session_state["active_profile_id"]

    def mode(label):
        scope = next(widget for widget in app.segmented_control if widget.label == "Редактировать на графике")
        if scope.value != "Ситуация":
            scope.set_value("Ситуация").run()
        assert all(widget.label != "Расчётные участки на графике" for widget in app.segmented_control)
        next(widget for widget in app.segmented_control if widget.label == "Ситуация на графике").set_value(label).run()
        assert not app.exception

    def select(selection):
        chart = app.get("vega_lite_chart")[0]
        widgets = app._tree.get_widget_states()
        widget = widgets.widgets.add(id=chart.proto.id)
        widget.string_value = json.dumps({"selection": selection})
        app._run(widgets)
        assert not app.exception

    mode("Добавить")
    select({"sector_point": [{"index": 0}, {"index": 1}]})
    new_type = next(widget for widget in app.selectbox if widget.label == "Тип нового участка ситуации")
    assert "лес" in new_type.options
    assert new_type.proto.accept_new_options
    custom = "Каменная наброска"
    widgets = app._tree.get_widget_states()
    selected_type = next((widget for widget in widgets.widgets if widget.id == new_type.id), None)
    if selected_type is None:
        selected_type = widgets.widgets.add(id=new_type.id)
    selected_type.string_value = custom
    app._run(widgets)
    new_type = next(widget for widget in app.selectbox if widget.label == "Тип нового участка ситуации")
    assert new_type.value == custom
    # AppTest serializes only declared options, while the browser also tracks the entered type.
    new_type.options.append(custom)
    assert next(button for button in app.button if button.label == "Добавить участок ситуации").proto.type == "primary"
    click(app, "Добавить участок ситуации")
    mode("Редактировать")
    layers = json.loads(app.get("vega_lite_chart")[0].proto.spec)["layer"]
    edges = next(layer for layer in layers if layer.get("data", {}).get("name") == "situation_edges")
    fill = next(layer for layer in layers if layer.get("name") == "situation_fill")
    assert fill["params"][0]["select"]["fields"] == ["section"]
    assert {item["param"] for item in fill["encoding"]["opacity"]["condition"]} == {
        "situation_section", "hovered_situation",
    }
    assert {"situation_section", "sector_boundary_drag"} <= set(app.get("vega_lite_chart")[0].proto.selection_mode)
    highlight = next(layer for layer in layers if layer.get("name") == "situation_hover_edges")
    hovered = {"param": "hovered_situation", "empty": False}
    assert edges["transform"] == [{"filter": {"not": hovered}}]
    assert highlight["transform"] == [{"filter": hovered}]
    assert highlight["mark"] == {**edges["mark"], "strokeWidth": edges["mark"]["strokeWidth"] + 1}
    assert highlight["encoding"] == edges["encoding"]
    assert all(layer.get("name") != "sector_boundary_line" for layer in layers)
    assert next(layer for layer in layers if layer.get("name") == "sector_boundary_handle")["mark"]["strokeOpacity"] == 0
    select({"sector_boundary_grab": [{"index": 1}], "sector_boundary_drag": {"x": [5, 9.8]}})

    select({"situation_section": [{"section": 1}]})
    assert chart_heading(app) == "Редактировать на графике :gray[· Участок ситуации №1 Каменная наброска]"
    edit_type = next(widget for widget in app.selectbox if widget.label == "Тип выбранного участка ситуации")
    assert edit_type.value == custom
    assert custom in edit_type.options
    edit_type.set_value("луг").run()
    assert not app.exception
    assert all(button.label != "Добавить участок ситуации" for button in app.button)
    table = next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_situation"))
    assert table["type"].tolist() == ["луг"]
    assert app.session_state["project_profiles"][profile_id]["situation"] == []
    click(app, "Сохранить створ")
    assert not app.error
    assert app.session_state["project_profiles"][profile_id]["situation"] == [
        {"type": "луг", "start_point": 0, "end_point": 2},
    ]

    mode("Бровка")
    click_boundary = {"sector_point": [{"index": 2}]}
    select(click_boundary)
    assert chart_heading(app) == "Редактировать на графике :gray[· Бровка в точке № 2]"
    borders = next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_borders"))
    assert borders.to_dict("records") == [{"type": "бровка правая", "point": 2}]
    select(click_boundary)
    borders = next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_borders"))
    assert borders.to_dict("records") == [{"type": "бровка левая", "point": 2}]
    select(click_boundary)
    borders = next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_borders"))
    assert borders["type"].tolist() == ["бровка правая"]
    click(app, "Удалить бровку")
    borders = next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_borders"))
    assert borders.empty
    click_inner_point = {"sector_point": [{"index": 1}]}
    select(click_inner_point)
    borders = next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_borders"))
    assert borders.to_dict("records") == [{"type": "бровка левая", "point": 1}]
    select(click_inner_point)
    borders = next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_borders"))
    assert borders.to_dict("records") == [{"type": "бровка правая", "point": 1}]
    select(click_inner_point)
    borders = next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_borders"))
    assert borders["type"].tolist() == ["бровка левая"]
    click(app, "Удалить бровку")
    borders = next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_borders"))
    assert borders.empty

    mode("Редактировать")
    select({"situation_section": [{"section": 1}]})
    delete = next(button for button in app.button if button.label == "Удалить участок ситуации")
    assert delete.proto.shortcut.lower() == "delete"
    escape = next(item for item in app.get("bidi_component")
                  if item.proto.component_name.endswith("hydraulic_situation_escape"))
    widgets = app._tree.get_widget_states()
    trigger = widgets.widgets.add(id=_make_trigger_id(escape.proto.id, "events"))
    trigger.json_trigger_value = json.dumps([{"event": "cancel", "value": True}])
    app._run(widgets)
    assert not app.exception
    assert chart_heading(app) == "Редактировать на графике"
    assert next(button for button in app.button if button.label == "Удалить участок ситуации").disabled
    assert next(field for field in app.selectbox if field.label == "Тип выбранного участка ситуации").disabled
    select({"situation_section": [{"section": 1}]})
    click(app, "Удалить участок ситуации")
    for label, count in (("Отменить", 1), ("Повторить", 0)):
        next(widget for widget in app.segmented_control if widget.options == [label]).set_value(label).run()
        assert not app.exception
        assert len(next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_situation"))) == count
    click(app, "Сохранить створ")
    assert not app.error
    assert app.session_state["project_profiles"][profile_id]["situation"] == []


def test_profile_edit_sectors_on_chart():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    click(app, "Сохранить створ")
    profile_id = app.session_state["active_profile_id"]
    edit_profile_table(app, "points", added_rows=[{"x": 15, "y": 3}])
    table = next(frame for frame in app.dataframe if frame.proto.id.endswith("_sectors"))
    assert table.value["end_point"].tolist() == [3]
    assert app.session_state["project_profiles"][profile_id]["sectors"][0]["end_point"] == 2

    zoom = {"x": [2, 13], "y": [-0.5, 2.5]}

    def send_chart_selection(selection):
        chart = app.get("vega_lite_chart")[0]
        widgets = app._tree.get_widget_states()
        widget = widgets.widgets.add(id=chart.proto.id)
        widget.string_value = json.dumps({"selection": selection})
        app._run(widgets)
        assert not app.exception

    def assert_zoom_restored():
        chart = app.get("vega_lite_chart")[0]
        parameters = [param for layer in json.loads(chart.proto.spec)["layer"] for param in layer.get("params", [])]
        assert next(param for param in parameters if param["name"] == "profile_zoom")["value"] == zoom

    def select_point(index):
        send_chart_selection({"sector_point": [{"index": index}], "profile_zoom": zoom})

    send_chart_selection({"profile_zoom": zoom})
    assert all(widget.label != "Ситуация на графике" for widget in app.segmented_control)
    app.segmented_control[0].set_value("Ситуация").run()
    assert_zoom_restored()
    assert app.segmented_control[3].label == "Ситуация на графике"
    assert app.segmented_control[3].value == "Редактировать"
    app.segmented_control[0].set_value("Расчётные участки").run()
    assert_zoom_restored()
    assert app.segmented_control[3].value == "Редактировать"
    app.segmented_control[3].set_value("Добавить участок").run()
    assert [(option.content, option.content_icon) for option in app.segmented_control[3].proto.options] == [
        ("Добавить участок", ":material/add:"),
        ("Редактировать", ":material/edit:"),
    ]
    assert all(not button.label.startswith("Применить") for button in app.button)
    assert_zoom_restored()
    select_point(0)
    assert len(next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_sectors"))) == 1
    app.segmented_control[3].set_value(None).run()
    assert app.segmented_control[3].value is None
    assert_zoom_restored()
    app.segmented_control[3].set_value("Добавить участок").run()
    assert len(app.segmented_control) == 4
    select_point(1)
    assert len(next(frame.value for frame in app.dataframe if frame.proto.id.endswith("_sectors"))) == 2
    next(widget for widget in app.segmented_control if widget.options == ["Отменить"]).set_value("Отменить").run()
    assert not app.exception
    table = next(frame for frame in app.dataframe if frame.proto.id.endswith("_sectors"))
    assert len(table.value) == 1
    next(widget for widget in app.segmented_control if widget.options == ["Повторить"]).set_value("Повторить").run()
    assert not app.exception
    table = next(frame for frame in app.dataframe if frame.proto.id.endswith("_sectors"))
    assert len(table.value) == 2
    app.segmented_control[3].set_value("Редактировать").run()
    assert_zoom_restored()
    chart = app.get("vega_lite_chart")[0]
    assert {"sector_to_delete", "sector_boundary_drag"} <= set(chart.proto.selection_mode)
    assert next(field for field in app.selectbox if field.label == "Название").disabled
    assert next(button for button in app.button if button.label == "Удалить участок").disabled
    assert all(toggle.label != "Перенос границ на графике" for toggle in app.toggle)
    layers = {layer.get("name"): layer for layer in json.loads(chart.proto.spec)["layer"]}
    assert "sector_boundary_line" not in layers
    assert layers["sector_boundary_handle"]["data"] == {"name": "sector_points"}
    assert layers["sector_boundary_handle"]["mark"]["strokeOpacity"] == 0
    grip = {"sector_boundary_grab": [{"index": 1}], "profile_zoom": zoom}
    send_chart_selection({**grip, "sector_boundary_drag": {"x": [5, 5.2]}})
    assert len(app.segmented_control) == 4
    send_chart_selection({**grip, "sector_boundary_drag": {"x": [5, 9.7]}})
    assert app.segmented_control[3].value == "Редактировать"
    assert_zoom_restored()
    assert len(app.session_state["project_profiles"][profile_id]["sectors"]) == 1
    table = next(frame for frame in app.dataframe if frame.proto.id.endswith("_sectors"))
    assert list(zip(table.value["start_point"], table.value["end_point"])) == [(0, 2), (2, 3)]
    assert_zoom_restored()
    send_chart_selection({"sector_to_delete": [{"sector_index": 0}], "profile_zoom": zoom})
    selected_name = next(field.value for field in app.selectbox if field.label == "Название")
    assert chart_heading(app) == f"Редактировать на графике :gray[· Расчётный участок №1 {selected_name}]"
    assert all(field.label not in ("Начальная точка", "Конечная точка") for field in app.selectbox)
    next(button for button in app.button if button.label == "Удалить участок").click().run()
    assert not app.exception
    assert_zoom_restored()
    assert len(app.session_state["project_profiles"][profile_id]["sectors"]) == 1
    assert app.segmented_control[3].options == ["Добавить участок", "Редактировать"]

    send_chart_selection({"sector_to_delete": [{"sector_index": 0}], "profile_zoom": zoom})
    slope_source = next(widget for widget in app.segmented_control if widget.label == "Источник уклона")
    assert slope_source.proto.disabled
    app.session_state["longitudinal_state"] = {"slopes": {profile_id: 0.0032}}
    app.run()
    next(widget for widget in app.segmented_control if widget.label == "Источник уклона").set_value(
        "Взять из продольного профиля"
    ).run()
    assert not app.exception
    assert next(field for field in app.number_input if field.label == "Уклон, ‰").value == 3.2
    assert next(button for button in app.button if button.label == "Удалить участок").disabled
    name = next(field for field in app.selectbox if field.label == "Название")
    assert name.proto.accept_new_options
    name.set_value("Правая пойма").run()
    assert chart_heading(app) == "Редактировать на графике :gray[· Расчётный участок №1 Правая пойма]"
    category = next(field for field in app.selectbox if field.label == "Колонка таблицы В.9")
    assert category.value == "Поймы"
    picker = next(item for item in app.get("bidi_component")
                  if item.proto.component_name.endswith("hydraulic_roughness_table"))
    row = next(index for index, (value, _) in enumerate(json.loads(picker.proto.json)["rows"]) if value == "0,065")
    widgets = app._tree.get_widget_states()
    trigger = widgets.widgets.add(id=_make_trigger_id(picker.proto.id, "events"))
    trigger.json_trigger_value = json.dumps([{"event": "row", "value": row}])
    app._run(widgets)
    assert next(field for field in app.number_input if field.label == "n").value == 0.065
    next(field for field in app.number_input if field.label == "n").set_value(0.61).run()
    assert "от 0,01 до 0,6" in app.error[0].value
    next(field for field in app.number_input if field.label == "n").set_value(0.035)
    next(field for field in app.number_input if field.label == "Уклон, ‰").set_value(2.4).run()
    assert not app.exception
    assert_zoom_restored()
    table = next(frame for frame in app.dataframe if frame.proto.id.endswith("_sectors"))
    assert table.value.to_dict("records") == [
        {"name": "Правая пойма", "start_point": 0, "end_point": 3, "roughness": 0.035, "slope": 2.4},
    ]

    click(app, "Сохранить створ")
    assert not app.error
    assert app.session_state["project_profiles"][profile_id]["sectors"] == [
        {"name": "Правая пойма", "start_point": 0, "end_point": 3, "roughness": 0.035, "slope": 2.4},
    ]


def test_profile_moves_any_shared_boundary_without_selectbox():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    click(app, "Сохранить створ")
    profile_id = app.session_state["active_profile_id"]
    source = app.session_state["project_profiles"][profile_id]
    original = source["sectors"][0]
    source["points"] = [[0, 2], [5, 1], [10, 0], [15, 0], [20, 1], [25, 2]]
    source["sectors"] = [
        {**original, "name": f"Участок {number}", "start_point": start, "end_point": end}
        for number, (start, end) in enumerate([(0, 2), (2, 3), (3, 5)], 1)
    ]
    app.session_state["profile_editor_revision"] += 1
    app.run()
    app.segmented_control[3].set_value("Редактировать").run()
    for origin, extent, target in [(2, [5.1, 10], 1), (3, [15, 19.9], 4)]:
        assert all(widget.label != "Граница между участками" for widget in app.selectbox)
        chart = app.get("vega_lite_chart")[0]
        handle = next(layer for layer in json.loads(chart.proto.spec)["layer"] if layer.get("name") == "sector_boundary_handle")
        assert len(handle["transform"][0]["filter"]["oneOf"]) == 2
        widgets = app._tree.get_widget_states()
        widget = widgets.widgets.add(id=chart.proto.id)
        widget.string_value = json.dumps({"selection": {
            "sector_boundary_grab": [{"index": origin}], "sector_boundary_drag": {"x": extent},
        }})
        app._run(widgets)
        assert not app.exception
        assert app.segmented_control[3].value == "Редактировать"
        table = next(frame for frame in app.dataframe if frame.proto.id.endswith("_sectors"))
        assert target in table.value["end_point"].tolist()
    click(app, "Сохранить створ")
    assert not app.error
    saved = app.session_state["project_profiles"][profile_id]["sectors"]
    assert [(sector["start_point"], sector["end_point"]) for sector in saved] == [(0, 1), (1, 4), (4, 5)]


def test_profile_preview_shows_edited_sector_boundaries():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")

    edit_profile_table(app, "sectors", edited_rows={0: {"start_point": 1}})
    assert "Первый участок должен начинаться с точки 0" in app.error[0].value
    edit_profile_table(app, "sectors", edited_rows={0: {"end_point": 1}})
    table = next(frame for frame in app.dataframe if frame.proto.id.endswith("_sectors"))
    assert table.value["end_point"].tolist() == [2]
    assert not app.error
    second_sector = {"name": "Пойма", "start_point": 1, "end_point": 2, "roughness": 0.05, "slope": 2}
    edit_profile_table(app, "sectors", added_rows=[second_sector], save=True)
    assert "Устраните перекрытие" in app.error[0].value
    assert len(app.error) == 1 and not app.warning
    assert not app.session_state["project_profiles"]

    edit_profile_table(app, "sectors", edited_rows={0: {"roughness": None, "slope": None}}, save=True)
    assert "Заполните коэффициент шероховатости n и уклон" in app.error[0].value
    assert len(app.error) == 1 and not app.warning
    assert not app.session_state["project_profiles"]

    for invalid_roughness in (0, 0.009, 0.61):
        edit_profile_table(app, "sectors", edited_rows={0: {"roughness": invalid_roughness}}, save=True)
        assert "от 0,01 до 0,6 включительно" in app.error[0].value
        assert not app.session_state["project_profiles"]

    edit_profile_table(
        app, "sectors", edited_rows={0: {"end_point": 1, "roughness": 0.01}},
        added_rows=[{**second_sector, "roughness": 0.6}],
    )
    assert not app.error
    chart = app.get("vega_lite_chart")[0]
    spec = json.loads(chart.proto.spec)
    assert "params" not in spec
    zoom_layer, = [layer for layer in spec["layer"] if any(param["name"] == "profile_zoom" for param in layer.get("params", []))]
    assert zoom_layer["mark"]["type"] == "line"
    assert not zoom_layer["mark"].get("point")
    background = spec["layer"][0]
    assert background["mark"]["type"] == "area"
    assert background["encoding"]["order"] == {"value": None}
    assert background["encoding"]["y2"] == {"value": 0}
    assert background["encoding"]["opacity"] == {
        "value": 0.06,
        "condition": [
            {"param": "sector_to_delete", "empty": False, "value": 0.18},
            {"param": "hovered_sector", "empty": False, "value": 0.11},
        ],
    }
    assert {param["name"] for param in background["params"]} == {"sector_to_delete", "hovered_sector"}
    assert [field["field"] for field in background["encoding"]["tooltip"]] == [
        "sector", "roughness", "slope",
    ]
    assert spec["encoding"]["y"]["stack"] is None
    colored = next(layer for layer in spec["layer"] if layer["mark"]["type"] == "line" and "color" in layer.get("encoding", {}))
    assert colored["encoding"]["color"]["field"] == "sector"
    assert colored["encoding"]["color"]["legend"] is None
    assert background["data"] == colored["data"]
    labels = next(layer for layer in spec["layer"] if layer.get("data", {}).get("name") == "sector_labels")
    assert labels["encoding"]["text"]["field"] == "name"
    assert labels["encoding"]["color"] == colored["encoding"]["color"]
    assert labels["encoding"]["y"] == {"value": 13}
    assert any(
        layer["mark"]["type"] == "rule"
        and {"filter": {"param": "hovered_sector", "empty": False}} in layer.get("transform", [])
        for layer in spec["layer"]
    )
    app.segmented_control[3].set_value("Добавить участок").run()
    edit_spec = json.loads(app.get("vega_lite_chart")[0].proto.spec)
    assert {"param": "hovered_sector", "empty": False, "value": 0.11} in (
        edit_spec["layer"][0]["encoding"]["opacity"]["condition"]
    )
    highlight = next(layer for layer in edit_spec["layer"] if layer["mark"]["type"] == "rule")
    assert highlight["mark"]["type"] == "rule"
    assert highlight["encoding"]["color"] == colored["encoding"]["color"]
    assert "y" not in highlight["encoding"]
    assert highlight["encoding"]["y2"] == {"value": 0}
    assert {"filter": {"param": "hovered_sector", "empty": False}} in highlight["transform"]
    assert spec["data"]["name"] != colored["data"]["name"]
    dataset = next(dataset for dataset in chart.proto.datasets if dataset.name == colored["data"]["name"])
    points = open_stream(dataset.data.data).read_all().to_pylist()
    label_data = next(dataset for dataset in chart.proto.datasets if dataset.name == "sector_labels")
    assert [
        (row["name"], row["x"], row["width_label"])
        for row in open_stream(label_data.data.data).read_all().to_pylist()
    ] == [
        ("Русло", 2.5, "5,00 м · n = 0,010 · i = 1,500 ‰"),
        ("Пойма", 7.5, "5,00 м · n = 0,600 · i = 2,000 ‰"),
    ]
    assert [(point["sector"], point["index"]) for point in points] == [
        ("1. Русло", 0), ("1. Русло", 1), ("2. Пойма", 1), ("2. Пойма", 2),
    ]
    assert [(point["roughness"], point["slope"]) for point in points] == [
        (0.01, 1.5), (0.01, 1.5), (0.6, 2), (0.6, 2),
    ]
    assert not app.session_state["project_profiles"]
    click(app, "Сохранить створ")
    assert not app.error
    profile_id = app.session_state["active_profile_id"]
    sectors = app.session_state["project_profiles"][profile_id]["sectors"]
    assert [sector["roughness"] for sector in sectors] == [0.01, 0.6]


def test_project_restores_native_profiles_and_settings_without_excel():
    workbook = (ROOT / "example/example_profile.xlsx").read_bytes()
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    assert not app.exception
    assert not app.file_uploader
    assert app.sidebar.text[0].value == "Новый проект"
    project_action(app, "create")
    assert app.session_state["project_name"] == "Новый проект"
    assert "project_dialog" not in app.session_state
    assert app.title[0].value == "Проект"
    assert not app.tabs
    assert app.sidebar.text[0].value == "Новый проект"
    assert app.file_uploader(key="project_page_excel_import_1")
    assert app.file_uploader(key="project_page_profile_json_upload_1")
    app.text_input(key="project_page_name_input").set_value("Проект реки").run()
    click(app, "Сохранить название")

    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    click(app, "Новый створ")
    next(field for field in app.text_input if field.label == "Название створа").set_value("Ручной створ")
    app.date_input[0].set_value(date(2024, 5, 12))
    step = next(field for field in app.number_input if field.label == "Расчётный шаг, см")
    assert type(step.value) is int
    step.set_value(4)
    click(app, "Сохранить створ")
    app.switch_page("hydraulic/ui/app_pages/calculation.py").run()
    edit_profile_table(app, "probability", edited_rows={0: {"label": "0.123"}})
    app.switch_page("hydraulic/ui/app_pages/profiles.py").run()
    assert not app.error
    assert app.date_input[0].value == date(2024, 5, 12)
    manual_id = app.session_state["active_profile_id"]
    edit_profile_table(app, "points", edited_rows={0: {"y": 2.5}}, save=True)
    assert not app.error
    edit_profile_table(app, "situation", added_rows=[{"type": "луг", "start_point": 0, "end_point": 1}], save=True)
    assert not app.error
    edit_profile_table(app, "sectors", edited_rows={0: {"end_point": 9}}, save=True)
    assert app.error
    assert app.session_state["project_profiles"][manual_id]["sectors"][0]["end_point"] == 2

    assert not app.file_uploader
    project_action(app, "settings")
    assert app.get("dialog")
    click(app, "Продолжить без сохранения")
    assert app.get("dialog")
    assert not app.tabs
    app.file_uploader(key="project_excel_import_1").upload("Створы.xlsx", workbook, WORKBOOK_MIME).run()
    click(app, "Добавить створы из Excel")
    assert not app.error
    assert len(app.session_state["project_profiles"]) == 3

    app.button(key="project_settings_close").click().run()
    click(app, "Настройки")
    app.switch_page("hydraulic/ui/app_pages/settings.py").run()
    app.text_input(key="cfg_ALTITUDE_SYSTEM").set_value("БС77")
    # Уникальный цвет позволяет найти линию размыва на рисунке внутри DOCX.
    app.color_picker(key="cfg_COLOR_erosion_limit_line").set_value("#c52d32")
    app.color_picker(key="cfg_COLOR_water_line").set_value("#123456").run()
    click(app, "Сохранить настройки")

    app.switch_page("hydraulic/ui/app_pages/calculation.py").run()
    app.selectbox(key="profile_select").set_value(manual_id)
    app.slider(key="sidebar_smoothing_window").set_value(35).run()
    app.session_state["project_deformations"] = {
        manual_id: {
            "channel_process": "limited_meandering",
            "scour_profile": {"limited_meandering": "1 1.5\n5 -1.5\n9 1.5"},
        },
    }
    data = save_project(app)
    project = load_project(data)
    document = json.loads(data)
    assert document["version"] == 2
    assert "workbook" not in document
    assert project.name == "Проект реки"
    assert project.selected_profile == manual_id
    manual = project.profiles[manual_id]
    assert manual["title"] == "Ручной створ"
    assert manual["date"] == "12.05.2024"
    assert manual["dh"] == 4
    assert manual["points"] == [[0, 2.5], [5, 0], [10, 2]]
    assert manual["situation"] == [{"type": "луг", "start_point": 0, "end_point": 1}]
    assert [profile["points"] for profile in list(project.profiles.values())[1:]] == [
        profile["points"] for _, profile in read_excel_profiles(workbook)
    ]
    assert project.settings["HYDRAULIC_CURVE_SMOOTHING_WINDOW"] == 35
    assert project.settings["COLOR"]["water_line"] == "#123456"

    reopened = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    project_action(reopened, "open", text=data.decode("utf-8"))
    assert not reopened.error
    assert not reopened.file_uploader
    assert "project_dialog" not in reopened.session_state
    reopened.switch_page("hydraulic/ui/app_pages/calculation.py").run()
    assert reopened.selectbox(key="profile_select").value == manual_id
    assert reopened.slider(key="sidebar_smoothing_window").value == 35

    def assert_source_preview():
        chart, = reopened.get("vega_lite_chart")
        datasets = {dataset.name: open_stream(dataset.data.data).read_all().to_pylist() for dataset in chart.proto.datasets}
        assert [[point["x"], point["y"]] for point in datasets["profile_points"]] == manual["points"]
        assert datasets["sector_labels"][0]["name"] == "Русло"
        assert datasets["situation_labels"][0]["type"] == "луг"
        assert list(chart.proto.selection_mode) == ["profile_zoom"]

    assert [tab.label for tab in reopened.tabs] == ["Обзор", "Графики", "Таблицы"]
    assert_source_preview()
    reopened.session_state["calculation_result_tabs"] = "Графики"
    reopened.run()
    assert_source_preview()
    reopened.session_state["calculation_result_tabs"] = "Исходные данные"
    reopened.run()
    assert reopened.session_state["calculation_result_tabs"] == "Обзор"
    assert_source_preview()

    assert any(item.value == "Расчёт не выполнен" for item in reopened.main.caption)
    assert any(button.label == "Рассчитать" for button in reopened.main.button)
    assert not any(button.label == "Рассчитать" for button in reopened.sidebar.button)
    click(reopened, "Рассчитать")
    assert any(item.value == "Расчёт актуален" for item in reopened.main.caption)
    assert not reopened.error
    assert not reopened.get("vega_lite_chart")
    reopened.session_state["calculation_result_tabs"] = "Графики"
    reopened.run()
    assert not reopened.get("vega_lite_chart")
    assert {"#### Поперечный профиль", "#### Гидравлическая кривая Q(H)", "#### Расход и скорость Q(V)",
            "#### Расход, площадь и скорость от уровня"} <= {element.value for element in reopened.markdown}
    reopened.session_state["calculation_result_tabs"] = "Обзор"
    reopened.run()
    def has_scour_line(report_bytes):
        with ZipFile(io.BytesIO(report_bytes)) as archive:
            for name in archive.namelist():
                if name.startswith("word/media/") and name.endswith(".png"):
                    with Image.open(io.BytesIO(archive.read(name))) as image:
                        colors = image.convert("RGB").getcolors(maxcolors=65536) or []
                        if any(color == (197, 45, 50) and count > 10 for count, color in colors):
                            return True
        return False

    current = reopened.session_state["calculation_results_by_source"][manual_id]
    profile_axes = current["calculated"].fig_profile.ax
    initial_limits = profile_axes.get_ylim()
    initial_lines = len(profile_axes.lines)
    click(reopened, "Экспорт")
    reopened.switch_page("hydraulic/ui/app_pages/export.py").run()
    assert reopened.multiselect[0].value == [manual_id]
    click(reopened, "Создать отчёт Word")
    assert not reopened.error, [error.value for error in reopened.error]
    assert has_scour_line(reopened.session_state["export_word"][1])
    assert profile_axes.get_ylim() == initial_limits and len(profile_axes.lines) == initial_lines

    reopened.multiselect[0].set_value(list(project.profiles)).run()
    assert not reopened.get("download_button")
    click(reopened, "Создать отчёт Word")
    assert not reopened.error, [error.value for error in reopened.error]
    assert has_scour_line(reopened.session_state["export_word"][1])
    report = Document(io.BytesIO(reopened.session_state["export_word"][1]))
    summary = report.tables[-3]
    assert summary.rows[1].cells[4].text == "0.123"
    assert summary.rows[2].cells[5].text == "—"
    assert summary.rows[3].cells[4].text == "—"

    reopened.switch_page("hydraulic/ui/app_pages/settings.py").run()
    assert not reopened.exception
    assert not reopened.sidebar.selectbox
    assert reopened.session_state["active_profile_id"] == manual_id
    assert reopened.text_input(key="cfg_ALTITUDE_SYSTEM").value == "БС77"
    assert reopened.color_picker(key="cfg_COLOR_water_line").value == "#123456"
    assert config.ALTITUDE_SYSTEM != "БС77"

    document["version"] = 99
    project_action(reopened, "open", text=json.dumps(document))
    assert reopened.error[0].value == "Не удалось открыть проект. Эта версия формата проекта не поддерживается."
    assert reopened.session_state["project_settings"]["ALTITUDE_SYSTEM"] == "БС77"
    assert reopened.session_state["project_profiles"] == project.profiles

    project_action(reopened, "create")
    assert "project_dialog" not in reopened.session_state
    assert reopened.session_state["project_settings"]["ALTITUDE_SYSTEM"] == DEFAULT_SETTINGS["ALTITUDE_SYSTEM"]
    assert not reopened.session_state["project_profiles"]
    assert reopened.title[0].value == "Проект"
    reopened.switch_page("hydraulic/ui/app_pages/project.py").run()
    assert load_project(save_project(reopened)).profiles == {}

    assert reopened.title[0].value == "Проект"
    reopened.file_uploader(key="project_page_profile_json_upload_2").upload(
        "Створ.json", json.dumps(manual).encode(), "application/json"
    ).run()
    click(reopened, "Добавить створы из JSON")
    assert not reopened.error
    assert len(reopened.session_state["project_profiles"]) == 1
    assert reopened.session_state["project_profiles"][reopened.session_state["active_profile_id"]]["points"] == manual["points"]


def test_legacy_excel_project_migrates_to_native_profiles():
    workbook = (ROOT / "example/example_profile.xlsx").read_bytes()
    document = {
        "format": "hydraulic-project", "version": 1, "settings": DEFAULT_SETTINGS,
        "workbook": {"name": "Старая книга.xlsx", "data": b64encode(workbook).decode()},
        "selected_sheet": "2",
    }
    project = load_project(json.dumps(document).encode())
    assert project.name == "Старая книга"
    assert project.profiles[project.selected_profile]["title"] == "Пример поперечного профиля №2"
    assert len(project.profiles) == 2


@pytest.mark.parametrize("data", [b"\xff", b"[1, 2]", b'{"format":"hydraulic-project","version":true}'])
def test_load_project_rejects_invalid_documents(data):
    with pytest.raises(ValueError):
        load_project(data)


def test_profile_copy_switch_and_delete():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    click(app, "Створ")
    click(app, "Новый створ")
    click(app, "Сохранить створ")
    original = app.session_state["active_profile_id"]
    assert app.sidebar.button(key="profile_select_-1").disabled
    click(app, "Дублировать створ")
    assert len(app.session_state["project_profiles"]) == 1
    click(app, "Сохранить створ")
    duplicate = app.session_state["active_profile_id"]
    assert duplicate != original
    assert app.session_state["project_profiles"][duplicate]["title"] == "Новый створ (копия)"
    assert app.sidebar.button(key="profile_select_1").disabled

    def title():
        return next(field for field in app.text_input if field.label == "Название створа")

    title().set_value("Копия")
    click(app, "‹")
    click(app, "Отмена")
    assert title().value == "Копия"
    assert app.session_state["active_profile_id"] == duplicate
    app.selectbox(key="profile_select").set_value(original).run()
    click(app, "Сохранить")
    assert title().value == "Новый створ"
    click(app, "›")
    assert title().value == "Копия"
    app.session_state["longitudinal_state"] = {
        "profiles": [original, duplicate], "stations": {duplicate: 1}, "results": {duplicate: 2},
    }
    click(app, "Удалить створ")
    click(app, "Отмена")
    assert duplicate in app.session_state["project_profiles"]
    click(app, "Удалить створ")
    click(app, "Удалить")
    assert app.session_state["active_profile_id"] == original
    assert app.session_state["longitudinal_state"] == {"profiles": [original], "stations": {}, "results": {}}
    click(app, "Удалить створ")
    click(app, "Удалить")
    assert not app.session_state["project_profiles"]
    assert app.session_state["active_profile_id"] is None


def test_profile_project_replacement_requires_explicit_discard():
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()
    click(app, "Створ")
    click(app, "Новый створ")
    project_action(app, "create")
    click(app, "Сохранить")
    click(app, "Отмена")
    assert len(app.session_state["project_profiles"]) == 1
    project_action(app, "create")
    click(app, "Заменить без сохранения")
    assert not app.session_state["project_profiles"]


def test_browser_download_does_not_confirm_file_write():
    import shutil
    import subprocess

    if not shutil.which("node"):
        pytest.skip("Для проверки браузерного кода нужен Node.js")
    source = (ROOT / "hydraulic/ui/project_menu.py").read_text()
    script = source[source.index("const pendingSaves"):source.index("export default function")]
    subprocess.run(["node", "--input-type=module"], input=script + """
        import assert from "node:assert/strict";
        const root = {append() {}};
        const file = {id: "1", text: "{}", filename: "project.json"};
        let clicked = false;
        globalThis.document = {createElement: () => ({click() {clicked = true}, remove() {}})};
        globalThis.setTimeout = () => {};
        pendingSaves.set(root, {id: file.id, handle: null});
        assert.equal(await saveFile(root, file), false);
        assert.ok(clicked);
        let closed = false;
        const handle = {createWritable: async () => ({write() {}, close() {closed = true}})};
        pendingSaves.set(root, {id: file.id, handle});
        assert.equal(await saveFile(root, file), true);
        assert.ok(closed);
    """, text=True, check=True)


def test_old_project_with_duplicate_names_can_be_opened_and_corrected():
    from hydraulic.profile_data import validate_profile_data

    profile = {
        "title": "Створ", "dh": 1.5, "points": [[0, 1], [1, 0], [2, 1]],
        "sectors": [{"name": "Пойма", "start_point": i, "end_point": i + 1,
                     "roughness": 0.04, "slope": 1} for i in range(2)],
        "probability": [[1, 2]], "design_water_level_index": 0,
    }
    data = dump_project(Project("Проект", DEFAULT_SETTINGS, {"a": profile}))
    restored = load_project(data).profiles["a"]
    with pytest.raises(ValueError, match="Пойма.*повторяется"):
        validate_profile_data(restored)
    restored["sectors"][1]["name"] = "Русло"
    assert validate_profile_data(restored)["dh"] == 1.5
