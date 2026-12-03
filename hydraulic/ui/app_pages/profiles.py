"""Создание и редактирование исходных параметров створов."""

import json

import pandas as pd
import streamlit as st
from pathvalidate import sanitize_filename

from hydraulic.profile_data import validate_profile_data
from hydraulic.ui.project_ui import add_project_profiles


def _edit_rows(key, rows, columns, *, show_index=False):
    frame = pd.DataFrame(rows, columns=columns.keys()).astype({
        name: dtype for name, (_, dtype) in columns.items()
    })
    config = {}
    for name, (label, dtype) in columns.items():
        if dtype == "Int64":
            config[name] = st.column_config.NumberColumn(label, step=1)
        else:
            config[name] = label
    result = st.data_editor(
        frame, key=key, num_rows="dynamic", hide_index=not show_index, column_config=config,
    )
    return result.astype(object).where(result.notna(), None).to_dict("records")


def _number_or_text(value: str) -> float | str:
    try:
        return float(value.replace(",", "."))
    except ValueError:
        return value


def _edit_profile(data: dict, key: str) -> dict:
    st.subheader("Общие данные")
    left, right = st.columns(2)
    with left:
        title = st.text_input("Название створа", data["title"])
        coords = st.text_input("Координаты створа", data["coords"])
        date = st.text_input("Дата съёмки", data["date"])
    with right:
        waterline = st.text_input(
            "Урез воды", str(data["waterline"]),
            help="Введите отметку уреза в метрах или текстовое обозначение.",
        )
        dh = st.number_input("Расчётный шаг, см", min_value=1.0, value=float(data["dh"]))

    st.subheader("Точки и расчётные участки")
    st.caption("Индексы точек начинаются с 0. При добавлении или удалении точек проверьте индексы в участках и ситуации.")
    points = _edit_rows(f"{key}_points", data["points"], {
        "x": ("Пикетаж, м", "Float64"),
        "y": ("Отметка, м", "Float64"),
    }, show_index=True)
    st.markdown("**Расчётные участки**")
    sectors = _edit_rows(f"{key}_sectors", data["sectors"], {
        "name": ("Название", "string"),
        "start_point": ("Начальная точка", "Int64"),
        "end_point": ("Конечная точка", "Int64"),
        "roughness": ("Шероховатость n", "Float64"),
        "slope": ("Уклон, ‰", "Float64"),
    })

    st.subheader("Обеспеченности и расходы")
    probabilities = _edit_rows(f"{key}_probability", [
        (str(label), flow, isinstance(label, str)) for label, flow in data["probability"]
    ], {
        "label": ("Обеспеченность, % или метка", "string"),
        "flow": ("Расход, м³/с", "Float64"),
        "text_label": ("Текстовая метка", "boolean"),
    }, show_index=True)
    design_index = st.number_input(
        "Индекс строки расчётного уровня высоких вод (РУВВ)",
        min_value=0, value=data["design_water_level_index"], step=1,
        help="Нумерация строк обеспеченностей начинается с 0.",
    )

    with st.expander("Границы и ситуация"):
        left, right = st.columns(2)
        with left:
            erosion_limit = st.number_input(
                "Отметка границы размыва, м",
                value=None if data["erosion_limit"] is None else float(data["erosion_limit"]),
            )
            limits = _edit_rows(f"{key}_erosion", [[x] for x in data["erosion_limit_coord"]], {
                "x": ("Пикетаж границы размыва, м", "Float64"),
            })
            st.caption("Укажите два пикетажа для одного интервала размыва или четыре для двух интервалов.")
        with right:
            top_limit = st.number_input(
                "Отметка верхней границы, м",
                value=None if data["top_limit"] is None else float(data["top_limit"]),
            )
            top_description = st.text_input("Подпись верхней границы", data["top_limit_description"])

        st.markdown("**Участки ситуации**")
        situation = _edit_rows(f"{key}_situation", data["situation"], {
            "type": ("Тип", "string"),
            "start_point": ("Начальная точка", "Int64"),
            "end_point": ("Конечная точка", "Int64"),
        })
        st.markdown("**Границы ситуации**")
        borders = _edit_rows(f"{key}_borders", data["situation_borders"], {
            "type": ("Тип", "string"),
            "point": ("Точка", "Int64"),
        })

    return {
        "title": title,
        "date": date,
        "coords": coords,
        "waterline": data["waterline"] if waterline == str(data["waterline"]) else _number_or_text(waterline),
        "dh": dh,
        "points": [[row["x"], row["y"]] for row in points],
        "sectors": sectors,
        "probability": [
            [row["label"] if row["text_label"] or row["label"] is None else _number_or_text(row["label"]), row["flow"]]
            for row in probabilities
        ],
        "design_water_level_index": design_index,
        "erosion_limit": erosion_limit,
        "erosion_limit_coord": [row["x"] for row in limits],
        "top_limit": top_limit,
        "top_limit_description": top_description,
        "situation": situation,
        "situation_borders": borders,
    }


def render_profiles() -> None:
    state = st.session_state
    st.header("Створы проекта")

    draft = state.get("new_profile_draft", False)
    if not draft and st.button("Новый створ"):
        state["new_profile_draft"] = draft = True
    if draft and st.button("Отменить создание створа"):
        state.pop("new_profile_draft", None)
        draft = False

    profile_id = None if draft else state["active_profile_id"]
    if draft:
        title = "Новый створ"
        data = validate_profile_data({
            "title": title,
            "dh": 5,
            "points": [[0, 2], [5, 0], [10, 2]],
            "sectors": [{"name": "Русло", "start_point": 0, "end_point": 2, "roughness": 0.04, "slope": 1.5}],
            "probability": [[1, 2.0]],
            "design_water_level_index": 0,
        })
        st.caption("Замените пример своими исходными данными, затем сохраните створ.")
    elif profile_id is None:
        st.info("Создайте створ или импортируйте данные через «Проект» → «Настройки проекта».")
        return
    else:
        data = state["project_profiles"][profile_id]
        title = data["title"]

    revision = state.get("profile_editor_revision", 0)
    key = f"profile_editor_{state.get('project_generation', 0)}_{profile_id}_{revision}"
    with st.form(key):
        payload = _edit_profile(data, key)
        if st.form_submit_button("Сохранить створ", type="primary"):
            try:
                updated = validate_profile_data(payload)
            except ValueError as exc:
                st.error(f"Не удалось сохранить створ: {exc}")
            else:
                if draft:
                    add_project_profiles([updated])
                    state.pop("new_profile_draft", None)
                else:
                    state["project_profiles"][profile_id] = updated
                state["profile_editor_revision"] = revision + 1
                st.toast("Створ сохранён.")
                st.rerun()

    if not draft:
        st.download_button(
            "Скачать JSON створа", data=json.dumps(data, ensure_ascii=False, indent=2),
            file_name=f"{sanitize_filename(title) or 'profile'}.json",
            mime="application/json", on_click="ignore",
        )


render_profiles()
