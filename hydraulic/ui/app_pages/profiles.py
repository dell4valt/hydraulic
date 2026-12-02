"""Создание и редактирование исходных параметров створов."""

import json

import streamlit as st
from pathvalidate import sanitize_filename

from hydraulic.profile_data import validate_profile_data
from hydraulic.ui.project_ui import add_project_profiles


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

    st.subheader(title)
    text = json.dumps(data, ensure_ascii=False, indent=2)
    with st.form(f"profile_editor_{profile_id}"):
        payload = st.text_area(
            "Параметры створа (JSON)", value=text, height=490,
            key=f"profile_json_{profile_id}",
            help="Точки задаются парами [пикетаж, отметка], обеспеченности парами [обеспеченность, расход]. "
            "Расчётный шаг dh указывается в сантиметрах. Индексы начинаются с 0.",
        )
        if st.form_submit_button("Сохранить створ", type="primary"):
            try:
                updated = validate_profile_data(json.loads(payload))
            except (ValueError, RecursionError) as exc:
                st.error(f"Не удалось сохранить створ: {exc}")
            else:
                if draft:
                    add_project_profiles([updated])
                    state.pop("new_profile_draft", None)
                else:
                    state["project_profiles"][profile_id] = updated
                st.toast("Створ сохранён.")
                st.rerun()

    if not draft:
        st.download_button(
            "Скачать JSON створа", data=text, file_name=f"{sanitize_filename(title) or 'profile'}.json",
            mime="application/json", on_click="ignore",
        )


render_profiles()
