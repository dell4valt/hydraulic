"""Чертежи и отчёты текущего проекта."""

import tempfile
from functools import partial
from pathlib import Path

import streamlit as st
from docx import Document
from hydraulic.precision import display
from pathvalidate import sanitize_filename

from hydraulic import config
from hydraulic.deformation_profile import profile_scour
from hydraulic.profile_data import make_morfostvor
from hydraulic.report import generate_morfostvor_report
from hydraulic.report_lib import insert_summary_QV_tables
from hydraulic.ui.longitudinal_page import render_longitudinal
from hydraulic.ui.page_layout import page_heading
from hydraulic.ui.profile_export import render_export, render_sheet_format
from hydraulic.ui.project_ui import CALC_LABELS, calculation_signature, profile_calculation_signature


def word_report(keys, combined):
    previous = config.TEMP_DIR_NAME
    try:
        with tempfile.TemporaryDirectory(prefix="hydraulic_report_") as folder:
            output = Path(folder) / "report.docx"
            config.TEMP_DIR_NAME = str(Path(folder) / "images")
            calculated = []
            for key in keys:
                profile = make_morfostvor(profiles[key])
                profile.calculate()
                scour = profile_scour(key, profile, deformations.get(key), profiles, inputs)
                generate_morfostvor_report(profile, str(output), scour_line=scour.line)
                calculated.append(profile)
            if combined:
                insert_summary_QV_tables(calculated, str(output))
            return output.read_bytes()
    finally:
        config.TEMP_DIR_NAME = previous


def deformation_report(keys):
    document = Document()
    document.add_heading("Отчёт по деформациям", 0)
    document.add_paragraph(state["project_name"])
    methods = {
        "vsn": "ВСН 163-83",
        "mountain_1972": "Устойчивые аллювиальные русла горных рек, 1972",
        "reach_minimum": "По минимуму дна на участке",
    }
    for index, key in enumerate(keys):
        if index:
            document.add_page_break()
        source = profiles[key]
        params = deformations.get(key, {})
        profile = make_morfostvor(source)
        if params.get("vertical_method") == "mountain_1972":
            profile.calculate(levels_only=True)
        else:
            profile = None
        scour = profile_scour(key, profile, params, profiles, inputs)
        if not scour.line:
            raise ValueError(f"Створ «{source['title']}». Задайте линию размыва на странице «Деформации».")
        document.add_heading(source["title"], 1)
        document.add_paragraph(methods[params.get("vertical_method", "vsn")])
        bed = min(y for _, y in source["points"])
        minimum = min(y for _, y in scour.line)
        document.add_paragraph(f"Минимальная отметка дна — {display(bed, 'elevation')} м.")
        document.add_paragraph(f"Минимальная отметка линии размыва — {display(minimum, 'elevation')} м.")
        if scour.retreats is not None:
            for bank, retreat in zip(("левого", "правого"), scour.retreats):
                document.add_paragraph(f"Отступление {bank} берега — {display(retreat, 'station')} м.")
        document.add_heading("Профиль возможного размыва", 2)
        table = document.add_table(rows=1, cols=2)
        table.style = "Table Grid"
        table.cell(0, 0).text = "Пикетаж, м"
        table.cell(0, 1).text = "Отметка, м"
        for x, y in scour.line:
            cells = table.add_row().cells
            cells[0].text = display(x, "station")
            cells[1].text = display(y, "elevation")
    from io import BytesIO
    data = BytesIO()
    document.save(data)
    return data.getvalue()


def select_profiles():
    options = list(profiles)
    labels = {key: f"{i}. {profiles[key]['title']}" for i, key in enumerate(options, 1)}
    widget = f"export_selection_{generation}_{kind}"
    saved = state.setdefault("export_profile_choices", {})
    previous = saved.get(kind, state.get(widget, [state.get("active_profile_id")]))
    state[widget] = [key for key in previous if key in profiles]

    def remember_selection():
        saved[kind] = list(state[widget])

    selected = st.multiselect("Створы для экспорта", options, key=widget, format_func=labels.get,
                              placeholder="Выберите створы", on_change=remember_selection)
    saved[kind] = list(selected)
    if not selected:
        st.info("Выберите хотя бы один створ.")
        st.stop()
    return [key for key in options if key in selected]


def cross_figure(key, horizontal, vertical):
    profile = results[key]["calculated"]
    scour = profile_scour(key, profile, deformations.get(key), profiles, inputs)
    graph = profile.build_profile_figure(scour.line, scales=(horizontal, vertical))
    return graph.fig, graph.ax, graph.ax_bottom_overlay


state = st.session_state
generation = state.get("project_generation", 0)
profiles = state["project_profiles"]
actions = page_heading("Экспорт")
hydraulic = "Отчёт по гидравлике"
deformation = "Отчёт по деформациям"
longitudinal = "Продольный профиль"
cross = "Поперечный профиль"
sections = [hydraulic, deformation, longitudinal, cross]
def remember_section():
    state["export_last_section"] = state["export_tabs"]


if "export_tabs" not in state and state.get("export_last_section") in sections:
    state["export_tabs"] = state["export_last_section"]
tabs = st.tabs(sections, key="export_tabs", on_change=remember_section)
active = next((index for index, tab in enumerate(tabs) if tab.open), 0)
kind = sections[active]
with tabs[active]:
    if kind in (cross, longitudinal):
        toolbar = actions
        actions = toolbar.container(horizontal=True, width="content", vertical_alignment="center")
        slots = {ext: toolbar.empty() for ext in ("PDF", "DXF")}
        for ext, slot in slots.items():
            slot.button(f"Скачать {ext}", key=f"pending_{ext}", disabled=True,
                        help="Сначала подготовьте DXF и PDF.")

    if not profiles:
        st.info("Добавьте створы на странице «Створ» или импортируйте их через меню «Проект».")
        st.stop()

    if kind != longitudinal:
        keys = select_profiles()

    if kind in (cross, longitudinal):
        summary = st.empty()
        parameters = st.container(border=True)
        with parameters:
            st.subheader("Параметры экспорта")
            word = kind == longitudinal and st.radio("Формат", ["PDF и DXF", "Word"], horizontal=True) == "Word"
            render_sheet_format(word=word)

    def show_files(result):
        if not result:
            return
        filename, pdf, dxf, rows = result
        for ext, data, mime in (("PDF", pdf, "application/pdf"), ("DXF", dxf, "image/vnd.dxf")):
            slots[ext].download_button(
                f"Скачать {ext}", data, f"{filename}.{ext.lower()}", mime=mime,
                key=f"download_{generation}_{kind}_{ext}", on_click="ignore",
            )
        with summary.expander(f"Подготовленные профили ({len(rows)})"):
            for row in rows:
                st.caption(row)

    if kind == longitudinal:
        if word:
            for slot in slots.values():
                slot.empty()
        show_files(render_longitudinal(export=True, word=word, actions=actions, parameters=parameters))
        st.stop()

    settings = state["project_settings"]
    deformations = state.get("project_deformations", {})
    stations = state.get("longitudinal_state", {})
    inputs = {name: stations[name] for name in ("profiles", "stations", "slopes") if name in stations}
    signature = calculation_signature([state["project_name"], list(profiles.items()), settings, deformations, inputs, keys])

    if kind in (hydraulic, deformation):
        combined = len(keys) > 1
        title = state["project_name"] if combined else profiles[keys[0]]["title"]
        if kind == hydraulic:
            st.caption("Перед созданием отчёта выбранные створы будут рассчитаны по параметрам проекта."
                       + (" В конце отчёта будут сводные таблицы." if combined else ""))
        else:
            st.caption("В отчёт войдут отметки дна, координаты линии размыва и рассчитанные отступления берегов.")
        request = (generation, signature, kind)
        if actions.button("Создать отчёт Word", type="primary"):
            try:
                with st.spinner("Подготовка отчёта…"):
                    data = word_report(keys, combined) if kind == hydraulic else deformation_report(keys)
                    state["export_word"] = (request, data)
            except Exception as error:
                st.error(f"Не удалось создать отчёт. {error}")
                st.stop()
        result = state.get("export_word")
        if result and result[0] == request:
            st.download_button("Скачать отчёт Word", result[1],
                               file_name=f"{sanitize_filename(title)[:100]}_{kind}.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                               on_click="ignore")
        st.stop()

    results = state.setdefault("calculation_results_by_source", {})
    signatures = {key: profile_calculation_signature(profiles[key], settings) for key in keys}
    failed = state.get("automatic_recalculation_failed_key")
    pending = [key for key in keys if results.get(key, {}).get("calculation_key") != signatures[key]
               or signatures[key] == failed]
    if actions.button("Рассчитать уровни", icon=":material/calculate:"):
        with st.spinner("Расчёт выбранных створов…"):
            for key in pending.copy():
                source = profiles[key]
                try:
                    profile = make_morfostvor(source)
                    profile.calculate()
                    results[key] = {
                        "source_key": key, "calculation_key": signatures[key], "calculated": profile,
                        "context": {"profile_name": source["title"], "calc_type_label": CALC_LABELS[settings["CALC_TYPE"] - 1],
                                    "shezi_type": settings["SHEZI_TYPE"]},
                    }
                    if signatures[key] == failed:
                        state.pop("automatic_recalculation_failed_key", None)
                    pending.remove(key)
                except Exception as error:
                    st.error(f"Створ «{source['title']}» — {error}")
    if pending:
        st.info("Нажмите «Рассчитать уровни». Требуется расчёт для створов — "
                + ", ".join(profiles[key]["title"] for key in pending))
        st.stop()

    st.caption(f"Расчёт актуален для всех выбранных створов ({len(keys)}). Порядок листов соответствует проекту.")
    limits = [results[key]["calculated"].fig_profile.ax.viewLim for key in keys]
    spans = max(box.width for box in limits), max(box.height for box in limits)
    jobs = [(f"Поперечный профиль · {profiles[key]['title']}", partial(cross_figure, key)) for key in keys]
    title = jobs[0][0] if len(jobs) == 1 else "Поперечные профили"
    show_files(render_export(actions, "cross", signature, title, spans, drawings=jobs, parameters=parameters))
