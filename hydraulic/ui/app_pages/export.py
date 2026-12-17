"""Чертежи и отчёты текущего проекта."""

import tempfile
from functools import partial
from pathlib import Path

import streamlit as st
from pathvalidate import sanitize_filename

from hydraulic import config
from hydraulic.deformation_profile import profile_scour
from hydraulic.profile_data import make_morfostvor
from hydraulic.ui import notifications as notify
from hydraulic.ui.page_layout import page_heading
from hydraulic.ui.project_ui import CALC_LABELS, calculation_signature, profile_calculation_signature


def word_report(keys, combined):
    from hydraulic.report import generate_morfostvor_report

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
                from hydraulic.report_lib import insert_summary_QV_tables

                insert_summary_QV_tables(calculated, str(output))
            return output.read_bytes()
    finally:
        config.TEMP_DIR_NAME = previous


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
        notify.info("Выберите хотя бы один створ.")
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
        from hydraulic.ui.profile_export import render_export, render_sheet_format

        toolbar = actions
        actions = toolbar.container(horizontal=True, width="content", vertical_alignment="center")
        formats = ("PDF", "DXF", "PNG") if kind == longitudinal else ("PDF", "DXF")
        slots = {ext: toolbar.empty() for ext in formats}
        for ext, slot in slots.items():
            slot.button(f"Скачать {ext}", key=f"pending_{ext}", disabled=True,
                        help="Выберите створы и уровни с отметками." if ext == "PNG" else "Сначала подготовьте DXF и PDF.")

    if not profiles:
        notify.info("Добавьте створы на странице «Створ» или импортируйте их через меню «Проект».")
        st.stop()

    if kind != longitudinal:
        keys = select_profiles()
    if kind == cross:
        calculation_status = st.container(gap="xsmall")

    if kind in (cross, longitudinal):
        progress = st.container(gap=None)
        summary = st.empty()
        parameters = st.container(border=True)
        with parameters:
            st.subheader("Параметры экспорта")
            render_sheet_format("longitudinal" if kind == longitudinal else "cross")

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
        from hydraulic.ui.longitudinal_page import render_longitudinal

        show_files(render_longitudinal(export=True, actions=actions, parameters=parameters, progress=progress, png_slot=slots["PNG"]))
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
            st.caption("В отчёт войдут графики, исходные данные, расчёты по выбранной методике и таблицы деформаций.")
        request = (generation, signature, kind)
        if actions.button("Создать отчёт Word", type="primary"):
            try:
                with notify.busy("Подготавливается отчёт…", target=actions):
                    if kind == hydraulic:
                        data = word_report(keys, combined)
                    else:
                        from hydraulic.deformation_report import generate_deformation_report

                        data = generate_deformation_report(state["project_name"], keys, profiles, deformations, inputs)
                    state["export_word"] = (request, data)
            except Exception as error:
                notify.error(f"Не удалось создать отчёт. {notify.reason(error)}")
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
    failures = []
    if actions.button("Рассчитать уровни", icon=":material/calculate:", disabled=not pending):
        with notify.busy("Выполняется расчёт уровней…", target=actions):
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
                        state.pop("calculation_failure", None)
                    pending.remove(key)
                except Exception as error:
                    failures.append(f"«{source['title']}» — {notify.reason(error)}")
    if failures:
        notify.level_errors(failures, target=calculation_status)
        st.stop()
    if pending:
        notify.info("Рассчитайте уровни для створов «" + "», «".join(profiles[key]["title"] for key in pending)
                    + "».", target=calculation_status)
        st.stop()

    notify.status(f"Расчёт актуален для всех выбранных створов ({len(keys)}). Порядок листов соответствует проекту.",
                  target=calculation_status)
    # Для предложения масштаба достаточно габаритов без хранения Figure.
    style_key = calculation_signature(settings)
    for key in keys:
        result = results[key]
        if result.get("span_style") != style_key:
            box = result["calculated"].build_profile_figure().ax.viewLim
            result["span"] = box.width, box.height
            result["span_style"] = style_key
    spans = tuple(max(results[key]["span"][axis] for key in keys) for axis in (0, 1))
    jobs = [(f"Поперечный профиль · {profiles[key]['title']}", partial(cross_figure, key)) for key in keys]
    title = jobs[0][0] if len(jobs) == 1 else "Поперечные профили"
    show_files(render_export(actions, "cross", signature, title, spans, drawings=jobs, parameters=parameters, progress=progress))
