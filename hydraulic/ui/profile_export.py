"""Общие настройки и скачивание масштабных чертежей."""

from contextlib import closing
from datetime import date
from importlib.util import find_spec
from math import floor, log10

import streamlit as st
from matplotlib import pyplot as plt
from pathvalidate import sanitize_filename

from hydraulic import config


def suggested_scale(span, size):
    target = max(1, span * 1000 / size)
    power = 10 ** floor(log10(target))
    return next(round(power * n) for n in (1, 2, 2.5, 5, 10) if round(power * n) >= target)


def render_sheet_format(*, word=False):
    state = st.session_state
    setting = "LONGITUDINAL_SHEET_FORMAT" if word else "EXPORT_SHEET_FORMAT"
    formats = config.LONGITUDINAL_SHEET_FORMATS if word else config.EXPORT_SHEET_FORMATS
    widget = f"sheet_{state.get('project_generation', 0)}_{setting}"

    def save_format():
        state["project_settings"][setting] = state[widget]
        state["profile_project_changed"] = True

    st.selectbox(
        "Формат листа", list(formats), index=list(formats).index(state["project_settings"][setting]),
        format_func=lambda name: f"{name} · %d × %d мм" % formats[name],
        key=widget, on_change=save_format,
    )
    if word:
        st.caption("Формат применяется при разбивке продольного профиля на листы.")
    else:
        st.caption("Формат общий для обоих профилей. Ширина листа при необходимости увеличивается кратно.")


def render_export(actions, key, signature=None, title=None, spans=None, build=None, *, parameters, drawings=None):
    base = st.session_state["project_settings"]["EXPORT_SHEET_FORMAT"]
    width, height = config.EXPORT_SHEET_FORMATS[base]
    if not spans:
        if not st.session_state["project_profiles"]:
            st.info("Добавьте створы в проект, чтобы подготовить чертёж.")
        elif key == "longitudinal":
            st.info("Выберите минимум два створа с разными расстояниями и уровень с отметками.")
        else:
            st.info("Нажмите «Рассчитать», чтобы экспортировать актуальный поперечный профиль.")
        return
    if find_spec("gostdxf") is None:
        st.info("Для экспорта с рамкой ГОСТ нужен Python 3.14 или новее и библиотека gostdxf.")
        return
    project = st.session_state["project_name"]
    prefix = f"export_{st.session_state.get('project_generation', 0)}_{key}"
    state = st.session_state
    saved = state["project_export_options"]

    def remember(name, widget_key):
        options = state["project_export_options"]
        value = state[widget_key]
        if value is None:
            options.pop(name, None)
        else:
            options[name] = value.isoformat() if name == "issue_date" else value
        state["profile_project_changed"] = True

    def parameter(name, default):
        widget_key = f"{prefix}_{name}_{default}"
        return dict(key=widget_key, value=saved.get(name, default),
                    on_change=remember, args=(name, widget_key))

    with parameters:
        st.markdown(
            "**Масштаб**",
            help="Масштабы поперечных и продольных профилей сохраняются отдельно. Основная надпись общая для проекта.",
            width="content",
        )
        left, right = st.columns(2)
        horizontal = left.number_input(
            "По горизонтали, 1 : N", 1, **parameter(f"{key}_x", suggested_scale(spans[0], min(300, width - 150))),
        )
        vertical = right.number_input(
            "По вертикали, 1 : N", 1, **parameter(f"{key}_y", suggested_scale(spans[1], min(130, max(15, height - 200)))),
        )
        st.caption(f"1 см на листе соответствует {horizontal} см по горизонтали "
                   f"и {vertical} см по вертикали на местности.")
        scale_notes = st.container(gap="xsmall")
        forms = (config.EXPORT_FIRST_FORM, config.EXPORT_NEXT_FORM)
        fields = {}
        jobs = drawings or [(title, build)]
        with st.expander("Основная надпись", expanded=False):
            st.caption(f"Первый лист — форма {forms[0]}, последующие — форма {forms[1]}. Изменить можно в «Настройки → Оформление».")
            columns = st.columns(2)
            for index, (name, label, default) in enumerate((
                ("project_name", "Наименование проекта", project),
                ("document_type", "Вид работ", "Инженерно-гидрометеорологические изыскания"),
                ("document_name", "Наименование чертежа", title),
                ("organization", "Организация", ""),
                ("shifr", "Обозначение документа (ШИФР)", ""),
                ("stage", "Стадия", "И"),
                ("city", "Город", ""),
                ("year", "Год", ""),
                ("author", "Разработал", ""),
                ("reviewer", "Проверил", ""),
            )):
                fields[name] = columns[index % 2].text_input(label, **parameter(name, default))
            date_key = f"{prefix}_issue_date"
            issue_date = st.date_input(
                "Дата", value=date.fromisoformat(saved["issue_date"]) if saved.get("issue_date") else None,
                format="DD.MM.YYYY", key=date_key, on_change=remember, args=("issue_date", date_key),
            )
            first, continuous = st.columns(2)
            fields["page"] = first.number_input("Номер первого листа", 1, **parameter("page", 1))
            fields["pages_total"] = fields["page"] + len(jobs) - 1
            fields["page_continuous"] = continuous.number_input(
                "Сквозной номер первого листа", min_value=1, step=1,
                placeholder="Без сквозной нумерации",
                help="Номер в правом верхнем углу рамки. На каждом следующем листе увеличивается на 1. "
                     "Чтобы отключить нумерацию, очистите поле.",
                **parameter("page_continuous", None),
            )
    request = (prefix, signature, base, forms, horizontal, vertical, issue_date, fields.copy(), tuple(name for name, _ in jobs))
    result_key = "prepared_profile_export"
    fit_key = f"{prefix}_vertical_fit"
    if state.get(fit_key, {}).get("request") != request:
        state[fit_key] = {"request": request, "scales": {}}
    fit = state[fit_key]
    overrides = fit["scales"]

    def show_proposal():
        index, candidate, reason = fit["proposal"]
        st.warning(reason)
        st.write(f"Для листа № {fields['page'] + index} подходит вертикальный масштаб 1:{candidate}. "
                 "Горизонтальный масштаб и остальные листы сохранятся.")
        if st.button(f"Применить 1:{candidate} только к этому профилю и подготовить файлы",
                     key=f"{prefix}_apply_{index}_{candidate}"):
            overrides[index] = candidate
            fit.pop("proposal")
            fit["retry"] = True
            st.rerun()

    if overrides:
        scale_notes.markdown("**Изменённые вертикальные масштабы**")
        for index, value in sorted(overrides.items()):
            name = jobs[index][0]
            with scale_notes.container(horizontal=True, vertical_alignment="center", gap="xsmall"):
                st.caption(f"Лист № {fields['page'] + index} · {name} · по вертикали 1:{value}", width="content")
                if st.button(
                    "", icon=":material/restart_alt:", type="tertiary",
                    help=f"Вернуть общий вертикальный масштаб 1:{vertical} для «{name}»",
                    key=f"{prefix}_reset_fit_{index}",
                ):
                    overrides.pop(index)
                    fit.pop("proposal", None)
                    state.pop(result_key, None)
                    st.rerun()

    prepare = actions.button("Подготовить DXF и PDF", type="primary", key=f"{prefix}_prepare")
    if prepare or fit.pop("retry", False):
        from hydraulic.profile_export import FrameText, SheetHeightError, export_sheets, fitting_vertical_scale

        fit.pop("proposal", None)
        state.pop(result_key, None)
        authors = {}
        stamp_date = issue_date.strftime("%d.%m.%y") if issue_date else ""
        for row, name, job in ((6, "author", "Разраб."), (5, "reviewer", "Проверил")):
            person = fields.pop(name)
            if person.strip():
                authors[row] = (job, person, "", stamp_date)

        def sheets():
            for index, (name, builder) in enumerate(jobs):
                stamp = fields.copy()
                stamp["page"] += index
                if stamp["page_continuous"] is not None:
                    stamp["page_continuous"] += index
                if "document_name" not in saved:
                    stamp["document_name"] = name
                figure, axis, footer = builder(horizontal, overrides.get(index, vertical))
                try:
                    yield name, figure, axis, footer, FrameText(**stamp, authors_table=authors)
                finally:
                    plt.close(figure)

        try:
            with st.spinner("Подготовка чертежей…"), closing(sheets()) as as_pages:
                state[result_key] = (request, export_sheets(as_pages, horizontal, vertical, base,
                                                            vertical_overrides=overrides))
        except SheetHeightError as error:
            index = error.index
            if key != "cross" or index is None:
                st.error(str(error))
                return
            try:
                with st.spinner("Подбор вертикального масштаба…"):
                    candidate = fitting_vertical_scale(jobs[index][1], horizontal, overrides.get(index, vertical),
                                                       base, forms[0 if index == 0 else 1])
            except Exception as problem:
                st.error(f"{error} Не удалось подобрать масштаб. {problem}")
                return
            if candidate is None:
                st.error(f"{error} Выберите более высокий лист.")
                return
            fit["proposal"] = (index, candidate, str(error))
        except Exception as error:
            st.error(f"Не удалось подготовить чертежи. {error}")
            return

    if "proposal" in fit:
        show_proposal()
        return
    result = state.get(result_key)
    if result and result[0] == request:
        sizes, dxf, pdf = result[1]
        filename = sanitize_filename(f"{project}_{title}")[:100]
        rows = [
            f"{name} · {base.split(',')[0]}×{multiplier} · {w}×{h} мм"
            for (name, _), (w, h, multiplier) in zip(jobs, sizes)
        ]
        return filename, pdf, dxf, rows
