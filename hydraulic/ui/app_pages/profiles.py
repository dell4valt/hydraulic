"""Создание и редактирование исходных параметров створов."""

from bisect import bisect_right
from copy import deepcopy
from datetime import date, datetime
from functools import partial
from math import isfinite

import pandas as pd
import streamlit as st

from hydraulic.precision import COLUMNS, display, fmt
from hydraulic.longitudinal import station_distance, water_surface_slopes
from hydraulic.models import SituationSector
from hydraulic.profile_data import make_morfostvor, validate_profile_data
from hydraulic.profile_validation import is_index, is_number, validate_profile_sectors
from hydraulic.roughness import ROUGHNESS_REFERENCE, ROUGHNESS_SCALE
from hydraulic.ui.page_layout import page_heading
from hydraulic.ui.profile_json_links import render_profile_json_links
from hydraulic.ui.profile_location import select_profile_location
from hydraulic.ui.profile_point_click import read_profile_click
from hydraulic.ui.profile_points import (
    check_profile_points, delete_profile_points, insert_profile_point, move_profile_points,
)
from hydraulic.ui.profile_situation import bank_type, situation_name, situation_types
from hydraulic.ui.profile_preview import render_profile_preview
from hydraulic.ui.situation_shortcuts import situation_cancelled
from hydraulic.ui.roughness_table import select_roughness_row
from hydraulic.ui.project_ui import add_project_profiles, delete_project_profile, mark_profiles_changed


_SECTOR_MODE_ICONS = {
    "Добавить участок": "add",
    "Редактировать": "edit",
}
_SITUATION_MODE_ICONS = {
    "Добавить": "add",
    "Редактировать": "edit",
    "Бровка": "flag",
    "Произвольная линия": "horizontal_rule",
}
_SECTOR_TOOLBAR_STYLE = """
<style>
.st-key-chart_scope [data-testid="stMarkdownContainer"] p {
    font-size: 0.875rem;
}
.st-key-chart_delete_action button:enabled {
    color: #b91c1c;
    border-color: color-mix(in srgb, #b91c1c 45%, transparent);
}
.st-key-chart_delete_action button:enabled:hover {
    background-color: color-mix(in srgb, #b91c1c 7%, transparent);
}
.st-key-chart_delete_action button[data-testid] {
    width: 2.5rem;
    height: 2.5rem;
    padding: 0;
    gap: 0;
}
.st-key-chart_delete_action button kbd { display: none; }
.st-key-chart_delete_action button [data-testid="stMarkdownContainer"] {
    position: absolute;
    width: 1px;
    height: 1px;
    overflow: hidden;
    clip-path: inset(50%);
}
.st-key-chart_sector_history { gap: 0; flex-wrap: nowrap; }
.st-key-chart_sector_history button { position: relative; }
.st-key-chart_sector_history .stElementContainer:has(button:is(:hover, :focus-visible)) { z-index: 2; }
.st-key-chart_sector_history .stElementContainer + .stElementContainer { margin-inline-start: -1px; }
.st-key-chart_sector_history .stElementContainer:first-child button:first-of-type {
    border-start-end-radius: 0;
    border-end-end-radius: 0;
}
.st-key-chart_sector_history .stElementContainer:last-child button:first-of-type {
    border-start-start-radius: 0;
    border-end-start-radius: 0;
}
:is(.st-key-chart_sector_toolbar, .st-key-chart_situation_toolbar, .st-key-chart_sector_history, .st-key-sector_slope_field)
    button[data-variant="segmented_control"] {
    position: relative;
    overflow: visible;
}
:is(.st-key-chart_sector_toolbar, .st-key-chart_situation_toolbar, .st-key-chart_sector_history, .st-key-sector_slope_field)
    button[data-variant="segmented_control"]
    [data-testid="stMarkdownContainer"],
.st-key-sector_roughness_field button[data-testid="stPopoverButton"]
    [data-testid="stMarkdownContainer"] {
    position: absolute;
    top: calc(100% + 0.3rem);
    left: 50%;
    transform: translateX(-50%);
    width: max-content;
    max-width: none;
    white-space: nowrap;
    overflow: visible;
    padding: 0.25rem 0.5rem;
    border-radius: 0.3rem;
    background: #303640;
    color: white;
    font-size: 0.8rem;
    opacity: 0;
    pointer-events: none;
    z-index: 2;
}
:is(.st-key-chart_sector_toolbar, .st-key-chart_situation_toolbar, .st-key-chart_sector_history, .st-key-sector_slope_field)
    button[data-variant="segmented_control"]:is(:hover, :focus-visible)
    [data-testid="stMarkdownContainer"],
.st-key-sector_roughness_field button[data-testid="stPopoverButton"]:is(:hover, :focus-visible)
    [data-testid="stMarkdownContainer"] { opacity: 1; }
.st-key-chart_sector_history .stElementContainer:hover button:disabled [data-testid="stMarkdownContainer"] {
    opacity: 1;
}
[data-testid="stPopoverBody"][aria-label="Подобрать коэффициент шероховатости n по таблице"] {
    width: min(44rem, calc(100vw - 2rem));
    max-width: calc(100vw - 2rem);
}
:is(.st-key-sector_slope_field, .st-key-sector_roughness_field) { position: relative; }
:is(.st-key-sector_slope_field, .st-key-sector_roughness_field)
    :is([data-testid="stNumberInputStepDown"], [data-testid="stNumberInputStepUp"]) {
    display: none;
}
:is(.st-key-sector_slope_field, .st-key-sector_roughness_field) [data-testid="stNumberInputField"] {
    padding-inline-end: 2.5rem;
}
.st-key-sector_slope_field .stElementContainer:has([data-testid="stButtonGroup"]),
.st-key-sector_roughness_field > :is([data-testid="stPopover"], :has([data-testid="stPopover"])) {
    position: absolute;
    inset-inline-end: .125rem;
    bottom: .125rem;
    width: auto;
    z-index: 1;
}
.st-key-sector_slope_field button[data-variant="segmented_control"],
.st-key-sector_roughness_field button[data-testid="stPopoverButton"] {
    display: flex;
    align-items: center;
    justify-content: center;
    border: 0;
    background: transparent;
    height: 2.25rem;
    min-height: 2.25rem;
    width: 2.25rem;
    padding: 0;
}
.st-key-sector_roughness_field button[data-testid="stPopoverButton"] > div {
    margin-inline: 0;
}
.st-key-sector_roughness_field button[data-testid="stPopoverButton"] > div > [aria-hidden="true"] {
    display: none;
}
:is(.st-key-sector_slope_field, .st-key-sector_roughness_field) button [data-testid="stIconMaterial"] {
    width: 1rem;
    height: 1rem;
    font-size: 1rem;
}
.st-key-sector_slope_field button[data-variant="segmented_control"]:enabled,
.st-key-sector_roughness_field button[data-testid="stPopoverButton"]:enabled {
    color: var(--st-text-color, #1e293b);
}
.st-key-sector_slope_field button[data-variant="segmented_control"]:is(:hover, [data-hovered]),
.st-key-sector_roughness_field button[data-testid="stPopoverButton"]:is(:hover, [data-hovered]) {
    background: transparent;
    color: var(--st-text-color, #1e293b);
    border-color: transparent;
}
.st-key-sector_roughness_field button[data-testid="stPopoverButton"] { position: relative; overflow: visible; }
.st-key-sector_slope_field .stElementContainer:hover button:disabled [data-testid="stMarkdownContainer"] {
    opacity: 1;
}
:is(.st-key-chart_sector_toolbar, .st-key-chart_situation_toolbar, .st-key-chart_sector_history)
    button[data-variant="segmented_control"] [data-testid="stMarkdownContainer"] {
    top: auto !important;
    bottom: calc(100% + 0.3rem);
}
.st-key-chart_fields :is([data-testid="stNumberInputStepDown"], [data-testid="stNumberInputStepUp"]) {
    display: none;
}
.st-key-chart_insert_top_limit [data-testid="stVegaLiteChart"] svg.marks {
    cursor: crosshair;
}
</style>
"""


_CHART_TEXT_WIDTH = 208
_CHART_NUMBER_WIDTH = 144


def _chart_fields(parent=st):
    """Одна строка параметров под инструментами, с переносом на узком экране."""
    return parent.container(key="chart_fields", horizontal=True, vertical_alignment="bottom", gap="xsmall")


def _chart_delete_button(parent, label, key, *, disabled=False, help_text=None):
    """Кнопка удаления в строке параметров выбранного объекта."""
    return parent.container(key="chart_delete_action", width="content").button(
        label, icon=":material/delete:", key=key, shortcut="Delete", disabled=disabled,
        help=help_text or f"{label} (Delete)",
    )


def _edit_rows(key, rows, columns, *, show_index=False):
    frame = pd.DataFrame(rows, columns=columns.keys()).astype({
        name: dtype for name, (_, dtype) in columns.items()
    })
    config = {}
    for name, (label, dtype) in columns.items():
        if dtype == "Float64" and name in COLUMNS:
            config[name] = st.column_config.NumberColumn(label, format=fmt(COLUMNS[name]))
        elif dtype == "Int64":
            config[name] = st.column_config.NumberColumn(label, step=1)
        else:
            config[name] = label
    result = st.data_editor(
        frame, key=key, num_rows="dynamic", hide_index=not show_index, column_config=config,
    )
    return result.astype(object).where(result.notna(), None).to_dict("records")


def _table_draft(key: str, table: str, rows: list) -> dict:
    state_key = f"profile_{table}_table_draft"
    state = st.session_state
    draft = state.get(state_key)
    if draft is None or draft["key"] != key or (
        draft["editor_key"] not in state and not draft.pop("pending", False)
    ):
        draft = {"key": key, "editor_key": f"{key}_{table}", "rows": rows, "revision": 0}
        state[state_key] = draft
    return draft


def _number_or_text(value: str | None) -> float | str | None:
    if value is None:
        return None
    try:
        number = float(value.replace(",", "."))
    except ValueError:
        return value
    return number if isfinite(number) else value


def _edit_survey_date(value: str, key: str) -> str:
    saved_date = None
    if value:
        try:
            saved_date = datetime.fromisoformat(value.strip()).date()
        except ValueError:
            try:
                saved_date = datetime.strptime(value.strip(), "%d.%m.%Y").date()
            except ValueError:
                st.caption(f"Дата в исходных данных: {value}")
    selected = st.date_input(
        "Дата съёмки", value=saved_date, min_value=date.min, max_value=date.max, format="DD.MM.YYYY", key=key,
    )
    if selected == saved_date:
        return value
    return selected.strftime("%d.%m.%Y") if selected else ""


def _edit_probabilities(data: dict, key: str) -> tuple[list, int | None]:
    st.subheader("Обеспеченности и расходы")
    st.caption("Отметьте одну строку для расчётного уровня высоких вод (РУВВ).")
    state = st.session_state
    draft_key = "profile_probability_draft"
    draft = state.get(draft_key)
    if draft is None or draft["profile_key"] != key or (
        draft["editor_key"] not in state and not draft.pop("pending", False)
    ):
        rows = [
            {"label": str(label), "flow": flow, "ruvv": index == data["design_water_level_index"]}
            for index, (label, flow) in enumerate(data["probability"])
        ]
        draft = {"profile_key": key, "editor_key": f"{key}_probability", "rows": rows, "revision": 0}
    state[draft_key] = draft

    editor_key = draft["editor_key"]
    rows = _edit_rows(editor_key, draft["rows"], {
        "label": ("Обеспеченность (%) или метка", "string"),
        "flow": ("Расход, м³/с", "Float64"),
        "ruvv": ("РУВВ", "boolean"),
    }, show_index=True)
    selected = [index for index, row in enumerate(rows) if row["ruvv"]]
    if len(selected) > 1:
        deleted = set(state[editor_key]["deleted_rows"])
        remaining = [row for index, row in enumerate(draft["rows"]) if index not in deleted]
        previous = next((index for index, row in enumerate(remaining) if row["ruvv"]), None)
        chosen = next(index for index in reversed(selected) if index != previous)
        for index, row in enumerate(rows):
            row["ruvv"] = index == chosen
        revision = draft["revision"] + 1
        state[draft_key] = {
            "profile_key": key, "editor_key": f"{key}_{revision}_probability", "rows": rows, "revision": revision,
            "pending": True,
        }
        st.rerun()

    probabilities = [[_number_or_text(row["label"]), row["flow"]] for row in rows]
    return probabilities, selected[0] if selected else None


def _line_fields(fields, line, key, *, disabled=False):
    updated = {"description": fields.text_input(
        "Описание линии", value=line.get("description", ""), key=f"{key}_description", width=184, disabled=disabled,
    ).strip()}
    for field, label in (("elevation", "Отметка, м"), ("start_x", "Начальный пикетаж, м"),
                         ("end_x", "Конечный пикетаж, м")):
        updated[field] = fields.number_input(
            label, value=float(line[field]) if is_number(line.get(field)) else None, key=f"{key}_{field}",
            format=fmt(COLUMNS[field]), width=_CHART_NUMBER_WIDTH, disabled=disabled,
        )
    return updated


def _valid_line(line):
    if all(is_number(line[field]) for field in ("elevation", "start_x", "end_x")) and line["start_x"] < line["end_x"]:
        return True
    st.error("Укажите отметку и два пикетажа. Конечный пикетаж должен быть больше начального.")
    return False


def _edit_top_limits(preview, points, top_limits, limits_key, view_key, toolbar, panel, show_selection) -> dict | None:
    state = st.session_state
    placement_key = f"{view_key}_top_limit_placement"

    revision = state.get(f"{view_key}_situation_selection", 0)
    selection = f"{view_key}_limit_selected_{revision}"
    method = f"{view_key}_limit_method"
    pending = f"{view_key}_limit_pick"
    picked = state.pop(pending, None)
    if is_index(picked, len(top_limits)):
        state[method] = "Редактировать"
        state[selection] = picked

    def chart(*, editing=False, selected=None, anchor=None):
        valid = [point for point in points if all(is_number(point[field]) for field in ("x", "y"))]
        with st.container(key="chart_edit_top_limit" if editing else "chart_insert_top_limit"):
            preview(insert_points=True, top_limit_anchor=anchor, selected_limit=selected,
                    key=f"{view_key}_chart_insert_top_limit")
            if not valid:
                return None
            event = read_profile_click(
                valid, key=f"{limits_key}_click_{revision}_{editing}_{bool(anchor)}", free=True,
                anchor=anchor, lines=top_limits, editing=editing, selected=selected,
            )
        if event and is_index(event.get("pick"), len(top_limits)):
            state[pending] = event["pick"]
            st.rerun()
        return event

    mode = toolbar.segmented_control(
        "Действие с линией", ["Добавить", "Редактировать"],
        default=None if method in state else "Добавить", required=True,
        format_func=lambda label: f":material/{'add' if label == 'Добавить' else 'edit'}: {label}",
        key=method, label_visibility="collapsed", wrap=True,
    )
    if mode == "Редактировать":
        state.pop(placement_key, None)
        fields = _chart_fields(panel)
        selected = fields.selectbox(
            "Произвольная линия", range(len(top_limits)), index=None,
            placeholder="Выберите линию" if top_limits else "Нет линий",
            format_func=lambda i: f"{i + 1}. {top_limits[i]['description'] or 'Без описания'}"
                                  f" · {display(top_limits[i]['elevation'], 'elevation') if is_number(top_limits[i]['elevation']) else '—'} м",
            key=selection, width=300, disabled=not top_limits,
        )
        active = is_index(selected, len(top_limits))
        line = top_limits[selected] if active else {}
        updated = _line_fields(fields, line, f"{limits_key}_edit_{selected}", disabled=not active)
        if active:
            show_selection(f"Линия №{selected + 1}", updated["description"])
        if _chart_delete_button(fields, "Удалить линию", f"{limits_key}_delete_{selected}", disabled=not active):
            state[f"{view_key}_situation_selection"] = revision + 1
            return {"top_limits": top_limits[:selected] + top_limits[selected + 1:]}
        if active and updated != line and _valid_line(updated):
            return {"top_limits": [*top_limits[:selected], updated, *top_limits[selected + 1:]]}
        st.caption(
            "Перетащите линию по вертикали или её концы по горизонтали. Esc снимает выделение."
            if active else "Щёлкните по линии на графике или выберите её в списке."
        )
        event = chart(editing=True, selected=selected)
        if event and is_index(selected, len(top_limits)) and event.get("move") == selected:
            field, value = event.get("field"), event.get("value")
            if field in ("elevation", "start_x", "end_x") and is_number(value):
                updated = {**top_limits[selected], field: value}
                if updated != top_limits[selected] and _valid_line(updated):
                    return {"top_limits": [*top_limits[:selected], updated, *top_limits[selected + 1:]]}
        return None

    placement = state.setdefault(placement_key, {})
    anchor = placement.get("anchor")
    defaults = {"description": placement.get("description", "")}
    if anchor:
        defaults.update(start_x=anchor["x"], elevation=anchor["y"])
    form_key = f"{limits_key}_add_{revision}_{bool(anchor)}"
    with panel.container(key="top_limit_inputs"), st.form(form_key, border=False):
        fields = _chart_fields()
        line = _line_fields(fields, defaults, form_key)
        if fields.form_submit_button("Добавить линию", icon=":material/check:", type="primary") and _valid_line(line):
            placement.clear()
            return {"top_limits": [*top_limits, line]}
    st.caption(
        "Укажите конец линии на графике. Esc отменяет построение."
        if anchor else "Укажите две точки на графике или введите отметку и пикетажи и нажмите Enter."
    )
    click = chart(anchor=anchor)
    if not click or not all(is_number(click.get(field)) for field in ("x", "y")):
        return None
    description = click.get("description", line["description"])
    if not isinstance(description, str):
        return None
    x = round(click["x"], 3)
    elevation = click.get("elevation", line["elevation"])
    if elevation is None:
        elevation = round(click["y"], 3)
    if not is_number(elevation):
        st.warning("Укажите числовую отметку линии.")
        return None
    if anchor is None:
        placement.update(anchor={"x": x, "y": elevation}, description=description)
        st.rerun()
    first = click.get("start_x", anchor["x"])
    if not is_number(first):
        st.warning("Укажите начальный пикетаж.")
        return None
    start, end = sorted((first, x))
    if start == end:
        st.warning("Выберите другой пикетаж для конца линии.")
        return None
    placement.clear()
    placement["description"] = description
    return {"top_limits": [
        *top_limits, {"elevation": elevation, "start_x": start, "end_x": end, "description": description.strip()},
    ]}


def _edit_situation_on_chart(
    preview, points: list[dict], situation: list[dict], borders: list[dict],
    key: str, borders_key: str, view_key: str, toolbar, panel, top_limits, limits_key, show_selection,
) -> dict | None:
    options = list(_SITUATION_MODE_ICONS)
    occupied = [
        index for index, row in enumerate(situation)
        if row["type"] and type(row["start_point"]) is int and type(row["end_point"]) is int
        and 0 <= row["start_point"] < row["end_point"] < len(points)
    ]
    if not occupied:
        options = ["Добавить", "Бровка", "Произвольная линия"]
    mode_key = f"{view_key}_situation_mode"
    with toolbar.container(
        key="chart_situation_toolbar", horizontal=True, vertical_alignment="bottom", width="content",
    ):
        with st.container(width="content", gap=None):
            mode = st.segmented_control(
                "Ситуация на графике", options,
                key=mode_key, wrap=True, label_visibility="collapsed",
                format_func=lambda label: f":material/{_SITUATION_MODE_ICONS[label]}: {label}",
            )
            cancelled = mode and situation_cancelled(f"{view_key}_situation_escape")
        if mode == "Произвольная линия":
            actions = st.container(key="situation_type_actions", width="content")
    state = st.session_state
    revision = f"{view_key}_situation_selection"
    if cancelled:
        state[revision] = state.get(revision, 0) + 1
        state.pop(f"{view_key}_top_limit_placement", None)
    key = f"{key}_{state.get(revision, 0)}"
    if mode == "Произвольная линия":
        return _edit_top_limits(
            partial(preview, highlight_situation=True), points, top_limits, limits_key, view_key, actions, panel, show_selection,
        )
    st.session_state.pop(f"{view_key}_top_limit_placement", None)
    if mode not in options:
        preview(key=f"{key}_chart_view")
        return None

    preview = partial(preview, highlight_situation=True)
    valid = {
        index for index, point in enumerate(points)
        if all(value is not None and isfinite(value) for value in (point["x"], point["y"]))
    }
    if mode == "Бровка":
        spans = [(situation[i]["start_point"], situation[i]["end_point"]) for i in occupied]
        water = [span for i, span in zip(occupied, spans) if SituationSector.is_water(situation[i]["type"])]
        existing = {
            row["point"]: index for index, row in enumerate(borders)
            if row["point"] in valid and (row["type"] or "").strip().casefold().startswith("бровка")
        }
        pending = f"{view_key}_pending_bank"
        selected = state.pop(pending, None)
        selection = f"{key}_bank_choice"
        if selected in existing:
            state[selection] = selected
        actions = _chart_fields(panel)
        selected = actions.selectbox(
            "Выбранная бровка", sorted(existing), index=None, key=selection, width=_CHART_TEXT_WIDTH,
            placeholder="Выберите бровку" if existing else "Нет бровок", disabled=not existing,
            format_func=lambda i: f'{borders[existing[i]]["type"].capitalize()} · {display(points[i]["x"], "station")} м',
        )
        if selected in existing:
            show_selection(f"Бровка в точке № {selected}")
        if _chart_delete_button(
            actions, "Удалить бровку", f"{borders_key}_delete_bank_{selected}", disabled=selected not in existing,
        ):
            return {"borders": [row for i, row in enumerate(borders) if i != existing[selected]]}
        st.caption("Щелчок по точке ставит бровку, повторный — разворачивает. Для удаления выберите бровку в списке.")
        boundaries = {edge for span in spans for edge in span}
        point = preview(
            targets=sorted(valid), border_targets=sorted((boundaries | existing.keys()) & valid),
            selected_bank=selected, key=f"{borders_key}_chart_bank",
        )
        if point not in valid:
            return None
        state[pending] = point
        if point not in existing:
            return {"borders": [*borders, {"point": point, "type": bank_type(points, valid, water, point)}]}
        index = existing[point]
        left = borders[index]["type"].strip().casefold() == "бровка левая"
        updated = borders.copy()
        updated[index] = {"point": point, "type": "бровка правая" if left else "бровка левая"}
        return {"borders": updated}

    names = situation_types(situation)
    type_options = sorted(names.values(), key=str.casefold)
    if mode == "Редактировать":
        actions = _chart_fields(panel)
        references = {}
        for index in occupied:
            row = situation[index]
            start, end = row["start_point"], row["end_point"]
            references.setdefault(start, []).append((index, "start_point", 0, end))
            references.setdefault(end, []).append((index, "end_point", start + 1, len(points)))
        drag_targets = {}
        for origin, edges in references.items():
            lower = max(edge[2] for edge in edges)
            upper = min(edge[3] for edge in edges)
            candidates = sorted(valid.intersection(range(lower, upper)))
            if origin in valid and len(candidates) > 1:
                drag_targets[origin] = candidates
        instruction = "Щёлкните по заливке участка, чтобы выбрать его."
        if drag_targets:
            instruction += " Границы можно перетаскивать."
        st.caption(instruction)
        selected = preview(
            select_situation=True, drag_targets=drag_targets, drag_below=True, key=f"{key}_chart_edit",
        )
        if isinstance(selected, tuple):
            origin, point = selected
            updated = [row.copy() for row in situation]
            for index, field, _, _ in references[origin]:
                updated[index][field] = point
            return {"situation": updated}
        active = type(selected) is int and selected in occupied
        old_kind = situation_name(names, situation[selected]["type"]) if active else None
        kind = situation_name(names, actions.selectbox(
            "Тип выбранного участка ситуации", type_options, index=type_options.index(old_kind) if active else None,
            accept_new_options=True, placeholder="Выберите тип" if active else "Выберите участок",
            key=f"{key}_situation_type_{selected}", width=260, disabled=not active,
        ))
        if active:
            show_selection(f"Участок ситуации №{selected + 1}", kind or old_kind)
        if _chart_delete_button(
            actions, "Удалить участок ситуации", f"{key}_situation_delete_{selected}", disabled=not active,
        ):
            return {"situation": [row for index, row in enumerate(situation) if index != selected]}
        if not active or not kind or kind == old_kind:
            return None
        updated = situation.copy()
        updated[selected] = {**updated[selected], "type": kind}
        return {"situation": updated}

    actions = _chart_fields(panel)
    st.caption("Отметьте на профиле две точки для нового участка ситуации.")
    selected = preview(targets=sorted(valid), select_multiple=True, key=f"{key}_chart_add")
    bounds = sorted(set(selected or []))
    kind = situation_name(names, actions.selectbox(
        "Тип нового участка ситуации", type_options, index=None, accept_new_options=True,
        placeholder="Выберите тип или введите новый", key=f"{view_key}_situation_new_type",
        width=260,
    ))
    ready = len(bounds) == 2 and bool(kind)
    if len(bounds) > 2:
        st.caption("Оставьте две точки. Повторный щелчок снимает отметку.")
    action = actions.button(
        "Добавить участок ситуации", disabled=not ready, type="primary", icon=":material/check:",
        key=f"{key}_situation_apply_{selected}",
    )
    if not action or not ready:
        return None
    return {"situation": [*situation, {"type": kind, "start_point": bounds[0], "end_point": bounds[1]}]}


def _point_coordinates(panel, points, selected, key):
    """Пара координат или смещений передаётся в историю одной операцией."""
    single = len(selected) <= 1
    labels = ("Пикетаж, м", "Отметка, м") if single else ("Смещение X, м", "Смещение Y, м")
    point = points[selected[0]] if single and selected else {"x": 0, "y": 0}
    with panel.form(f"{key}_coordinates", border=False):
        fields = st.container(horizontal=True, vertical_alignment="bottom", gap="xsmall")
        values = []
        for axis, label in zip(("x", "y"), labels):
            initial = display(point[axis], COLUMNS[axis]).replace(".", ",") if selected else ""
            text = fields.text_input(
                label, initial,
                key=f"{key}_{axis}", width=_CHART_NUMBER_WIDTH, disabled=not selected,
            ).strip()
            values.append(point[axis] if text == initial else _number_or_text(text))
        if not fields.form_submit_button(
            "Задать координаты" if single else "Сместить точки",
            icon=":material/check:", type="primary", disabled=not selected,
        ):
            return None
    if not all(map(is_number, values)):
        st.warning("Введите два числа. Для дробной части можно использовать запятую или точку.")
        return None
    x, y = values
    if not single:
        return move_profile_points(points, selected, x, y, exact=True)
    updated = points.copy()
    updated[selected[0]] = {"x": x, "y": y}
    return updated


def _edit_points_on_chart(preview, points, sectors, situation, borders, key, view_key, panel, selection) -> dict | None:
    state = st.session_state
    selected = selection["indices"]
    if len(points) < 2 or not all(is_number(p[axis]) for p in points for axis in ("x", "y")):
        preview(key=f"{key}_chart_view")
        st.info("Заполните пикетажи и отметки как минимум двух точек профиля.")
        return None

    enough = len(points) - len(selected) >= 2
    fields = _chart_fields(panel)
    coordinates = fields.container(width="content")
    delete = _chart_delete_button(
        fields, "Удалить выбранные точки", f"{key}_delete_points", disabled=not selected or not enough,
    )
    try:
        updated = _point_coordinates(coordinates, points, selected, f"{key}_{selection.get('revision', 0)}")
        if updated is not None and updated != points:
            check_profile_points(updated)
            selection["pending"] = True
            return {"points": updated}
    except ValueError as exc:
        st.warning(str(exc))
    st.caption("Щелчок — добавить или выбрать. Ctrl/⌘ — несколько точек. Shift — диапазон или движение по оси.")
    origin_revision = state.get(f"{view_key}_point_origin_revision", 0)
    with st.container(key="chart_insert_point"):
        preview(insert_points=True, selected_points=selected, key=f"{view_key}_chart_points_{origin_revision}")
        event = read_profile_click(points, key=f"{key}_point_click", selected=selected)
    if not enough:
        st.caption("В профиле должно остаться не меньше двух точек.")
    try:
        if delete and selected and enough:
            return delete_profile_points(points, sectors, situation, borders, selected)
        if not event:
            return None
        index = event.get("move")
        if is_index(index, len(points)):
            if event.get("origin") != points[index] or not all(is_number(event.get(k)) for k in ("dx", "dy")):
                return None
            group = selected if index in selected else [index]
            updated = move_profile_points(points, group, event["dx"], event["dy"])
            if updated != points:
                selection.update(indices=group, anchor=index, pending=True)
                return {"points": updated}
            return None
        if "pick" in event:
            selection["revision"] = selection.get("revision", 0) + 1
            index = event["pick"]
            if not is_index(index, len(points)):
                selection.update(indices=[], anchor=None)
            elif event.get("range") and selection["anchor"] is not None:
                low, high = sorted((selection["anchor"], index))
                span = set(range(low, high + 1))
                selection["indices"] = sorted(span.union(selected) if event.get("toggle") else span)
            elif event.get("toggle"):
                indices = sorted(set(selected) ^ {index})
                selection.update(indices=indices, anchor=index if index in indices else next(iter(indices), None))
            else:
                selection.update(indices=[index], anchor=index)
            st.rerun()
        if all(is_number(event.get(axis)) for axis in ("x", "y")):
            x, y = round(event["x"], 3), round(event["y"], 3)
            index = bisect_right([point["x"] for point in points], x)
            updated = insert_profile_point(points, sectors, situation, borders, index, x, y)
            selection.update(indices=[index], anchor=index, pending=True)
            return updated
    except ValueError as exc:
        st.warning(str(exc))
    return None


_STANDARD_SECTOR_NAMES = {"русло", "левая пойма", "правая пойма"}


def _suggest_sector_name(sector, points, borders, valid_points):
    start, end = sector["start_point"], sector["end_point"]
    bank_types = {"бровка левая", "бровка правая"}
    if not any((row["type"] or "").strip().casefold() in bank_types for row in borders):
        if start not in valid_points or end not in valid_points:
            return None
        x_min = min(points[index]["x"] for index in valid_points)
        x_max = max(points[index]["x"] for index in valid_points)
        if x_max == x_min:
            return None
        midpoint = (points[start]["x"] + points[end]["x"]) / 2
        fraction = (midpoint - x_min) / (x_max - x_min)
        if fraction < 1 / 3:
            return "Левая пойма"
        if fraction > 2 / 3:
            return "Правая пойма"
        return "Русло"

    banks = {}
    for side in ("левая", "правая"):
        candidates = {
            row["point"] for row in borders
            if (row["type"] or "").strip().casefold() == f"бровка {side}"
            and row["point"] in valid_points
        }
        if len(candidates) != 1:
            return None
        banks[side] = candidates.pop()
    left, right = banks["левая"], banks["правая"]
    if left >= right:
        return None
    if end <= left:
        return "Левая пойма"
    if start >= right:
        return "Правая пойма"
    if left <= start < end <= right:
        return "Русло"
    return None


def _longitudinal_slope_for_sector() -> float | None:
    state = st.session_state
    profile_id = state.get("active_profile_id")
    if profile_id is None or state.get("new_profile_draft"):
        return None
    longitudinal = state.get("longitudinal_state", {})
    manual = longitudinal.get("slopes", {})
    if profile_id in manual:
        slope = manual[profile_id]
    else:
        profiles = state["project_profiles"]
        selected = longitudinal.get("profiles", profiles)
        if profile_id not in selected:
            return None
        stations = longitudinal.get("stations", {})
        observations = {
            key: (
                station_distance(key, profile, stations),
                make_morfostvor(profile).longitudinal_water_elevation,
            )
            for key, profile in profiles.items() if key in selected
        }
        slope = water_surface_slopes(observations).get(profile_id)
    return slope * 1000 if is_number(slope) and slope > 0 else None


def _edit_sector_on_chart(preview, points, sectors, borders, valid_points, key, view_key, panel, show_selection):
    state = st.session_state
    fields = _chart_fields(panel)
    drag_targets = {}
    for left, right in zip(sectors, sectors[1:]):
        origin = left["end_point"]
        candidates = sorted(valid_points.intersection(range(left["start_point"] + 1, right["end_point"])))
        if origin in valid_points and len(candidates) > 1:
            drag_targets[origin] = candidates

    selection_key = f"{view_key}_sector_selection_revision"
    selection_revision = state.get(selection_key, 0)
    instruction = "Щёлкните по расчётному участку, чтобы выбрать его."
    if drag_targets:
        instruction += " Границы можно перетаскивать."
    st.caption(instruction)
    selected = preview(
        select_sector=True, drag_targets=drag_targets, highlight_sectors=True,
        key=f"{view_key}_chart_sector_edit_{selection_revision}",
    )
    if isinstance(selected, tuple):
        origin, point = selected
        boundary = next(index for index, sector in enumerate(sectors) if sector["end_point"] == origin)
        updated = [sector.copy() for sector in sectors]
        updated[boundary]["end_point"] = updated[boundary + 1]["start_point"] = point
        state[selection_key] = selection_revision + 1
        return {"sectors": updated}
    if not is_index(selected, len(sectors)):
        fields.selectbox("Название", [], placeholder="Выберите участок", disabled=True, width=_CHART_TEXT_WIDTH)
        fields.number_input("n", value=None, disabled=True, width=_CHART_NUMBER_WIDTH)
        fields.number_input("Уклон, ‰", value=None, disabled=True, width=_CHART_NUMBER_WIDTH)
        _chart_delete_button(fields, "Удалить участок", f"{key}_delete_empty", disabled=True)
        return None

    sector = sectors[selected]
    field_key = f"{key}_sector_edit_{selected}_{tuple(sector.values())!r}"
    updated = [item.copy() for item in sectors]
    current = updated[selected]
    suggested_name = _suggest_sector_name(sector, points, borders, valid_points)
    original_name = sector["name"]
    manual_names = state.setdefault(f"{view_key}_manual_sector_names", set())
    bounds = (sector["start_point"], sector["end_point"])
    default_name = original_name
    if suggested_name and (*bounds, original_name) not in manual_names and (
        original_name.casefold() in _STANDARD_SECTOR_NAMES
        or (original_name.startswith("Участок ") and original_name.removeprefix("Участок ").isdigit())
    ):
        default_name = suggested_name
    names = list(dict.fromkeys(["Левая пойма", "Русло", "Правая пойма", *(item["name"] for item in sectors)]))
    current["name"] = fields.selectbox(
        "Название", names, index=names.index(default_name), accept_new_options=True, width=_CHART_TEXT_WIDTH,
        key=f"{field_key}_name", help="Выберите подсказку или введите своё название и нажмите Enter.",
    ) or original_name
    show_selection(f"Расчётный участок №{selected + 1}", current["name"])
    if current["name"] != default_name:
        manual_names.add((*bounds, current["name"]))
    roughness_field = fields.container(key="sector_roughness_field", width=_CHART_NUMBER_WIDTH, gap=None)
    current["roughness"] = roughness_field.number_input(
        "n", value=float(sector["roughness"]), step=0.01, help="Коэффициент шероховатости",
        format=fmt("roughness"), key=f"{field_key}_roughness",
    )
    with roughness_field.popover(
        "Подобрать коэффициент шероховатости n по таблице", icon=":material/table_view:",
        key=f"{field_key}_roughness_reference",
    ):
        category_name = current["name"].strip().casefold()
        if category_name not in _STANDARD_SECTOR_NAMES and suggested_name:
            category_name = suggested_name.casefold()
        categories = list(ROUGHNESS_SCALE)
        default_category = (
            "Поймы" if "пойма" in category_name else "Равнинные реки" if category_name == "русло" else None
        )
        category = st.selectbox(
            "Колонка таблицы В.9", categories,
            index=categories.index(default_category) if default_category else None,
            placeholder="Выберите колонку", key=f"{field_key}_roughness_category",
            label_visibility="collapsed",
        )
        if category:
            rows = list(ROUGHNESS_SCALE[category].items())
            selected_row = select_roughness_row(rows, key=f"{field_key}_roughness_table_{category}")
            if is_index(selected_row, len(rows)):
                current["roughness"] = rows[selected_row][0]
        st.caption(f"[Таблица В.9 СП 529.1325800.2023]({ROUGHNESS_REFERENCE})")

    slope_field = fields.container(key="sector_slope_field", width=_CHART_NUMBER_WIDTH, gap=None)
    current["slope"] = slope_field.number_input(
        "Уклон, ‰", value=float(sector["slope"]), step=0.1, format=fmt("slope"), key=f"{field_key}_slope",
    )
    longitudinal_slope = _longitudinal_slope_for_sector()
    if slope_field.segmented_control(
        "Источник уклона", ["Взять из продольного профиля"], label_visibility="collapsed",
        format_func=lambda label: f":material/show_chart: {label}",
        key=f"{field_key}_longitudinal_slope", wrap=True,
        disabled=longitudinal_slope is None or longitudinal_slope == current["slope"],
    ) and longitudinal_slope is not None:
        current["slope"] = longitudinal_slope

    if _chart_delete_button(
        fields, "Удалить участок", f"{field_key}_delete", disabled=len(sectors) <= 1,
        help_text="Удалить участок (Delete). Диапазон перейдёт к соседнему участку. Последний участок удалить нельзя.",
    ):
        updated = [item.copy() for item in sectors]
        removed = updated.pop(selected)
        if selected == 0:
            updated[0]["start_point"] = removed["start_point"]
        else:
            updated[selected - 1]["end_point"] = removed["end_point"]
        state[selection_key] = selection_revision + 1
        return {"sectors": updated}

    try:
        validate_profile_sectors(updated, len(points))
    except ValueError as exc:
        st.error(str(exc))
        return None
    return {"sectors": updated} if updated != sectors else None


def _edit_profile_on_chart(
    points: list[dict], sectors: list[dict], situation: list[dict], borders: list[dict],
    key: str, situation_key: str, points_key: str, borders_key: str, view_key: str,
    top_limits: list[dict], limits_key: str, manual_water_elevation: float | None, manual_waterline: bool, history: dict,
) -> dict | None:
    st.subheader("Поперечный профиль")
    preview = partial(
        render_profile_preview, points, sectors, situation, borders, view_key=view_key, top_limits=top_limits,
        manual_water_elevation=manual_water_elevation, manual_waterline=manual_waterline,
    )
    st.html(_SECTOR_TOOLBAR_STYLE)
    panel = st.container(key="chart_editor", border=True, gap="small")
    toolbar = panel.container(horizontal=True, vertical_alignment="bottom", gap="medium")
    state = st.session_state
    scope_key = f"{view_key}_chart_edit_scope"
    selection = state.setdefault("profile_point_selection", {})
    if selection.get("key") != points_key or selection.get("size") != len(points):
        selection.update(key=points_key, indices=[], anchor=None, size=len(points))
    title = "Редактировать на графике"
    with toolbar.container(key="chart_scope", width="content", gap="xxsmall"):
        heading = st.empty()
        scope = st.segmented_control(
            title, ["Расчётные участки", "Ситуация", "Точки профиля"], default="Расчётные участки",
            required=True, wrap=True, key=scope_key, label_visibility="collapsed",
        )

    def show_selection(summary="", name=""):
        if name:
            # Символы в названии не должны менять Markdown-разметку подписи.
            escaped = name.translate(str.maketrans({ch: "\\" + ch for ch in "\\[]*_~<>$&`"}))
            summary += " " + " ".join(escaped.split())
        heading.markdown(f"{title} :gray[· {summary}]" if summary else title)

    show_selection()
    if scope == "Точки профиля" and selection["indices"]:
        indices = selection["indices"]
        show_selection(f"Точка № {indices[0]}" if len(indices) == 1 else f"Выбрано точек: {len(indices)}")

    with toolbar.container(key="chart_sector_history", horizontal=True, gap=None, width="content"):
        for action, opposite, label, icon in (
            ("undo", "redo", "Отменить", "undo"),
            ("redo", "undo", "Повторить", "redo"),
        ):
            revision = history["revision"]
            selected = st.segmented_control(
                f"{label} правку на графике", [label],
                format_func=lambda value, icon=icon: f":material/{icon}: {value}",
                key=f"{view_key}_history_{action}_{revision}", label_visibility="collapsed",
                disabled=not history[action], wrap=True,
            )
            if selected:
                before = history["current"]
                history["revision"] += 1
                history[opposite].append(history["current"])
                history["current"] = history[action].pop()
                selection_key = f"{view_key}_sector_selection_revision"
                state[selection_key] = state.get(selection_key, 0) + 1
                return {"_history_replay": True, **{
                    table: deepcopy(rows) for table, rows in history["current"].items() if rows != before[table]
                }}
    if scope == "Ситуация":
        return _edit_situation_on_chart(
            preview, points, situation, borders, situation_key, borders_key, view_key, toolbar, panel, top_limits, limits_key, show_selection,
        )
    if scope == "Точки профиля":
        return _edit_points_on_chart(preview, points, sectors, situation, borders, points_key, view_key, panel, selection)

    try:
        validate_profile_sectors(sectors, len(points))
    except ValueError:
        st.caption("Заполните расчётные участки в таблице, чтобы редактировать их на графике.")
        preview(key=f"{key}_chart_view")
        return None

    options = ["Добавить участок", "Редактировать"]
    mode_key = f"{view_key}_sector_mode"
    with toolbar.container(
        key="chart_sector_toolbar", horizontal=True, vertical_alignment="bottom", width="content",
    ):
        mode = st.segmented_control(
            "Расчётные участки на графике", options, key=mode_key,
            format_func=lambda label: f":material/{_SECTOR_MODE_ICONS[label]}: {label}",
            wrap=True, label_visibility="collapsed",
        )
    if mode not in options:
        preview(key=f"{key}_chart_view")
        return None

    valid_points = {
        index for index, point in enumerate(points)
        if all(value is not None and isfinite(value) for value in (point["x"], point["y"]))
    }
    if mode == "Редактировать":
        return _edit_sector_on_chart(preview, points, sectors, borders, valid_points, key, view_key, panel, show_selection)

    targets = {index for sector in sectors for index in range(sector["start_point"] + 1, sector["end_point"])}
    st.caption("Щёлкните точку внутри участка, чтобы сразу разделить его по этой точке.")
    targets = sorted(targets & valid_points)
    point = preview(targets=targets, highlight_sectors=True, key=f"{key}_chart_add")
    if not targets:
        st.caption("Для этой операции нет доступных точек.")
    if point not in targets:
        return None

    updated = [sector.copy() for sector in sectors]
    index = next(index for index, sector in enumerate(updated) if sector["start_point"] < point < sector["end_point"])
    sector = updated[index]
    original_bounds_and_name = (sector["start_point"], sector["end_point"], sector["name"])
    names = {item["name"] for item in sectors}
    number = 1
    while f"Участок {number}" in names:
        number += 1
    new_sector = {**sector, "name": f"Участок {number}", "start_point": point}
    new_sector["name"] = _suggest_sector_name(new_sector, points, borders, valid_points) or new_sector["name"]
    sector["end_point"] = point
    if sector["name"].casefold() in _STANDARD_SECTOR_NAMES and original_bounds_and_name not in state.get(
        f"{view_key}_manual_sector_names", ()
    ):
        sector["name"] = _suggest_sector_name(sector, points, borders, valid_points) or sector["name"]
    updated.insert(index + 1, new_sector)
    return {"sectors": updated}


def _edit_profile(data: dict, key: str, initial_manual_waterline: bool) -> dict:
    with st.container(gap="xsmall"):
        title_column, date_column, step_column = st.columns([2, 1, 1], gap="small")
        with title_column:
            title = st.text_input("Название створа", data["title"], key=f"{key}_title")
        with date_column:
            survey_date = _edit_survey_date(data["date"], f"{key}_date")
        with step_column:
            saved_step = data["dh"]
            whole_step = round(saved_step)
            dh = st.number_input("Расчётный шаг, см", min_value=1, value=whole_step, step=1, key=f"{key}_dh")
            if saved_step != whole_step:
                st.caption(f"Исходный шаг — {saved_step:g} см. При сохранении применяется целое значение из поля.")

        coords_column, waterline_column, mode_column = st.columns(
            [2, 1, 1], gap="small", vertical_alignment="bottom",
        )
        with coords_column:
            coords_key = f"{key}_coords"
            if pending := st.session_state.pop(f"{coords_key}_pending", None):
                st.session_state[coords_key], angle = pending
                st.session_state["profile_map_angle"] = (key, angle)
            angle_key, angle = st.session_state.get("profile_map_angle", (None, None))
            if angle_key != key:
                angle = data.get("azimuth")
            with st.container(key="profile_coordinates", gap=None):
                coords = st.text_input(
                    "Координаты створа", data["coords"], key=coords_key,
                    help="Широта и долгота оси русла в WGS84 через запятую.",
                )
                open_map = st.button(
                    "Выбрать на карте", icon=":material/location_on:", help="Выбрать на карте",
                    key=f"{key}_location", type="tertiary",
                )
        with mode_column:
            manual_waterline = st.checkbox(
                "Ручной урез воды", value=initial_manual_waterline, key=f"{key}_manual_waterline",
                help="Снимите галочку, чтобы определять урез автоматически по участкам ситуации.",
            )
        with waterline_column:
            initial_waterline = display(data["waterline"], "elevation") if is_number(data["waterline"]) else str(data["waterline"])
            waterline = st.text_input(
                "Урез воды вручную, м", initial_waterline, key=f"{key}_waterline",
                disabled=not manual_waterline,
            )

    preview = st.container()
    st.subheader("Точки и расчётные участки")
    st.caption("Индексы точек начинаются с 0. При добавлении или удалении точек проверьте индексы в участках и ситуации.")
    st.caption("Конечная точка каждого участка должна совпадать с начальной точкой следующего.")
    left, right = st.columns([3, 7])
    point_draft = _table_draft(key, "points", data["points"])
    with left:
        st.markdown("**Точки профиля**")
        points = _edit_rows(point_draft["editor_key"], point_draft["rows"], {
            "x": ("Пикетаж, м", "Float64"),
            "y": ("Отметка, м", "Float64"),
        }, show_index=True)
    sector_draft = _table_draft(key, "sectors", data["sectors"])
    situation_draft = _table_draft(key, "situation", data["situation"])
    border_draft = _table_draft(key, "borders", data["situation_borders"])
    top_limit_draft = _table_draft(key, "top_limits", data["top_limits"])
    erosion_draft = _table_draft(key, "erosion", [[x] for x in data["erosion_limit_coord"]])
    extended_sectors = None
    with right:
        st.markdown("**Расчётные участки**")
        sectors = _edit_rows(sector_draft["editor_key"], sector_draft["rows"], {
            "name": ("Название", "string"),
            "roughness": ("Шероховатость n", "Float64"),
            "slope": ("Уклон, ‰", "Float64"),
            "start_point": ("Начальная точка", "Int64"),
            "end_point": ("Конечная точка", "Int64"),
        })
        if len(points) >= 2:
            if len(sectors) == 1 and sectors[0]["end_point"] is not None:
                last_point = len(points) - 1
                if 0 <= sectors[0]["end_point"] < last_point:
                    extended_sectors = [{**sectors[0], "end_point": last_point}]
                    sectors = extended_sectors
            try:
                validate_profile_sectors(sectors, len(points))
            except ValueError as exc:
                st.warning(str(exc))

    probability_section = st.container()

    with st.expander("Границы и ситуация"):
        left, right = st.columns(2)
        with left:
            erosion_limit = st.number_input(
                "Отметка границы размыва, м",
                value=None if data["erosion_limit"] is None else float(data["erosion_limit"]),
                key=f"{key}_erosion_limit", format=fmt("elevation"),
            )
            limits = _edit_rows(erosion_draft["editor_key"], erosion_draft["rows"], {
                "x": ("Пикетаж границы размыва, м", "Float64"),
            })
            st.caption("Укажите два пикетажа для одного интервала размыва или четыре для двух интервалов.")
        with right:
            top_limit = st.number_input(
                "Отметка верхней границы, м",
                value=None if data["top_limit"] is None else float(data["top_limit"]),
                key=f"{key}_top_limit", format=fmt("elevation"),
            )
            top_description = st.text_input(
                "Подпись верхней границы", data["top_limit_description"], key=f"{key}_top_limit_description",
            )

        st.markdown("**Участки ситуации**")
        st.caption("Урез определяется по среднему отметок двух границ участков «УВ», «вода», «протока» или «ручей».")
        situation = _edit_rows(situation_draft["editor_key"], situation_draft["rows"], {
            "type": ("Тип", "string"),
            "start_point": ("Начальная точка", "Int64"),
            "end_point": ("Конечная точка", "Int64"),
        })
        st.markdown("**Границы ситуации**")
        borders = _edit_rows(border_draft["editor_key"], border_draft["rows"], {
            "type": ("Тип", "string"),
            "point": ("Точка", "Int64"),
        })
        st.markdown("**Произвольные линии**")
        top_limits = _edit_rows(top_limit_draft["editor_key"], top_limit_draft["rows"], {
            "elevation": ("Отметка, м", "Float64"),
            "start_x": ("Начальный пикетаж, м", "Float64"),
            "end_x": ("Конечный пикетаж, м", "Float64"),
            "description": ("Подпись", "string"),
        })
        top_limits = [{**line, "description": line["description"] or ""} for line in top_limits]

    current = {
        "points": points, "sectors": sectors, "situation": situation, "borders": borders,
        "top_limits": top_limits, "erosion": limits,
    }
    history = st.session_state.get("profile_chart_history")
    if history is None or (history["key"], history["current"]) != (key, current):
        history = {"key": key, "current": deepcopy(current), "undo": [], "redo": [], "revision": 0}
        st.session_state["profile_chart_history"] = history

    manual_water_elevation = data["waterline"] if waterline == initial_waterline else _number_or_text(waterline.strip())
    if open_map:
        select_profile_location(
            coords_key, coords, angle, title, points, borders, sectors, situation, manual_water_elevation, manual_waterline,
        )

    with preview:
        chart_edit = _edit_profile_on_chart(
            points, sectors, situation, borders,
            sector_draft["editor_key"], situation_draft["editor_key"],
            point_draft["editor_key"], border_draft["editor_key"], key, top_limits, top_limit_draft["editor_key"],
            manual_water_elevation if is_number(manual_water_elevation) else None, manual_waterline, history,
        )

    with probability_section:
        probabilities, design_index = _edit_probabilities(data, key)

    updates = {"sectors": extended_sectors} if extended_sectors is not None else {}
    replay = chart_edit is not None and chart_edit.pop("_history_replay", False)
    if chart_edit is not None:
        updates.update(chart_edit)
    if not replay and "points" in updates and (origin := updates["points"][0]["x"]):
        def rebase(rows, *fields):
            return [
                {**row, **{field: row[field] - origin for field in fields if row[field] is not None}}
                for row in rows
            ]

        updates["points"] = rebase(updates["points"], "x")
        updates["erosion"] = rebase(limits, "x")
        updates["top_limits"] = rebase(top_limits, "start_x", "end_x")
        # После переноса нуля первая точка может иметь прежние координаты.
        # Сбрасываем выбор Vega, чтобы не применить тот же жест повторно.
        origin_revision_key = f"{key}_point_origin_revision"
        st.session_state[origin_revision_key] = st.session_state.get(origin_revision_key, 0) + 1
    if chart_edit and not replay and any(rows != current[table] for table, rows in updates.items()):
        history["undo"].append(history["current"])
        history["current"] = deepcopy({**current, **updates})
        history["redo"].clear()
    if updates:
        drafts = {
            "points": point_draft, "sectors": sector_draft, "situation": situation_draft, "borders": border_draft,
            "top_limits": top_limit_draft, "erosion": erosion_draft,
        }
        for table, rows in updates.items():
            revision = drafts[table]["revision"] + 1
            st.session_state[f"profile_{table}_table_draft"] = {
                "key": key, "editor_key": f"{key}_{revision}_{table}", "rows": rows,
                "revision": revision, "pending": True,
            }
        selection = st.session_state.get("profile_point_selection", {})
        if "points" in updates and selection.pop("pending", False):
            selection.update(key=st.session_state["profile_points_table_draft"]["editor_key"], size=len(updates["points"]))
        st.rerun()

    return {
        "title": title,
        "date": survey_date,
        "coords": coords,
        "azimuth": angle if coords.strip() else None,
        "waterline": manual_water_elevation,
        "manual_waterline": manual_waterline,
        "dh": dh,
        "points": [[row["x"], row["y"]] for row in points],
        "sectors": sectors,
        "probability": probabilities,
        "design_water_level_index": design_index,
        "erosion_limit": erosion_limit,
        "erosion_limit_coord": [row["x"] for row in limits],
        "top_limit": top_limit,
        "top_limit_description": top_description,
        "top_limits": top_limits,
        "situation": situation,
        "situation_borders": borders,
    }


def _save_profile(payload: dict, profile_id: str | None) -> None:
    if payload["design_water_level_index"] is None:
        raise ValueError("Отметьте строку РУВВ в таблице обеспеченностей и расходов.")
    updated = validate_profile_data(payload)
    state = st.session_state
    if profile_id is None:
        add_project_profiles([updated])
        state.pop("profile_copy", None)
        state.pop("new_profile_draft", None)
    else:
        state["project_profiles"][profile_id] = updated
        mark_profiles_changed()
    state["profile_editor_revision"] = state.get("profile_editor_revision", 0) + 1



def _cancel_profile_navigation() -> None:
    st.session_state.pop("profile_leave_action", None)


@st.dialog("Несохранённые изменения створа", on_dismiss=_cancel_profile_navigation)
def _confirm_profile_leave(action, payload: dict, profile_id: str | None) -> None:
    st.write("В створе есть несохранённые изменения. Сохраните их или продолжите без сохранения.")
    controls = st.container(horizontal=True)
    if controls.button("Отмена", key="profile_leave_cancel"):
        _cancel_profile_navigation()
        st.rerun()
    if controls.button("Сохранить", type="primary", key="profile_leave_save"):
        try:
            _save_profile(payload, profile_id)
        except ValueError as exc:
            st.error(f"Не удалось сохранить створ: {exc}")
        else:
            _cancel_profile_navigation()
            action()
    if controls.button("Продолжить без сохранения", key="profile_leave_discard"):
        state = st.session_state
        state.pop("new_profile_draft", None)
        state.pop("profile_copy", None)
        state["profile_editor_revision"] = state.get("profile_editor_revision", 0) + 1
        _cancel_profile_navigation()
        action()


def _start_new_profile(source_id=None):
    state = st.session_state
    state["new_profile_draft"] = True
    state["profile_editor_revision"] = state.get("profile_editor_revision", 0) + 1
    if source_id:
        copy = deepcopy(state["project_profiles"][source_id])
        copy["title"] += " (копия)"
        state["profile_copy"] = copy
    st.rerun()


def _cancel_delete():
    st.session_state.pop("delete_profile_id", None)


@st.dialog("Удалить створ?", on_dismiss=_cancel_delete)
def _confirm_delete(profile_id):
    state = st.session_state
    profiles = state["project_profiles"]
    st.text(profiles[profile_id]["title"])
    st.write("Створ, его несохранённые правки и связанные данные деформаций и продольного профиля будут удалены из проекта.")
    controls = st.container(horizontal=True)
    if controls.button("Отмена", key="cancel_delete"):
        _cancel_delete()
        st.rerun()
    if controls.button("Удалить", key="confirm_delete", type="primary"):
        _cancel_delete()
        delete_project_profile(profile_id)
        st.rerun()


def render_profiles() -> None:
    state = st.session_state
    draft = state.get("new_profile_draft", False)
    profile_id = None if draft else state["active_profile_id"]
    with st.sidebar:
        st.divider()
        if draft:
            if st.button("Отменить создание створа", width="stretch"):
                state["profile_leave_action"] = st.rerun
        else:
            if st.button("Новый створ", icon=":material/add:", width="stretch"):
                state["profile_leave_action"] = _start_new_profile
            if profile_id:
                if st.button("Дублировать створ", icon=":material/content_copy:", width="stretch"):
                    state["profile_leave_action"] = partial(_start_new_profile, profile_id)
                st.divider()
                if st.button("Удалить створ", key="delete_profile", icon=":material/delete:", width="stretch"):
                    state["delete_profile_id"] = profile_id
                if state.get("delete_profile_id") == profile_id:
                    _confirm_delete(profile_id)

    if draft and "profile_copy" in state:
        data = state["profile_copy"]
        st.caption("Копия станет отдельным створом после сохранения.")
    elif draft:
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
        page_heading("Створ")
        render_profile_json_links(None)
        if action := state.pop("profile_leave_action", None):
            action()
        with st.container(key="profile_empty"):
            st.info("Создайте створ или импортируйте JSON через боковую панель.")
        return
    else:
        data = state["project_profiles"][profile_id]

    actions = page_heading("Створ", data["title"])
    error_slot = st.empty()
    render_profile_json_links(None if draft else data)

    revision = state.get("profile_editor_revision", 0)
    key = f"profile_editor_{state.get('project_generation', 0)}_{profile_id}_{revision}"
    initial_manual_waterline = data.get("manual_waterline")
    if initial_manual_waterline is None:
        source = make_morfostvor(data)
        initial_manual_waterline = source.legacy_water_elevation is not None and not source.situation_waterlines
    with st.container(key="profile_editor"):
        payload = _edit_profile(data, key, initial_manual_waterline)
    baseline = {
        **data,
        "manual_waterline": initial_manual_waterline,
        "dh": round(data["dh"]),
        "probability": [[_number_or_text(str(label)), flow] for label, flow in data["probability"]],
    }
    has_changes = draft or payload != baseline
    status = actions.empty()
    status.caption("Есть изменения" if has_changes else "Сохранено в проекте")
    if actions.button("Сохранить створ", icon=":material/save:", type="primary", disabled=not has_changes):
        status.caption("Сохранение…")
        try:
            _save_profile(payload, profile_id)
        except ValueError as exc:
            status.caption("Ошибка сохранения")
            error_slot.error(f"Не удалось сохранить створ: {exc}")
        else:
            st.rerun()

    if action := state.get("profile_leave_action"):
        if has_changes:
            _confirm_profile_leave(action, payload, profile_id)
        else:
            _cancel_profile_navigation()
            action()


render_profiles()
