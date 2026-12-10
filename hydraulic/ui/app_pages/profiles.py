"""Создание и редактирование исходных параметров створов."""

from bisect import bisect_right
from copy import deepcopy
from datetime import date, datetime
from functools import partial
from math import isfinite

import pandas as pd
import streamlit as st

from hydraulic.models import SituationSector
from hydraulic.profile_data import make_morfostvor, validate_profile_data
from hydraulic.profile_validation import is_index, is_number, validate_profile_sectors
from hydraulic.ui.page_layout import page_heading
from hydraulic.ui.profile_json_links import render_profile_json_links
from hydraulic.ui.profile_location import select_profile_location
from hydraulic.ui.profile_point_axis import lock_profile_point_axis
from hydraulic.ui.profile_point_click import read_profile_click
from hydraulic.ui.profile_points import delete_profile_points, insert_profile_point, move_profile_point
from hydraulic.ui.profile_preview import render_profile_preview
from hydraulic.ui.project_ui import add_project_profiles, mark_profiles_changed


_SECTOR_MODE_ICONS = {
    "Добавить участок": "add",
    "Изменить участок": "edit",
    "Перенести границу": "swap_horiz",
    "Удалить участок": "delete",
}
_SITUATION_MODE_ICONS = {
    "Добавить участок ситуации": "add",
    "Изменить тип ситуации": "edit",
    "Перенести границы ситуации": "swap_horiz",
    "Удалить участок ситуации": "delete",
    "Бровка": "flag",
    "Произвольная линия": "horizontal_rule",
}
_POINT_MODE_ICONS = {
    "Добавить точку": "add",
    "Переместить точку": "open_with",
    "Удалить точки": "delete",
}
_SECTOR_TOOLBAR_STYLE = """
<style>
:is(.st-key-chart_sector_toolbar, .st-key-chart_situation_toolbar, .st-key-chart_point_toolbar)
    button[data-variant="segmented_control"] {
    position: relative;
    overflow: visible;
}
:is(.st-key-chart_sector_toolbar, .st-key-chart_situation_toolbar, .st-key-chart_point_toolbar)
    button[data-variant="segmented_control"]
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
:is(.st-key-chart_sector_toolbar, .st-key-chart_situation_toolbar, .st-key-chart_point_toolbar)
    button[data-variant="segmented_control"]:is(:hover, :focus-visible)
    [data-testid="stMarkdownContainer"] { opacity: 1; }
.st-key-situation_type_actions [data-testid="stSelectbox"] div:has(> input):has(> button[aria-label="Open"]) {
    height: 2rem;
}
.st-key-sector_edit_fields :is([data-testid="stTextInput"], [data-testid="stNumberInput"]) {
    display: flex;
    flex-direction: row;
    align-items: center;
    gap: 0.375rem;
}
.st-key-sector_edit_fields [data-testid="stWidgetLabel"] {
    flex: none;
    margin: 0;
    white-space: nowrap;
}
.st-key-sector_edit_fields :is([data-testid="stTextInput"], [data-testid="stNumberInput"])
    > :has(:is([data-testid="stTextInputRootElement"], [data-testid="stNumberInputContainer"])) {
    flex: 1 1 0;
    min-width: 0;
}
.st-key-sector_edit_fields :is([data-testid="stTextInputRootElement"], [data-testid="stNumberInputContainer"]) {
    width: 100%;
    height: 2rem;
}
.st-key-sector_edit_fields :is([data-testid="stTextInputField"], [data-testid="stNumberInputField"]) {
    min-width: 0;
    min-height: 0;
    padding: 0 0.375rem;
}
.st-key-sector_edit_fields :is([data-testid="stNumberInputStepUp"], [data-testid="stNumberInputStepDown"]) {
    min-height: 0;
    height: 100%;
    width: 1.25rem;
    padding: 0;
}
.st-key-sector_edit_fields[data-testid="stHorizontalBlock"],
.st-key-sector_edit_fields > [data-testid="stHorizontalBlock"] {
    flex-wrap: wrap;
}
:is(.st-key-chart_insert_point, .st-key-chart_insert_top_limit) [data-testid="stVegaLiteChart"] svg.marks {
    cursor: crosshair;
}
.st-key-profile_chart_surface
    :is(.profile_point_x_brush, .profile_point_y_brush, .profile_point_x_brush_bg, .profile_point_y_brush_bg) path {
    pointer-events: none;
}
</style>
"""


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


def _edit_top_limits(preview, points, top_limits, limits_key, view_key, toolbar) -> dict | None:
    state = st.session_state
    placement_key = f"{view_key}_top_limit_placement"

    method = toolbar.selectbox(
        "Действие с линией", ["По отметке и пикетажу", "На графике", "Изменить линию"],
        key=f"{view_key}_limit_method", label_visibility="collapsed", width=220,
    )
    if method != "На графике":
        state.pop(placement_key, None)
        editing = method == "Изменить линию"
        selected = None
        if editing:
            if not top_limits:
                st.caption("Добавьте линию, чтобы её можно было изменить.")
                preview(key=f"{view_key}_chart_top_limits")
                return None
            selected = st.selectbox(
                "Произвольная линия", range(len(top_limits)),
                format_func=lambda index: (
                    f"{index + 1}. {top_limits[index]['description'] or 'Без описания'}"
                    f" · {top_limits[index]['elevation']} м"
                ),
                key=f"{view_key}_limit_selected", width=320,
            )
        line = {} if selected is None else top_limits[selected]
        with st.form(f"{limits_key}_limit_form_{selected}", border=False):
            elevation, start, end, description = st.columns([1, 1, 1, 2])
            updated_line = {
                "elevation": elevation.number_input("Отметка, м", value=line.get("elevation")),
                "start_x": start.number_input("Начальный пикетаж, м", value=line.get("start_x")),
                "end_x": end.number_input("Конечный пикетаж, м", value=line.get("end_x")),
                "description": description.text_input("Описание линии", value=line.get("description", "")).strip(),
            }
            buttons = st.container(horizontal=True)
            submitted = buttons.form_submit_button(
                "Изменить линию" if editing else "Добавить линию",
            )
            delete = editing and buttons.form_submit_button("Удалить линию", icon=":material/delete:")
        if delete:
            return {"top_limits": [line for index, line in enumerate(top_limits) if index != selected]}
        if submitted:
            start_x, end_x = updated_line["start_x"], updated_line["end_x"]
            if all(map(is_number, (updated_line["elevation"], start_x, end_x))) and start_x < end_x:
                updated = top_limits.copy()
                if selected is None:
                    updated.append(updated_line)
                else:
                    updated[selected] = updated_line
                if updated != top_limits:
                    return {"top_limits": updated}
            else:
                st.error("Укажите отметку и два пикетажа. Конечный пикетаж должен быть больше начального.")
        preview(key=f"{view_key}_chart_top_limits")
        return None

    placement = state.setdefault(placement_key, {})
    description_key = f"{view_key}_limit_visual_description"
    if "pending_description" in placement:
        state[description_key] = placement.pop("pending_description")
    with st.container(key="top_limit_visual_description", width="content"):
        description = st.text_input("Описание линии", key=description_key, width=320)
    anchor = placement.get("anchor")
    st.caption(
        "Щёлкните на графике, чтобы задать конечный пикетаж."
        if anchor else "Щёлкните на графике, чтобы задать отметку и первый пикетаж."
    )
    valid_points = [
        point for point in points if all(is_number(point[field]) for field in ("x", "y"))
    ]
    with st.container(key="chart_insert_top_limit"):
        preview(insert_points=True, top_limit_anchor=anchor, key=f"{view_key}_chart_insert_top_limit")
        click = (
            read_profile_click(valid_points, key=f"{limits_key}_click_{bool(anchor)}", free=True, anchor=anchor)
            if valid_points else None
        )
    if not click or not all(is_number(click.get(field)) for field in ("x", "y")):
        return None
    click_description = click.get("description")
    if isinstance(click_description, str):
        description = click_description
    x = round(click["x"], 3)
    if anchor is None:
        placement.update(anchor={"x": x, "y": round(click["y"], 3)}, pending_description=description)
        st.rerun()
    start, end = sorted((anchor["x"], x))
    if start == end:
        st.warning("Выберите другой пикетаж для конца линии.")
        return None
    placement.clear()
    placement["pending_description"] = description
    return {"top_limits": [
        *top_limits, {"elevation": anchor["y"], "start_x": start, "end_x": end, "description": description.strip()},
    ]}


def _edit_situation_on_chart(
    preview, points: list[dict], situation: list[dict], borders: list[dict],
    key: str, borders_key: str, view_key: str, toolbar, top_limits, limits_key,
) -> dict | None:
    options = list(_SITUATION_MODE_ICONS)
    occupied = [
        index for index, row in enumerate(situation)
        if row["type"] and type(row["start_point"]) is int and type(row["end_point"]) is int
        and 0 <= row["start_point"] < row["end_point"] < len(points)
    ]
    if not occupied:
        options = ["Добавить участок ситуации", "Бровка", "Произвольная линия"]
    mode_key = f"{view_key}_situation_mode"
    with toolbar.container(
        key="chart_situation_toolbar", horizontal=True, vertical_alignment="bottom", width="content",
    ):
        mode = st.segmented_control(
            "Ситуация на графике", options,
            key=mode_key, wrap=True, label_visibility="collapsed",
            format_func=lambda label: f":material/{_SITUATION_MODE_ICONS[label]}: {label}",
        )
        if mode in ("Добавить участок ситуации", "Изменить тип ситуации", "Удалить участок ситуации"):
            actions = st.container(
                key="situation_type_actions", horizontal=True, vertical_alignment="bottom", width="content",
            )
            if mode != "Изменить тип ситуации":
                confirmation = actions.container(width="content")
        elif mode == "Произвольная линия":
            actions = st.container(key="situation_type_actions", width="content")
    if mode == "Произвольная линия":
        return _edit_top_limits(partial(preview, highlight_situation=True), points, top_limits, limits_key, view_key, actions)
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
        sides = {}
        for index in occupied:
            row = situation[index]
            water = SituationSector.is_water(row["type"])
            for field, kind in (("start_point", "бровка левая"), ("end_point", "бровка правая")):
                sides.setdefault(row[field], []).append((water, kind))
        existing = {
            row["point"]: index for index, row in enumerate(borders)
            if (row["type"] or "").strip().lower().startswith("бровка")
        }
        st.caption("Щёлкните по одной точке или границе, чтобы поставить бровку, развернуть её и затем удалить.")
        point = preview(
            targets=sorted(valid), border_targets=sorted((sides.keys() | existing.keys()) & valid),
            key=f"{borders_key}_chart_bank",
        )
        if point not in valid:
            return None
        candidates = sides.get(point, [])
        kinds = {kind for water, kind in candidates if water} or {kind for _, kind in candidates}
        initial = next(iter(kinds)) if len(kinds) == 1 else "бровка левая"
        reverse = "бровка правая" if initial == "бровка левая" else "бровка левая"
        if point not in existing:
            return {"borders": [*borders, {"point": point, "type": initial}]}
        index = existing[point]
        if borders[index]["type"].strip().lower() == reverse:
            return {"borders": [
                row for row in borders
                if row["point"] != point or not (row["type"] or "").strip().lower().startswith("бровка")
            ]}
        updated = borders.copy()
        updated[index] = {"point": point, "type": reverse}
        return {"borders": updated}

    if mode == "Перенести границы ситуации":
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
        st.caption("Перетащите вертикальную границу под профилем. Общие границы перемещаются вместе.")
        move = preview(drag_targets=drag_targets, drag_below=True, key=f"{key}_chart_move")
        if not drag_targets:
            st.caption("Нет границ ситуации, которые можно перенести.")
        if move is None:
            return None
        origin, point = move
        updated = [row.copy() for row in situation]
        for index, field, _, _ in references[origin]:
            updated[index][field] = point
        return {"situation": updated}

    type_options = sorted(
        {label for labels in SituationSector.CATEGORIES.values() for label in labels}
        | {row["type"] for row in situation if row["type"]},
        key=str.casefold,
    )
    if mode == "Добавить участок ситуации":
        st.caption("Отметьте на профиле две точки для нового участка ситуации.")
        selected = preview(targets=sorted(valid), select_multiple=True, key=f"{key}_chart_add")
        bounds = sorted(set(selected or []))
        kind = (actions.selectbox(
            "Тип нового участка ситуации", type_options, index=None, accept_new_options=True,
            placeholder="Выберите тип или введите новый", key=f"{view_key}_situation_new_type",
            width=260, label_visibility="collapsed",
        ) or "").strip()
        label = "Добавить участок ситуации"
        ready = len(bounds) == 2 and bool(kind)
        if len(bounds) > 2:
            st.caption("Оставьте две точки. Повторный щелчок снимает отметку.")
    else:
        st.caption("Выберите заливку участка ситуации на графике.")
        selected = preview(select_situation=True, key=f"{key}_chart_{mode}")
        ready = type(selected) is int and selected in occupied
        if mode == "Изменить тип ситуации":
            if not ready:
                return None
            old_kind = situation[selected]["type"]
            kind = (actions.selectbox(
                "Тип выбранного участка ситуации", type_options, index=type_options.index(old_kind),
                accept_new_options=True, placeholder="Выберите тип или введите новый",
                key=f"{key}_situation_type_{selected}", width=260, label_visibility="collapsed",
            ) or "").strip()
            if not kind or kind == old_kind:
                return None
            updated = situation.copy()
            updated[selected] = {**updated[selected], "type": kind}
            return {"situation": updated}
        label = "Удалить участок ситуации"
    action = confirmation.segmented_control(
        "Применение изменений ситуации", [label], disabled=not ready,
        key=f"{key}_situation_apply_{mode}_{selected}", label_visibility="collapsed", wrap=True,
        format_func=lambda value: f":material/{'delete_forever' if mode == 'Удалить участок ситуации' else 'check'}: {value}",
    )
    if action is None or not ready:
        return None
    if mode == "Добавить участок ситуации":
        return {"situation": [*situation, {"type": kind, "start_point": bounds[0], "end_point": bounds[1]}]}
    return {"situation": [row for index, row in enumerate(situation) if index != selected]}


def _edit_points_on_chart(preview, points, sectors, situation, borders, key, view_key, toolbar) -> dict | None:
    with toolbar.container(key="chart_point_toolbar", horizontal=True, vertical_alignment="bottom", width="content"):
        mode = st.segmented_control(
            "Точки на графике", list(_POINT_MODE_ICONS),
            key=f"{view_key}_point_mode", label_visibility="collapsed", wrap=True,
            format_func=lambda label: f":material/{_POINT_MODE_ICONS[label]}: {label}",
        )
        if mode == "Удалить точки":
            actions = st.container(width="content")
    if mode not in _POINT_MODE_ICONS:
        preview(key=f"{key}_chart_view")
        return None
    if mode == "Переместить точку":
        st.caption("Перетащите точку мышью. Удерживайте Shift, чтобы двигать её только по одной оси.")
        origin_revision = st.session_state.get(f"{view_key}_point_origin_revision", 0)
        move = preview(drag_points=True, key=f"{view_key}_chart_point_move_{origin_revision}")
        lock_profile_point_axis()
        if move is None:
            return None
        try:
            updated = move_profile_point(points, *move)
        except ValueError as exc:
            st.warning(str(exc))
            return None
        return {"points": updated} if updated != points else None

    valid = [
        index for index, point in enumerate(points)
        if all(value is not None and isfinite(value) for value in (point["x"], point["y"]))
    ]
    if mode == "Добавить точку":
        st.caption("Щёлкните по линии профиля или рядом с ней, чтобы вставить точку.")
        if len(valid) < 2 or len(valid) != len(points):
            preview(key=f"{key}_chart_add")
            st.info("Заполните пикетажи и отметки всех точек профиля.")
            return None
        with st.container(key="chart_insert_point"):
            preview(insert_points=True, key=f"{view_key}_chart_point_insert")
            click = read_profile_click(points, key=f"{key}_point_click")
        if not click:
            return None
        x, y = round(click["x"], 3), round(click["y"], 3)
        index = bisect_right([point["x"] for point in points], x)
        try:
            return insert_profile_point(points, sectors, situation, borders, index, x, y)
        except ValueError as exc:
            st.warning(str(exc))
            return None

    st.caption("Отметьте точки для удаления. Повторный щелчок снимает отметку.")
    selected = sorted(set(preview(targets=valid, select_multiple=True, key=f"{key}_chart_{mode}") or []))
    enough_points = len(points) - len(selected) >= 2
    if not enough_points or len(points) <= 2:
        st.caption("В профиле должно остаться не меньше двух точек.")
    label = f"Удалить выбранные точки ({len(selected)})" if selected else "Удалить выбранные точки"
    action = actions.segmented_control(
        "Применение изменений точек", [label], disabled=not selected or not enough_points,
        label_visibility="collapsed", wrap=True,
        key=f"{key}_point_apply_{mode}_{selected}",
        format_func=lambda value: f":material/delete_forever: {value}",
    )
    if action is None or not selected or not enough_points:
        return None
    try:
        return delete_profile_points(points, sectors, situation, borders, selected)
    except ValueError as exc:
        st.warning(str(exc))
        return None


def _edit_profile_on_chart(
    points: list[dict], sectors: list[dict], situation: list[dict], borders: list[dict],
    key: str, situation_key: str, points_key: str, borders_key: str, view_key: str,
    top_limits: list[dict], limits_key: str, manual_water_elevation: float | None, manual_waterline: bool,
) -> dict | None:
    st.subheader("Поперечный профиль")
    preview = partial(
        render_profile_preview, points, sectors, situation, borders, view_key=view_key, top_limits=top_limits,
        manual_water_elevation=manual_water_elevation, manual_waterline=manual_waterline,
    )
    st.html(_SECTOR_TOOLBAR_STYLE)
    toolbar = st.container(horizontal=True, vertical_alignment="bottom", gap="medium", border=True)
    scope = toolbar.segmented_control(
        "Редактировать на графике", ["Расчётные участки", "Ситуация", "Точки профиля"], default="Расчётные участки",
        required=True, wrap=True, key=f"{view_key}_chart_edit_scope",
    )
    if scope == "Ситуация":
        return _edit_situation_on_chart(
            preview, points, situation, borders, situation_key, borders_key, view_key, toolbar, top_limits, limits_key,
        )
    if scope == "Точки профиля":
        return _edit_points_on_chart(preview, points, sectors, situation, borders, points_key, view_key, toolbar)

    try:
        validate_profile_sectors(sectors, len(points))
    except ValueError:
        st.caption("Заполните расчётные участки в таблице, чтобы редактировать их на графике.")
        preview(key=f"{key}_chart_view")
        return None

    options = ["Добавить участок", "Изменить участок"]
    if len(sectors) > 1:
        options.extend(["Перенести границу", "Удалить участок"])
    mode_key = f"{view_key}_sector_mode"
    with toolbar.container(
        key="chart_sector_toolbar", horizontal=True, vertical_alignment="bottom", width="content",
    ):
        mode = st.segmented_control(
            "Расчётные участки на графике", options, key=mode_key,
            format_func=lambda label: f":material/{_SECTOR_MODE_ICONS[label]}: {label}",
            wrap=True, label_visibility="collapsed",
        )
        if mode in ("Добавить участок", "Удалить участок"):
            actions = st.container(width="content")
        elif mode == "Изменить участок":
            fields = st.container(
                key="sector_edit_fields", horizontal=True, vertical_alignment="center", width="content",
            )
    if mode not in options:
        preview(key=f"{key}_chart_view")
        return None

    if mode == "Изменить участок":
        st.caption("Выберите заливку расчётного участка на графике.")
        selected = preview(select_sector=True, highlight_sectors=True, key=f"{view_key}_chart_sector_edit")
        if not is_index(selected, len(sectors)):
            return None

        sector = sectors[selected]
        field_key = f"{key}_sector_edit_{selected}_{tuple(sector.values())!r}"
        updated = sectors.copy()
        updated[selected] = {
            **sector,
            "name": fields.text_input("Название", sector["name"], width=170, key=f"{field_key}_name"),
            "roughness": fields.number_input(
                "n", value=float(sector["roughness"]), step=0.01, help="Коэффициент шероховатости",
                format="%.10g", width=120, key=f"{field_key}_roughness",
            ),
            "slope": fields.number_input(
                "Уклон, ‰", value=float(sector["slope"]), step=0.1, format="%.10g", key=f"{field_key}_slope",
                width=145,
            ),
        }
        try:
            validate_profile_sectors(updated, len(points))
        except ValueError as exc:
            st.error(str(exc))
            return None
        return {"sectors": updated} if updated != sectors else None

    if mode == "Удалить участок":
        st.caption(
            "Выберите заливку участка. Его диапазон перейдёт к участку слева, а при удалении первого — к участку справа."
        )
        selected = preview(select_sector=True, highlight_sectors=True, key=f"{key}_chart_delete")
        if type(selected) is not int or not 0 <= selected < len(sectors):
            selected = None
        label = f"Удалить «{sectors[selected]['name']}»" if selected is not None else "Подтвердить удаление"
        action = actions.segmented_control(
            "Подтверждение удаления участка", [label], disabled=selected is None,
            key=f"{key}_delete_{selected}", label_visibility="collapsed",
            format_func=lambda label: f":material/delete_forever: {label}", wrap=True,
        )
        if action is None or selected is None:
            return None
        updated = [sector.copy() for sector in sectors]
        removed = updated.pop(selected)
        if selected == 0:
            updated[0]["start_point"] = removed["start_point"]
        else:
            updated[selected - 1]["end_point"] = removed["end_point"]
        return {"sectors": updated}

    valid_points = {
        index for index, point in enumerate(points)
        if all(value is not None and isfinite(value) for value in (point["x"], point["y"]))
    }
    if mode == "Перенести границу":
        drag_targets = {}
        for left, right in zip(sectors, sectors[1:]):
            origin = left["end_point"]
            candidates = sorted(valid_points.intersection(range(left["start_point"] + 1, right["end_point"])))
            if origin in valid_points and len(candidates) > 1:
                drag_targets[origin] = candidates
        st.caption("Наведите на участок и перетащите его подсвеченную границу к нужной точке профиля.")
        move = preview(drag_targets=drag_targets, highlight_sectors=True, key=f"{key}_chart_move")
        if not drag_targets:
            st.caption("Нет границ, которые можно перенести.")
        if move is None:
            return None
        origin, point = move
        boundary = next(index for index, sector in enumerate(sectors) if sector["end_point"] == origin)
        updated = [sector.copy() for sector in sectors]
        updated[boundary]["end_point"] = updated[boundary + 1]["start_point"] = point
        return {"sectors": updated}

    targets = {index for sector in sectors for index in range(sector["start_point"] + 1, sector["end_point"])}
    st.caption("Выберите точку внутри участка. Она станет общей границей двух участков.")
    targets = sorted(targets & valid_points)
    point = preview(targets=targets, highlight_sectors=True, key=f"{key}_chart_add")
    if point not in targets:
        point = None
    if not targets:
        st.caption("Для этой операции нет доступных точек.")

    apply_label = f"Применить границу в точке {point}" if point is not None else "Применить"
    action = actions.segmented_control(
        "Подтверждение изменений участков", [apply_label], disabled=point is None,
        key=f"{key}_sector_split_{point}", label_visibility="collapsed",
        format_func=lambda label: f":material/check: {label}", wrap=True,
    )
    if action is None or point is None:
        return None

    updated = [sector.copy() for sector in sectors]
    index = next(index for index, sector in enumerate(updated) if sector["start_point"] < point < sector["end_point"])
    sector = updated[index]
    names = {item["name"] for item in sectors}
    number = 2
    while f"{sector['name']} ({number})" in names:
        number += 1
    updated.insert(index + 1, {**sector, "name": f"{sector['name']} ({number})", "start_point": point})
    sector["end_point"] = point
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
                st.session_state[coords_key] = pending
            with st.container(key="profile_coordinates", gap=None):
                coords = st.text_input(
                    "Координаты створа", data["coords"], key=coords_key,
                    help="Широта и долгота середины профиля в WGS84 через запятую.",
                )
                open_map = st.button(
                    "Выбрать на карте", icon=":material/location_on:", help="Выбрать на карте",
                    key=f"{key}_location", type="tertiary",
                )
            if open_map:
                select_profile_location(coords_key, coords)
        with mode_column:
            manual_waterline = st.checkbox(
                "Ручной урез воды", value=initial_manual_waterline, key=f"{key}_manual_waterline",
                help="Снимите галочку, чтобы определять урез автоматически по участкам ситуации.",
            )
        with waterline_column:
            waterline = st.text_input(
                "Урез воды вручную, м", str(data["waterline"]), key=f"{key}_waterline",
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
                key=f"{key}_erosion_limit",
            )
            limits = _edit_rows(erosion_draft["editor_key"], erosion_draft["rows"], {
                "x": ("Пикетаж границы размыва, м", "Float64"),
            })
            st.caption("Укажите два пикетажа для одного интервала размыва или четыре для двух интервалов.")
        with right:
            top_limit = st.number_input(
                "Отметка верхней границы, м",
                value=None if data["top_limit"] is None else float(data["top_limit"]),
                key=f"{key}_top_limit",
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

    manual_water_elevation = _number_or_text(waterline.strip())
    with preview:
        chart_edit = _edit_profile_on_chart(
            points, sectors, situation, borders,
            sector_draft["editor_key"], situation_draft["editor_key"],
            point_draft["editor_key"], border_draft["editor_key"], key, top_limits, top_limit_draft["editor_key"],
            manual_water_elevation if is_number(manual_water_elevation) else None, manual_waterline,
        )

    with probability_section:
        probabilities, design_index = _edit_probabilities(data, key)

    updates = {"sectors": extended_sectors} if extended_sectors is not None else {}
    if chart_edit is not None:
        updates.update(chart_edit)
    if "points" in updates and (origin := updates["points"][0]["x"]):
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
        st.rerun()

    return {
        "title": title,
        "date": survey_date,
        "coords": coords,
        "waterline": data["waterline"] if waterline == str(data["waterline"]) else manual_water_elevation,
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
        index = list(profiles).index(profile_id)
        del profiles[profile_id]
        state["active_profile_id"] = list(profiles)[min(index, len(profiles) - 1)] if profiles else None
        state.get("project_deformations", {}).pop(profile_id, None)
        state.get("calculation_results_by_source", {}).pop(profile_id, None)
        longitudinal = state.get("longitudinal_state", {})
        for field in ("stations", "slopes"):
            longitudinal.get(field, {}).pop(profile_id, None)
        if profile_id in longitudinal.get("profiles", []):
            longitudinal["profiles"].remove(profile_id)
        longitudinal.get("results", {}).pop(profile_id, None)
        for field in ("all_profiles_report", "all_profiles_report_name", "all_profiles_calculation_key"):
            state.pop(field, None)
        mark_profiles_changed()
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
