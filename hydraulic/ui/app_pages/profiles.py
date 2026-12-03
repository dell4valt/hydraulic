"""Создание и редактирование исходных параметров створов."""

import json
from bisect import bisect_right
from datetime import date, datetime
from functools import partial
from math import isfinite

import pandas as pd
import streamlit as st
from pathvalidate import sanitize_filename

from hydraulic import config
from hydraulic.models import SituationSector
from hydraulic.profile_data import validate_profile_data
from hydraulic.profile_validation import validate_profile_sectors
from hydraulic.ui.profile_point_click import click_anchors, read_profile_click
from hydraulic.ui.profile_points import delete_profile_points, insert_profile_point, move_profile_point
from hydraulic.ui.profile_situation import situation_layers
from hydraulic.ui.project_ui import add_project_profiles


_SECTOR_MODE_ICONS = {
    "Просмотр": "visibility",
    "Добавить участок": "add",
    "Перенести границу": "swap_horiz",
    "Удалить участок": "delete",
}
_SITUATION_MODE_ICONS = {
    "Просмотр ситуации": "visibility",
    "Добавить участок ситуации": "add",
    "Изменить тип ситуации": "edit",
    "Перенести границы ситуации": "swap_horiz",
    "Удалить участок ситуации": "delete",
}
_POINT_MODE_ICONS = {
    "Просмотр точек": "visibility",
    "Переместить точку": "open_with",
    "Добавить точку": "add",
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
.st-key-chart_insert_point [data-testid="stVegaLiteChart"] svg.marks { cursor: crosshair; }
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


def _edit_survey_date(value: str) -> str:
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
        "Дата съёмки", value=saved_date, min_value=date.min, max_value=date.max, format="DD.MM.YYYY",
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
        "label": ("Обеспеченность, % или метка", "string"),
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


def _render_profile_preview(
    points: list[dict], sectors: list[dict], situation: list[dict], borders: list[dict], *,
    key: str, view_key: str, targets=(), select_sector=False, drag_targets: dict[int, list[int]] | None = None,
    select_situation=False, select_multiple=False, drag_below=False,
    drag_points=False, insert_points=False,
) -> int | tuple[int, int] | tuple[int, float, float] | list[int] | None:
    plot_points = [
        {"index": index, **point}
        for index, point in enumerate(points)
        if all(value is not None and isfinite(value) for value in (point["x"], point["y"]))
    ]
    if not plot_points:
        st.info("Укажите пикетаж и отметку хотя бы одной точки, чтобы построить профиль.")
        return None

    points_by_index = {point["index"]: point for point in plot_points}
    sector_points = []
    sector_labels = []
    for number, sector in enumerate(sectors, 1):
        start, end = sector["start_point"], sector["end_point"]
        if start is None or end is None or not 0 <= start < end < len(points):
            continue
        name = sector["name"] or "Без названия"
        properties = {
            "sector": f"{number}. {name}", "sector_index": number - 1,
            "roughness": sector["roughness"], "slope": sector["slope"],
        }
        sector_points.extend(
            {**points_by_index[index], **properties, "boundary": index in (start, end)}
            for index in range(start, end + 1) if index in points_by_index
        )
        if start in points_by_index and end in points_by_index:
            sector_labels.append({
                **properties, "name": name, "x": (points_by_index[start]["x"] + points_by_index[end]["x"]) / 2,
            })

    profile_color = {"color": "#8794A2"} if sector_points else {}
    state = st.session_state
    view = state.get("profile_chart_view")
    if view is None or view["profile_key"] != view_key:
        view = {"profile_key": view_key, "chart_key": None, "zoom": {}, "instance": 0}
        state["profile_chart_view"] = view
    if view["chart_key"] != key:
        # Начальный масштаб фиксируем на время жизни графика, чтобы прокрутка не пересоздавала его.
        view.update(chart_key=key, initial_zoom=view["zoom"], last_selection={}, instance=view["instance"] + 1)
    zoom_parameter = {"name": "profile_zoom", "select": {"type": "interval"}, "bind": "scales"}
    if drag_targets or drag_points:
        handle = "profile_point_handle_marks" if drag_points else "sector_boundary_handle_marks"
        zoom_parameter["select"]["translate"] = (
            f"[pointerdown[!event.item || event.item.mark.name !== '{handle}'], "
            "window:pointerup] > window:pointermove!"
        )
    if view["initial_zoom"]:
        zoom_parameter["value"] = view["initial_zoom"]
    coordinates = [
        {"field": "index", "type": "ordinal", "title": "Точка"},
        {"field": "x", "type": "quantitative", "title": "Пикетаж, м"},
        {"field": "y", "type": "quantitative", "title": "Отметка, м"},
    ]
    layers = [
        {
            "mark": {"type": "line", "clip": True, **profile_color},
            "params": [zoom_parameter],
        },
        {
            "mark": {"type": "point", "filled": True, "clip": True, **profile_color},
            "encoding": {"tooltip": coordinates},
        },
    ]
    if sector_points:
        sector_label = {"field": "sector", "type": "nominal", "title": "Расчётный участок"}
        sector_color = {**sector_label, "sort": None, "legend": None}
        layers.insert(0, {
            "data": {"name": "sector_points"},
            "mark": {"type": "area", "clip": True},
            "params": [{
                "name": "hovered_sector",
                "select": {"type": "point", "fields": ["sector"], "on": "pointerover", "clear": "pointerout", "toggle": False},
            }],
            # Используем порядок точек из таблицы, чтобы участок остался одной областью.
            "encoding": {
                "color": sector_color, "order": {"value": None}, "y2": {"value": 0},
                "opacity": {
                    "condition": {"param": "hovered_sector", "empty": False, "value": 0.11},
                    "value": 0.06,
                },
                "tooltip": [
                    sector_label,
                    {"field": "roughness", "type": "quantitative", "title": "Коэффициент шероховатости n"},
                    {"field": "slope", "type": "quantitative", "title": "Уклон, ‰"},
                ],
            },
        })
        if select_sector:
            area = layers[0]
            area["mark"]["cursor"] = "pointer"
            area["params"].append({
                "name": "sector_to_delete",
                "select": {"type": "point", "fields": ["sector_index"], "toggle": False},
            })
            hover_opacity = area["encoding"]["opacity"]["condition"]
            area["encoding"]["opacity"]["condition"] = [
                {"param": "sector_to_delete", "empty": False, "value": 0.18},
                hover_opacity,
            ]
        layers.append({
            "data": {"name": "sector_points"},
            "mark": {"type": "line", "point": True, "clip": True},
            "encoding": {
                "color": sector_color,
                "tooltip": [sector_label, *coordinates],
            },
        })
        layers.append({
            "data": {"name": "sector_points"},
            "transform": [
                {"filter": {"field": "boundary", "equal": True}},
                {"filter": {"param": "hovered_sector", "empty": False}},
            ],
            "mark": {"type": "rule", "strokeWidth": 2, "clip": True},
            "encoding": {"color": sector_color, "y2": {"value": 0}},
        })
        if sector_labels:
            layers.append({
                "data": {"name": "sector_labels"},
                "mark": {
                    "type": "text", "clip": True, "fontWeight": "bold",
                    "fontSize": config.FONT_SIZE["bottom_medium"],
                },
                "encoding": {
                    "y": {"value": 13}, "text": {"field": "name", "type": "nominal"}, "color": sector_color,
                    "tooltip": [sector_label],
                },
            })
    situation_data, situation_marks, situation_overlays = situation_layers(
        points_by_index, situation, borders, select_section=select_situation,
    )
    layers.extend(situation_overlays)
    if targets:
        layers.append({
            "name": "sector_selection_points",
            "mark": {"type": "point", "filled": True, "size": 110, "clip": True, "cursor": "pointer"},
            "transform": [{"filter": {"field": "index", "oneOf": list(targets)}}],
            "params": [{
                "name": "sector_point",
                "select": {
                    "type": "point", "fields": ["index"], "toggle": "true" if select_multiple else False,
                    "on": "@sector_selection_points_marks:click",
                },
            }],
            "encoding": {
                "color": {
                    "condition": {"param": "sector_point", "empty": False, "value": "#da6200"},
                    "value": "#156da8",
                },
                "tooltip": coordinates,
            },
        })
    if drag_points:
        layers.append({
            "name": "profile_point_handle",
            "mark": {"type": "point", "filled": True, "size": 120, "clip": True, "cursor": "move", "color": "#156da8"},
            "params": [
                {
                    "name": "profile_point_grab",
                    "select": {
                        "type": "point", "fields": ["index"], "on": "@profile_point_handle_marks:pointerdown",
                        "toggle": False, "clear": False,
                    },
                },
                *[
                    {
                        "name": f"profile_point_{axis}",
                        "select": {
                            "type": "interval", "encodings": [axis], "translate": False, "zoom": False,
                            "on": "[@profile_point_handle_marks:pointerdown, window:pointerup] > window:pointermove!",
                            "clear": "window:pointercancel", "mark": {"fillOpacity": 0, "strokeOpacity": 0},
                        },
                    }
                    for axis in ("x", "y")
                ],
            ],
            "encoding": {"tooltip": coordinates},
        })
        position = {}
        for axis in ("x", "y"):
            extent = f"profile_point_{axis}.{axis}"
            origin = f"datum.{axis}"
            position[axis] = (
                f"isArray({extent}) ? (abs({extent}[0] - {origin}) >= abs({extent}[1] - {origin}) "
                f"? {extent}[0] : {extent}[1]) : {origin}"
            )
        layers.append({
            "transform": [
                {"filter": {"param": "profile_point_grab", "empty": False}},
                {"filter": "isArray(profile_point_x.x) || isArray(profile_point_y.y)"},
            ],
            "mark": {"type": "point", "filled": True, "size": 120, "clip": True, "color": "#da6200"},
            "encoding": {
                axis: {"value": {"expr": f"scale('{axis}', {expr})"}} for axis, expr in position.items()
            },
        })
    drag_candidates = []
    if drag_targets:
        is_boundary = {"filter": {"field": "index", "oneOf": list(drag_targets)}}
        drag_end_height = {"value": "height" if drag_below else 0}
        drag_candidates = [
            {**points_by_index[target], "index": origin, "target": target, "origin_x": points_by_index[origin]["x"]}
            for origin, candidates in drag_targets.items() for target in candidates
        ]
        drag_end = (
            "(abs(sector_boundary_drag.x[0] - datum.origin_x) >= abs(sector_boundary_drag.x[1] - datum.origin_x) "
            "? sector_boundary_drag.x[0] : sector_boundary_drag.x[1])"
        )
        if not drag_below:
            layers.append({
                "name": "sector_boundary_line",
                "transform": [is_boundary],
                "mark": {"type": "rule", "color": "#156da8", "strokeWidth": 2, "clip": True},
                "encoding": {"y2": drag_end_height},
            })
        layers.extend([
            {
                "name": "sector_boundary_handle",
                "transform": [is_boundary],
                "mark": {
                    "type": "rule", "color": "#156da8", "strokeWidth": 10, "strokeOpacity": 0,
                    "clip": True, "cursor": "ew-resize",
                },
                "params": [
                    {
                        "name": "sector_boundary_grab",
                        "select": {
                            "type": "point", "fields": ["index"], "on": "@sector_boundary_handle_marks:pointerdown",
                            "toggle": False, "clear": False,
                        },
                    },
                    {
                        "name": "sector_boundary_drag",
                        "select": {
                            "type": "interval", "encodings": ["x"],
                            "on": "[@sector_boundary_handle_marks:pointerdown, window:pointerup] > window:pointermove!",
                            "translate": False, "zoom": False, "clear": "window:pointercancel",
                            "mark": {"fillOpacity": 0, "strokeOpacity": 0},
                        },
                    },
                ],
                "encoding": {"y2": drag_end_height, "tooltip": coordinates},
            },
            {
                "name": "sector_boundary_preview",
                "data": {"name": "drag_candidates"},
                "transform": [
                    {"filter": {"param": "sector_boundary_grab", "empty": False}},
                    {"filter": "isArray(sector_boundary_drag.x)"},
                    {"calculate": f"abs(datum.x - {drag_end})", "as": "drag_distance"},
                    {"calculate": "abs(datum.target - datum.index)", "as": "origin_distance"},
                    {
                        "window": [{"op": "row_number", "as": "drag_rank"}],
                        "sort": [{"field": name} for name in ("drag_distance", "origin_distance", "target")],
                    },
                    {"filter": "datum.drag_rank === 1"},
                ],
                "mark": {"type": "rule", "color": "#da6200", "strokeWidth": 2, "clip": True},
                "encoding": {"y2": drag_end_height},
            },
        ])
    selections = ["profile_zoom"]
    if sector_points and select_sector:
        selections.append("sector_to_delete")
    elif select_situation and "situation_areas" in situation_data:
        selections.append("situation_section")
    elif drag_points:
        selections.extend(["profile_point_grab", "profile_point_x", "profile_point_y"])
    elif drag_targets:
        selections.extend(["sector_boundary_grab", "sector_boundary_drag"])
    elif targets:
        selections.append("sector_point")
    interaction_data = {"drag_candidates": drag_candidates} if drag_candidates else {}
    if insert_points:
        interaction_data["profile_insert_anchors"] = click_anchors(plot_points)
        layers.append({
            "name": "profile_insert_anchors",
            "data": {"name": "profile_insert_anchors"},
            "mark": {"type": "point", "opacity": 0, "aria": False},
            "encoding": {
                axis: {"value": {"expr": f"scale('{axis}', datum.{axis})"}} for axis in ("x", "y")
            },
        })
    chart = st.vega_lite_chart(spec={
        "height": 450,
        "data": {"name": "profile_points"},
        "datasets": {
            "profile_points": plot_points, "sector_points": sector_points,
            **({"sector_labels": sector_labels} if sector_labels else {}),
            **situation_data, **interaction_data,
        },
        "encoding": {
            "x": {"field": "x", "type": "quantitative", "title": "Пикетаж, м", "scale": {"zero": False}},
            "y": {
                "field": "y", "type": "quantitative", "title": "Отметка, м",
                "scale": {"zero": False, "padding": 55}, "stack": None,
            },
            "order": {"field": "index", "type": "quantitative"},
        },
        "layer": [*situation_marks, *layers],
        **({"usermeta": {"embedOptions": {"renderer": "svg"}}} if insert_points else {}),
    }, width="stretch", key=f"{key}_{view['instance']}", on_select="rerun", selection_mode=selections)
    if "profile_zoom" in chart.selection:
        zoom = chart.selection["profile_zoom"]
        if zoom or view["last_selection"]:
            view["zoom"] = zoom
        view["last_selection"] = zoom
    if drag_targets:
        grabbed = chart.selection.get("sector_boundary_grab")
        bounds = (chart.selection.get("sector_boundary_drag") or {}).get("x", [])
        boundary = grabbed[0].get("index") if grabbed else None
        if boundary in drag_targets and len(bounds) == 2:
            origin = points_by_index[boundary]["x"]
            destination = max(bounds, key=lambda value: abs(value - origin))
            point = min(
                drag_targets[boundary],
                key=lambda index: (abs(points[index]["x"] - destination), abs(index - boundary), index),
            )
            return (boundary, point) if point != boundary else None
        return None
    if drag_points:
        grabbed = chart.selection.get("profile_point_grab")
        index = grabbed[0].get("index") if grabbed else None
        if index not in points_by_index:
            return None
        position = []
        for axis in ("x", "y"):
            origin = points_by_index[index][axis]
            bounds = (chart.selection.get(f"profile_point_{axis}") or {}).get(axis, [])
            position.append(round(max(bounds, key=lambda value: abs(value - origin)), 3) if bounds else origin)
        if position != [points_by_index[index]["x"], points_by_index[index]["y"]]:
            return index, *position
        return None
    if select_situation:
        selected = chart.selection.get("situation_section")
        return selected[0]["section"] - 1 if selected and type(selected[0].get("section")) is int else None
    selected = chart.selection.get("sector_to_delete" if select_sector else "sector_point")
    if select_multiple:
        return [item["index"] for item in selected or [] if item.get("index") in targets]
    if selected:
        return selected[0].get("sector_index" if select_sector else "index")
    return None


def _edit_situation_on_chart(
    preview, points: list[dict], situation: list[dict], key: str, view_key: str, toolbar,
) -> list[dict] | None:
    options = list(_SITUATION_MODE_ICONS)
    occupied = [
        index for index, row in enumerate(situation)
        if row["type"] and type(row["start_point"]) is int and type(row["end_point"]) is int
        and 0 <= row["start_point"] < row["end_point"] < len(points)
    ]
    if not occupied:
        options = options[:2]
    with toolbar.container(
        key="chart_situation_toolbar", horizontal=True, vertical_alignment="bottom", width="content",
    ):
        mode = st.segmented_control(
            "Ситуация на графике", options, default=options[0], required=True,
            key=f"{view_key}_situation_mode", wrap=True, label_visibility="collapsed",
            format_func=lambda label: f":material/{_SITUATION_MODE_ICONS[label]}: {label}",
        )
        if mode in (options[1], "Изменить тип ситуации", "Удалить участок ситуации"):
            actions = st.container(
                key="situation_type_actions", horizontal=True, vertical_alignment="bottom", width="content",
            )
            confirmation = actions.container(width="content")
    if mode == options[0] or mode not in options:
        preview(key=f"{key}_chart_view")
        return None

    valid = {
        index for index, point in enumerate(points)
        if all(value is not None and isfinite(value) for value in (point["x"], point["y"]))
    }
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
        return updated

    type_options = sorted(
        {label for labels in SituationSector.CATEGORIES.values() for label in labels}
        | {row["type"] for row in situation if row["type"]},
        key=str.casefold,
    )
    if mode == options[1]:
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
        label = "Удалить участок ситуации" if mode == "Удалить участок ситуации" else "Сохранить тип ситуации"
        if mode == "Изменить тип ситуации" and ready:
            old_kind = situation[selected]["type"]
            kind = (actions.selectbox(
                "Тип выбранного участка ситуации", type_options, index=type_options.index(old_kind),
                accept_new_options=True, placeholder="Выберите тип или введите новый",
                key=f"{key}_situation_type_{selected}", width=260, label_visibility="collapsed",
            ) or "").strip()
            ready = bool(kind) and kind != old_kind
    action = confirmation.segmented_control(
        "Применение изменений ситуации", [label], disabled=not ready,
        key=f"{key}_situation_apply_{mode}_{selected}", label_visibility="collapsed", wrap=True,
        format_func=lambda value: f":material/{'delete_forever' if mode == 'Удалить участок ситуации' else 'check'}: {value}",
    )
    if action is None or not ready:
        return None
    if mode == options[1]:
        return [*situation, {"type": kind, "start_point": bounds[0], "end_point": bounds[1]}]
    if mode == "Удалить участок ситуации":
        return [row for index, row in enumerate(situation) if index != selected]
    updated = situation.copy()
    updated[selected] = {**updated[selected], "type": kind}
    return updated


def _edit_points_on_chart(preview, points, sectors, situation, borders, key, view_key, toolbar) -> dict | None:
    with toolbar.container(key="chart_point_toolbar", horizontal=True, vertical_alignment="bottom", width="content"):
        mode = st.segmented_control(
            "Точки на графике", list(_POINT_MODE_ICONS), default="Просмотр точек", required=True,
            key=f"{view_key}_point_mode", label_visibility="collapsed", wrap=True,
            format_func=lambda label: f":material/{_POINT_MODE_ICONS[label]}: {label}",
        )
        if mode == "Удалить точки":
            actions = st.container(width="content")
    if mode == "Просмотр точек":
        preview(key=f"{key}_chart_view")
        return None
    if mode == "Переместить точку":
        st.caption("Перетащите точку мышью. Пикетаж ограничен соседними точками.")
        move = preview(drag_points=True, key=f"{key}_chart_move")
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
            preview(insert_points=True, key=f"{key}_chart_add")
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
    key: str, situation_key: str, points_key: str, view_key: str,
) -> dict | None:
    st.subheader("Поперечный профиль")
    preview = partial(_render_profile_preview, points, sectors, situation, borders, view_key=view_key)
    st.html(_SECTOR_TOOLBAR_STYLE)
    toolbar = st.container(horizontal=True, vertical_alignment="bottom", gap="medium", border=True)
    scope = toolbar.segmented_control(
        "Редактировать на графике", ["Расчётные участки", "Ситуация", "Точки профиля"], default="Расчётные участки",
        required=True, wrap=True, key=f"{view_key}_chart_edit_scope",
    )
    if scope == "Ситуация":
        updated = _edit_situation_on_chart(preview, points, situation, situation_key, view_key, toolbar)
        return {"situation": updated} if updated is not None else None
    if scope == "Точки профиля":
        return _edit_points_on_chart(preview, points, sectors, situation, borders, points_key, view_key, toolbar)

    try:
        validate_profile_sectors(sectors, len(points))
    except ValueError:
        st.caption("Заполните расчётные участки в таблице, чтобы редактировать их на графике.")
        preview(key=f"{key}_chart_view")
        return None

    options = ["Просмотр", "Добавить участок"]
    if len(sectors) > 1:
        options.extend(["Перенести границу", "Удалить участок"])
    mode_key = f"{view_key}_sector_mode"
    with toolbar.container(
        key="chart_sector_toolbar", horizontal=True, vertical_alignment="bottom", width="content",
    ):
        mode = st.segmented_control(
            "Расчётные участки на графике", options, default="Просмотр", required=True, key=mode_key,
            format_func=lambda label: f":material/{_SECTOR_MODE_ICONS[label]}: {label}",
            wrap=True, label_visibility="collapsed",
        )
        if mode in ("Добавить участок", "Удалить участок"):
            actions = st.container(width="content")
    if mode == "Просмотр" or mode not in options:
        preview(key=f"{key}_chart_view")
        return None

    if mode == "Удалить участок":
        st.caption(
            "Выберите заливку участка. Его диапазон перейдёт к участку слева, а при удалении первого — к участку справа."
        )
        selected = preview(select_sector=True, key=f"{key}_chart_delete")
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
        st.caption("Перетащите любую синюю границу. При отпускании она привяжется к ближайшей допустимой точке.")
        move = preview(drag_targets=drag_targets, key=f"{key}_chart_move")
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
    point = preview(targets=targets, key=f"{key}_chart_add")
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


def _edit_profile(data: dict, key: str) -> dict:
    st.subheader("Общие данные")
    title = st.text_input("Название створа", data["title"])
    left, right = st.columns(2)
    with left:
        coords = st.text_input(
            "Координаты створа", data["coords"],
            help="Координата середины профиля, в системе координат WGS84. Координаты указываются через запятую",
        )
        survey_date = _edit_survey_date(data["date"])
    with right:
        waterline = st.text_input(
            "Урез воды", str(data["waterline"]),
            help="Введите отметку уреза в метрах или текстовое обозначение.",
        )
        saved_step = data["dh"]
        whole_step = round(saved_step)
        dh = st.number_input("Расчётный шаг, см", min_value=1, value=whole_step, step=1)
        if saved_step != whole_step:
            st.caption(f"В исходных данных шаг {saved_step:g} см. При сохранении применяется целое значение из поля.")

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

    with preview:
        chart_edit = _edit_profile_on_chart(
            points, sectors, situation, borders,
            sector_draft["editor_key"], situation_draft["editor_key"], point_draft["editor_key"], key,
        )

    with probability_section:
        probabilities, design_index = _edit_probabilities(data, key)

    updates = {"sectors": extended_sectors} if extended_sectors is not None else {}
    if chart_edit is not None:
        updates.update(chart_edit)
    if updates:
        drafts = {"points": point_draft, "sectors": sector_draft, "situation": situation_draft, "borders": border_draft}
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
        "waterline": data["waterline"] if waterline == str(data["waterline"]) else _number_or_text(waterline),
        "dh": dh,
        "points": [[row["x"], row["y"]] for row in points],
        "sectors": sectors,
        "probability": probabilities,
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
    payload = _edit_profile(data, key)
    if st.sidebar.button("Сохранить створ", type="primary", width="stretch"):
        try:
            if payload["design_water_level_index"] is None:
                raise ValueError("Отметьте строку РУВВ в таблице обеспеченностей и расходов.")
            updated = validate_profile_data(payload)
        except ValueError as exc:
            st.sidebar.error(f"Не удалось сохранить створ: {exc}")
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
        st.sidebar.download_button(
            "Скачать JSON створа", data=json.dumps(data, ensure_ascii=False, indent=2),
            file_name=f"{sanitize_filename(title) or 'profile'}.json",
            mime="application/json", on_click="ignore", width="stretch",
        )


render_profiles()
