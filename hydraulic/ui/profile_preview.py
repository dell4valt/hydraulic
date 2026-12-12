"""Общий интерактивный график исходного поперечного профиля."""

from math import isfinite

import streamlit as st
from matplotlib.colors import to_hex

from hydraulic import config
from hydraulic.profile_validation import is_number
from hydraulic.ui.profile_chart_view import keep_profile_chart_visible
from hydraulic.ui.profile_point_click import click_anchors
from hydraulic.ui.profile_situation import situation_layers


def _submerged_spans(points, level):
    """Возвращает интервалы пикетажа, на которых дно ниже уровня воды."""
    spans = []
    for left, right in zip(points, points[1:]):
        x1, y1 = left["x"], left["y"]
        x2, y2 = right["x"], right["y"]
        if x1 >= x2 or min(y1, y2) >= level:
            continue
        start, end = x1, x2
        if max(y1, y2) >= level:
            crossing = x1 + (x2 - x1) * (level - y1) / (y2 - y1)
            if y1 >= level:
                start = crossing
            else:
                end = crossing
        if spans and start == spans[-1][1] and y1 < level:
            spans[-1] = (spans[-1][0], end)
        else:
            spans.append((start, end))
    return spans


def render_profile_preview(
    points: list[dict], sectors: list[dict], situation: list[dict], borders: list[dict], *,
    key: str, view_key: str, targets=(), select_sector=False, drag_targets: dict[int, list[int]] | None = None,
    select_situation=False, select_multiple=False, drag_below=False,
    drag_points=False, selected_points=(), insert_points=False, border_targets=(), selected_bank=None, highlight_sectors=False, highlight_situation=False,
    top_limits=(), top_limit_anchor=None, selected_limit=None, manual_water_elevation=None, manual_waterline=None,
    scour_line=(), bank_crests=None, on_point_select=None,
    calculation_vertical=None, design_water_level=None,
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
            left, right = points_by_index[start]["x"], points_by_index[end]["x"]
            width = f"{abs(right - left):.1f}".replace(".", ",")
            sector_labels.append({
                **properties, "name": name, "x": (left + right) / 2, "width_label": f"{width} м",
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
            "transform": [{"filter": "!indata('sector_points', 'index', datum.index)"}],
        },
    ]
    if sector_points:
        sector_label = {"field": "sector", "type": "nominal", "title": "Расчётный участок"}
        sector_color = {**sector_label, "sort": None, "legend": None}
        area = {
            "data": {"name": "sector_points"},
            "mark": {"type": "area", "clip": True},
            # Используем порядок точек из таблицы, чтобы участок остался одной областью.
            "encoding": {
                "color": sector_color, "order": {"value": None}, "y2": {"value": 0},
                "opacity": {"value": 0.06},
                "tooltip": [
                    sector_label,
                    {"field": "roughness", "type": "quantitative", "title": "Коэффициент шероховатости n"},
                    {"field": "slope", "type": "quantitative", "title": "Уклон, ‰"},
                ],
            },
        }
        layers.insert(0, area)
        params = []
        opacity_conditions = []
        if select_sector:
            area["mark"]["cursor"] = "pointer"
            params.append({
                "name": "sector_to_delete",
                "select": {"type": "point", "fields": ["sector_index"], "toggle": False},
            })
            opacity_conditions.append({"param": "sector_to_delete", "empty": False, "value": 0.18})
        if highlight_sectors:
            params.append({
                "name": "hovered_sector",
                "select": {
                    "type": "point", "fields": ["sector_index"], "on": "pointerover",
                    "clear": "pointerout", "toggle": False,
                },
            })
            opacity_conditions.append({"param": "hovered_sector", "empty": False, "value": 0.11})
        if params:
            area["params"] = params
            area["encoding"]["opacity"]["condition"] = opacity_conditions
        layers.append({
            "data": {"name": "sector_points"},
            "mark": {"type": "line", "point": True, "clip": True},
            "encoding": {
                "color": sector_color,
                "tooltip": [sector_label, *coordinates],
            },
        })
        if highlight_sectors:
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
            name_size = config.FONT_SIZE["bottom_medium"]
            layers.extend([{
                "data": {"name": "sector_labels"},
                "mark": {
                    "type": "text", "clip": True, "fontWeight": "bold",
                    "fontSize": name_size,
                },
                "encoding": {
                    "y": {"value": 13}, "text": {"field": "name", "type": "nominal"}, "color": sector_color,
                    "tooltip": [sector_label],
                },
            }, {
                "data": {"name": "sector_labels"},
                "mark": {
                    "type": "text", "clip": True, "color": "#6B7280",
                    "fontSize": config.FONT_SIZE["bottom_small"] + 1, "fontWeight": 600,
                },
                "encoding": {
                    "y": {"value": 15 + name_size},
                    "text": {"field": "width_label", "type": "nominal"},
                    "tooltip": [sector_label],
                },
            }])
    situation_data, situation_marks, situation_overlays = situation_layers(
        points_by_index, situation, borders, select_section=select_situation, highlight_section=highlight_situation,
        manual_water_elevation=manual_water_elevation, manual_waterline=manual_waterline,
    )
    layers.extend(situation_overlays)
    if targets or on_point_select is not None:
        hit_filter = {"filter": {"field": "index", "oneOf": list(targets)}}
        click_targets = "@sector_selection_points_marks:click"
        if selected_bank is not None:
            layers.append({
                "transform": [{"filter": {"field": "index", "equal": selected_bank}}],
                "mark": {"type": "rule", "clip": True, "color": "#2563EB", "strokeWidth": 4},
                "encoding": {"y2": {"value": "height"}},
            })
        if border_targets:
            layers.append({
                "name": "situation_border_hit",
                "transform": [{"filter": {"field": "index", "oneOf": list(border_targets)}}],
                "mark": {"type": "rule", "clip": True, "strokeWidth": 12, "strokeOpacity": 0, "cursor": "pointer"},
                "encoding": {"y2": {"value": "height"}, "tooltip": coordinates},
            })
            click_targets += ", @situation_border_hit_marks:click"
        layers.append({
            "name": "sector_selection_points",
            "mark": {"type": "point", "filled": True, "size": 110, "clip": True, "cursor": "pointer"},
            **({"data": {"name": "selection_targets"}} if on_point_select is not None else {"transform": [hit_filter]}),
            "params": [{
                "name": "sector_point",
                "select": {
                    "type": "point", "fields": ["index"], "toggle": "true" if select_multiple else False,
                    "on": click_targets,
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
    point_handles = []
    if drag_points:
        point_handles = [
            {
                **point,
                "min_x": points[point["index"] - 1]["x"] if point["index"] > 0 else None,
                "max_x": points[point["index"] + 1]["x"] if point["index"] + 1 < len(points) else None,
            }
            for point in plot_points
        ]
        layers.append({
            "name": "profile_point_handle",
            "data": {"name": "profile_point_handles"},
            "mark": {"type": "point", "filled": True, "size": 120, "clip": True, "cursor": "move", "color": "#156da8"},
            "params": [
                {
                    "name": "profile_point_grab",
                    "select": {
                        "type": "point", "fields": ["index", "x", "y"], "on": "@profile_point_handle_marks:pointerdown",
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
        position["x"] = (
            f"clamp({position['x']}, isValid(datum.min_x) ? datum.min_x : -MAX_VALUE, "
            "isValid(datum.max_x) ? datum.max_x : MAX_VALUE)"
        )
        drag_position = {axis: {"value": {"expr": f"scale('{axis}', datum.drag_{axis})"}} for axis in ("x", "y")}
        sx, sy = "scale('x', datum.drag_x)", "scale('y', datum.drag_y)"
        tooltip_left = f"clamp({sx} + 187 <= width ? {sx} + 12 : {sx} - 187, 0, max(0, width - 175))"
        tooltip_top = f"clamp({sy} >= 56 ? {sy} - 56 : {sy} + 12, 0, max(0, height - 43))"
        layers.append({
            "data": {"name": "profile_point_handles"},
            "transform": [
                {"filter": {"param": "profile_point_grab", "empty": False}},
                {"filter": "isArray(profile_point_x.x) || isArray(profile_point_y.y)"},
                *[{"calculate": expression, "as": f"drag_{axis}"} for axis, expression in position.items()],
                {
                    "calculate": "['Пикетаж: ' + format(datum.drag_x, '.3f') + ' м', "
                                 "'Отметка: ' + format(datum.drag_y, '.3f') + ' м']",
                    "as": "drag_coordinates",
                },
            ],
            "layer": [
                {
                    "mark": {"type": "point", "filled": True, "size": 120, "clip": True, "color": "#da6200"},
                    "encoding": drag_position,
                },
                {
                    "mark": {"type": "rect", "cornerRadius": 4, "color": "#303640", "clip": True},
                    "encoding": {
                        "x": {"value": {"expr": tooltip_left}},
                        "x2": {"value": {"expr": f"{tooltip_left} + 175"}},
                        "y": {"value": {"expr": tooltip_top}},
                        "y2": {"value": {"expr": f"{tooltip_top} + 43"}},
                    },
                },
                {
                    "mark": {
                        "type": "text", "align": "left", "baseline": "top", "fontSize": 12,
                        "lineHeight": 15, "color": "white", "clip": True,
                    },
                    "encoding": {
                        "x": {"value": {"expr": f"{tooltip_left} + 8"}},
                        "y": {"value": {"expr": f"{tooltip_top} + 6"}},
                        "text": {"field": "drag_coordinates", "type": "nominal"},
                    },
                },
            ],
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
        layers.extend([
            {
                "name": "sector_boundary_handle",
                **({"data": {"name": "sector_points"}} if not drag_below else {}),
                "transform": [
                    is_boundary,
                    *([{"filter": {"field": "boundary", "equal": True}}] if not drag_below else []),
                ],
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
    if select_situation and "situation_areas" in situation_data:
        selections.append("situation_section")
    elif drag_points:
        selections.extend(["profile_point_grab", "profile_point_x", "profile_point_y"])
    if drag_targets:
        selections.extend(["sector_boundary_grab", "sector_boundary_drag"])
    elif targets or on_point_select is not None:
        selections.append("sector_point")
    interaction_data = {"drag_candidates": drag_candidates} if drag_candidates else {}
    if on_point_select is not None:
        interaction_data["selection_targets"] = [points_by_index[index] for index in targets if index in points_by_index]
    if top_limits:
        interaction_data["profile_top_limits"] = [
            {
                "x": row["start_x"], "x2": row["end_x"], "y": row["elevation"],
                "description": row["description"],
            }
            for row in top_limits
            if all(row[field] is not None and isfinite(row[field]) for field in ("elevation", "start_x", "end_x"))
            and row["start_x"] < row["end_x"]
        ]
        layers.append({
            "name": "profile_top_limit_lines",
            "data": {"name": "profile_top_limits"},
            "mark": {
                "type": "rule", "clip": True, "strokeDash": [7, 3, 2, 3],
                "color": to_hex(config.COLOR["top_limit_line"]), "strokeWidth": config.LINE_WIDTH["top_limit_line"],
            },
            "encoding": {
                "x2": {"field": "x2"},
                "tooltip": [
                    {"field": "description", "type": "nominal", "title": "Произвольная линия"},
                    {"field": "y", "type": "quantitative", "title": "Отметка, м"},
                    {"field": "x", "type": "quantitative", "title": "Начальный пикетаж, м"},
                    {"field": "x2", "type": "quantitative", "title": "Конечный пикетаж, м"},
                ],
            },
        })
        layers.append({
            "data": {"name": "profile_top_limits"},
            "transform": [
                {"filter": "datum.description != null && datum.description !== ''"},
                {"calculate": "(datum.x + datum.x2) / 2", "as": "center_x"},
            ],
            "mark": {
                "type": "text", "clip": True, "baseline": "bottom", "dy": -4,
                "color": to_hex(config.COLOR["top_limit_text"]), "fontSize": config.FONT_SIZE["top_limit"],
            },
            "encoding": {
                "x": {"field": "center_x", "type": "quantitative"},
                "text": {"field": "description", "type": "nominal"},
            },
        })
    if scour_line:
        interaction_data["scour_line"] = [
            {"x": x, "y": y, "index": index} for index, (x, y) in enumerate(scour_line)
        ]
        layers.append({
            "data": {"name": "scour_line"},
            "mark": {"type": "line", "color": "#c52d32", "strokeWidth": 3, "strokeDash": [7, 5], "clip": True},
            "encoding": {"tooltip": [
                {"field": "x", "type": "quantitative", "title": "Пикетаж, м", "format": ".3f"},
                {"field": "y", "type": "quantitative", "title": "Отметка линии размыва, м", "format": ".2f"},
            ]},
        })
    if bank_crests:
        interaction_data["scour_bank_crests"] = [
            {
                **points_by_index[index], "label": f"{bank} бровка",
                "color": "#7042a6" if bank == "Левая" else "#007568",
            }
            for bank, index in bank_crests.items() if index in points_by_index
        ]
        crest_colors = {"field": "color", "type": "nominal", "scale": None, "legend": None}
        layers.extend([
            {
                "data": {"name": "scour_bank_crests"},
                "mark": {
                    "type": "point", "shape": "diamond", "filled": True, "opacity": 1,
                    "size": 255, "stroke": "white", "strokeWidth": 2, "clip": True,
                },
                "encoding": {"color": crest_colors, "tooltip": [{"field": "label", "title": "Бровка"}, *coordinates]},
            },
            {
                "data": {"name": "scour_bank_crests"},
                "mark": {"type": "text", "dy": -14, "baseline": "bottom", "fontSize": 12, "fontWeight": "bold"},
                "encoding": {
                    "text": {"field": "label", "type": "nominal"},
                    "color": crest_colors,
                },
            },
        ])
    design_spans = _submerged_spans(plot_points, design_water_level) if design_water_level is not None else []
    if design_spans:
        interaction_data["design_water_level"] = [
            {"x": start, "x2": end, "y": design_water_level} for start, end in design_spans
        ]
        start, end = max(design_spans, key=lambda span: span[1] - span[0])
        interaction_data["design_water_level_label"] = [{
            "x": (start + end) / 2, "y": design_water_level, "label": f"Уровень 5% · {design_water_level:.2f} м",
        }]
        layers.extend([
            {
                "data": {"name": "design_water_level"},
                "mark": {"type": "rule", "color": "#1677a5", "strokeWidth": 2, "strokeDash": [8, 4], "clip": True},
                "encoding": {"x2": {"field": "x2"}},
            },
            {
                "data": {"name": "design_water_level_label"},
                "mark": {"type": "text", "color": "#1677a5", "baseline": "bottom", "dy": -5},
                "encoding": {"text": {"field": "label", "type": "nominal"}},
            },
        ])
    if calculation_vertical is not None:
        interaction_data["calculation_vertical"] = [{
            **calculation_vertical, "y2": design_water_level, "label": "Расчётная вертикаль",
        }]
        vertical_end = (
            {"field": "y2"}
            if design_water_level is not None and design_water_level > calculation_vertical["y"]
            else {"value": 0}
        )
        layers.extend([
            {
                "data": {"name": "calculation_vertical"},
                "mark": {"type": "rule", "color": "#a65b12", "strokeWidth": 2, "strokeDash": [4, 3], "clip": True},
                "encoding": {"y2": vertical_end},
            },
            {
                "data": {"name": "calculation_vertical"},
                "mark": {"type": "point", "color": "#a65b12", "filled": True, "size": 115, "stroke": "white"},
            },
            {
                "data": {"name": "calculation_vertical"},
                "mark": {
                    "type": "text", "color": "#a65b12", "baseline": "top",
                    "dy": 9, "fontWeight": "bold",
                },
                "encoding": {"text": {"field": "label", "type": "nominal"}},
            },
        ])
    if selected_limit is not None and 0 <= selected_limit < len(top_limits):
        selected = top_limits[selected_limit]
        if all(is_number(selected[field]) for field in ("start_x", "end_x", "elevation")):
            interaction_data["selected_limit"] = [
                {"x": selected[field], "y": selected["elevation"], "index": index}
                for index, field in enumerate(("start_x", "end_x"))
            ]
            for mark in ({"type": "line", "strokeWidth": 3},
                         {"type": "point", "filled": True, "size": 115, "stroke": "white"}):
                layers.append({
                    "data": {"name": "selected_limit"},
                    "mark": {**mark, "clip": True, "color": "#2563EB"},
                })
    if top_limit_anchor is not None:
        interaction_data["profile_top_limit_anchor"] = [top_limit_anchor]
        layers.append({
            "data": {"name": "profile_top_limit_anchor"},
            "mark": {"type": "point", "filled": True, "color": "#da6200", "clip": True, "size": 70},
        })
    if (targets or on_point_select is not None) and bank_crests:
        # Оставляем маркеры выбора поверх подписей и символов бровок.
        for index, layer in enumerate(layers):
            if layer.get("name") == "sector_selection_points":
                layers.append(layers.pop(index))
                break
    if drag_points:
        interaction_data["profile_point_handles"] = point_handles
    if selected_points:
        layers.append({
            "name": "selected_profile_points",
            "transform": [{"filter": {"field": "index", "oneOf": list(selected_points)}}],
            "mark": {"type": "point", "filled": True, "size": 135, "clip": True, "color": "#da6200",
                     "stroke": "white", "strokeWidth": 1.5, "cursor": "move"},
        })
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
    surface = st.container(key="profile_chart_surface")
    widget_key = f"{key}_{view['instance']}"

    def handle_point_selection() -> None:
        selected = st.session_state[widget_key]["selection"].get("sector_point", [])
        if selected and selected[0].get("index") in targets:
            on_point_select(selected[0]["index"])

    chart = surface.vega_lite_chart(spec={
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
        **({"usermeta": {"embedOptions": {"renderer": "svg"}}} if insert_points or drag_points or drag_targets else {}),
    }, width="stretch", key=widget_key,
       on_select=handle_point_selection if on_point_select is not None else "rerun", selection_mode=selections)
    with surface:
        keep_profile_chart_visible()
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
            if point != boundary:
                return boundary, point
        if not (select_sector or select_situation):
            return None
    if drag_points:
        grabbed = chart.selection.get("profile_point_grab")
        index = grabbed[0].get("index") if grabbed else None
        if index not in points_by_index:
            return None
        # При обновлении данных Vega ещё хранит выбор последнего жеста.
        if any(grabbed[0].get(axis) != points_by_index[index][axis] for axis in ("x", "y")):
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
