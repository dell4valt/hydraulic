"""Слои ситуации для интерактивного графика поперечного профиля."""

from matplotlib.colors import to_hex

from hydraulic import config
from hydraulic.models import SituationBorder, SituationSector


def situation_layers(
    points: dict[int, dict], sections: list[dict], borders: list[dict], *, select_section: bool = False,
) -> tuple[dict, list, list]:
    datasets = {}
    layers = []
    area_points = []
    boundaries = []
    labels = []
    waterlines = []
    tooltip = [{"field": "type", "type": "nominal", "title": "Ситуация"}]
    for number, row in enumerate(sections, 1):
        start, end, kind = row["start_point"], row["end_point"], row["type"]
        if start not in points or end not in points or start >= end or not kind:
            continue
        color = SituationSector(number, kind, start, end).get_color()
        area_points.extend(
            {**points[index], "section": number, "type": kind, "fill": color}
            for index in range(start, end + 1) if index in points
        )
        boundaries.extend({**points[index], "type": kind} for index in (start, end))
        labels.append({"x": (points[start]["x"] + points[end]["x"]) / 2, "type": kind, "section": number})
        if kind.strip().lower() in SituationSector.CATEGORIES["water"]:
            waterlines.append({
                **points[start], "x2": points[end]["x"], "y2": points[end]["y"], "type": kind,
            })

    bottom = {"value": "height"}
    border_color = to_hex(config.COLOR["border"])
    if area_points:
        datasets.update(situation_areas=area_points, situation_edges=boundaries, situation_labels=labels)
        layers.append({
            "data": {"name": "situation_areas"},
            "mark": {"type": "area", "clip": True, "opacity": 0.24 if config.SITUATION_COLORS else 1},
            "encoding": {
                "y2": bottom, "order": {"value": None}, "detail": {"field": "section", "type": "nominal"},
                "fill": {"field": "fill", "type": "nominal", "scale": None}
                if config.SITUATION_COLORS else {"value": "transparent"},
                "tooltip": tooltip,
            },
        })
        if select_section:
            area = layers[-1]
            area["name"] = "situation_fill"
            area["mark"].update(cursor="pointer")
            area["params"] = [{
                "name": "situation_section",
                "select": {
                    "type": "point", "fields": ["section"], "toggle": False, "on": "@situation_fill_marks:click",
                },
            }]
            area["encoding"]["opacity"] = {
                "condition": {"param": "situation_section", "empty": False, "value": 0.48},
                "value": 0.24 if config.SITUATION_COLORS else 1,
            }
        layers.append({
            "data": {"name": "situation_edges"},
            "mark": {
                "type": "rule", "clip": True, "color": border_color,
                "strokeWidth": config.LINE_WIDTH["profile_footer_divider"],
                "opacity": config.TRANSPARENCY["profile_footer_divider_situation"],
            },
            "encoding": {
                "y2": bottom,
                "strokeDash": {"condition": {"test": "datum.type === 'УВ'", "value": [1, 0]}, "value": [4, 3]},
            },
        })
        layers.append({
            "data": {"name": "situation_labels"},
            "mark": {
                "type": "text", "clip": True, "fontStyle": "italic", "color": to_hex(config.COLOR["bottom_text"]),
                "fontSize": config.FONT_SIZE["bottom_medium"],
            },
            "encoding": {
                "y": {"value": {"expr": "height - 13"}},
                "text": {"field": "type", "type": "nominal"},
                "tooltip": tooltip,
            },
        })

    special_edges = []
    markers = []
    for number, row in enumerate(borders, 1):
        if row["point"] not in points or not row["type"]:
            continue
        border = SituationBorder(number, **row)
        point = {**points[border.point], "type": border.type}
        special_edges.append(point)
        markers.extend(
            {**point, "direction": border.marker_direction(), "position": position}
            for position in (0.15, 0.33, 0.51, 0.69, 0.87)
        )
    if special_edges:
        datasets.update(situation_special_edges=special_edges, situation_markers=markers)
        layers.extend([
            {
                "data": {"name": "situation_special_edges"},
                "mark": {"type": "rule", "clip": True, "color": border_color, "strokeWidth": 2},
                "encoding": {"y2": bottom, "tooltip": tooltip},
            },
            {
                "data": {"name": "situation_markers"},
                "mark": {"type": "point", "clip": True, "filled": True, "color": border_color, "size": 36},
                "encoding": {
                    "y": {"value": {"expr": "scale('y', datum.y) + (height - scale('y', datum.y)) * datum.position"}},
                    "shape": {
                        "field": "direction", "type": "nominal", "legend": None,
                        "scale": {"domain": ["left", "right"], "range": ["triangle-left", "triangle-right"]},
                    },
                    "tooltip": tooltip,
                },
            },
        ])
    overlays = []
    if waterlines:
        datasets["situation_waterlines"] = waterlines
        overlays.append({
            "data": {"name": "situation_waterlines"},
            "mark": {
                "type": "rule", "clip": True, "color": to_hex(config.COLOR["water_line"]),
                "strokeWidth": config.LINE_WIDTH["water_line"],
            },
            "encoding": {"x2": {"field": "x2"}, "y2": {"field": "y2"}, "tooltip": tooltip},
        })
    return datasets, layers, overlays
