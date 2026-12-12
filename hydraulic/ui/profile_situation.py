"""Слои ситуации для интерактивного графика поперечного профиля."""

from matplotlib.colors import to_hex

from hydraulic import config
from hydraulic.models import SituationBorder, SituationSector, WaterSection


# Основание каждого треугольника лежит на линии бровки, как на расчётном профиле.
_BORDER_MARKER_SHAPES = ["M0,-1L-1.5,0L0,1Z", "M0,-1L1.5,0L0,1Z"]
_BORDER_MARKER_LIMIT = 9


def situation_types(sections: list[dict]) -> dict[str, str]:
    """Справочное написание приоритетнее первого варианта из проекта."""
    names = {name.casefold(): name for group in SituationSector.CATEGORIES.values() for name in group}
    for row in sections:
        name = " ".join((row["type"] or "").split())
        if name:
            names.setdefault(name.casefold(), name)
    return names


def situation_name(names: dict[str, str], value: str | None) -> str:
    name = " ".join((value or "").split())
    return names.get(name.casefold(), name)


def bank_type(points, valid, water_spans, index):
    """Сначала учитываем ближайший урез, затем уклон и середину профиля."""
    x = points[index]["x"]
    edges = [
        (abs(points[edge]["x"] - x), side)
        for start, end in water_spans
        for edge, side in ((start, "левая"), (end, "правая"))
        if edge in valid
    ]
    if edges:
        nearest = min(edges)[0]
        sides = {side for distance, side in edges if distance == nearest}
        if len(sides) == 1:
            return "бровка " + sides.pop()

    left = max((i for i in valid if i < index), default=index)
    right = min((i for i in valid if i > index), default=index)
    difference = points[right]["y"] - points[left]["y"]
    if difference:
        return "бровка левая" if difference < 0 else "бровка правая"
    middle = (points[min(valid)]["x"] + points[max(valid)]["x"]) / 2
    return "бровка левая" if x <= middle else "бровка правая"


def profile_waterlines(points, sections, manual_water_elevation, manual_waterline):
    """Общие границы воды для поперечного профиля и карты."""
    waterlines = []
    for number, row in enumerate(sections, 1):
        start, end, kind = row["start_point"], row["end_point"], row["type"]
        if start not in points or end not in points or start >= end or not kind:
            continue
        sector = SituationSector(number, kind, start, end)
        level = sector.water_elevation(
            (points[start]["x"], points[start]["y"]), (points[end]["x"], points[end]["y"]),
        )
        if level is not None and manual_waterline is not True:
            waterlines.append({
                "x": points[start]["x"], "y": points[start]["y"],
                "x2": points[end]["x"], "y2": points[end]["y"], "type": kind,
            })

    if not waterlines and manual_water_elevation is not None and manual_waterline is not False:
        x = [point["x"] for point in points.values()]
        y = [point["y"] for point in points.values()]
        if all(left <= right for left, right in zip(x, x[1:])):
            section = WaterSection.from_surveyed_level(x, y, manual_water_elevation)
            if section is not None:
                waterlines.extend(
                    {"x": sx[0], "x2": sx[-1], "y": manual_water_elevation,
                     "y2": manual_water_elevation, "type": "УВ"}
                    for sx, _, _ in section.segments if sx[0] < sx[-1]
                )

    return waterlines


def situation_layers(
    points: dict[int, dict], sections: list[dict], borders: list[dict], *, select_section: bool = False,
    highlight_section: bool = False, manual_water_elevation: float | None = None,
    manual_waterline: bool | None = None,
) -> tuple[dict, list, list]:
    datasets = {}
    layers = []
    area_points = []
    boundaries = []
    labels = []
    waterlines = profile_waterlines(points, sections, manual_water_elevation, manual_waterline)
    tooltip = [{"field": "type", "type": "nominal", "title": "Ситуация"}]
    for number, row in enumerate(sections, 1):
        start, end, kind = row["start_point"], row["end_point"], row["type"]
        if start not in points or end not in points or start >= end or not kind:
            continue
        sector = SituationSector(number, kind, start, end)
        color = sector.get_color()
        area_points.extend(
            {**points[index], "section": number, "type": kind, "fill": color}
            for index in range(start, end + 1) if index in points
        )
        boundaries.extend(
            {**points[index], "type": kind, "section": number, "water": sector.is_water(kind)}
            for index in (start, end)
        )
        labels.append({"x": (points[start]["x"] + points[end]["x"]) / 2, "type": kind, "section": number})

    bottom = {"value": "height"}
    border_color = to_hex(config.COLOR["border"])
    if area_points:
        datasets.update(situation_areas=area_points, situation_edges=boundaries, situation_labels=labels)
        area = {
            "name": "situation_fill",
            "data": {"name": "situation_areas"},
            "mark": {"type": "area", "clip": True},
            "encoding": {
                "y2": bottom, "order": {"value": None}, "detail": {"field": "section", "type": "nominal"},
                "fill": {"field": "fill", "type": "nominal", "scale": None}
                if config.SITUATION_COLORS else {"value": "transparent"},
                "opacity": {"value": 0.24 if config.SITUATION_COLORS else 1},
                "tooltip": tooltip,
            },
        }
        layers.append(area)
        params = []
        opacity_conditions = []
        if select_section:
            area["mark"].update(cursor="pointer")
            params.append({
                "name": "situation_section",
                "select": {
                    "type": "point", "fields": ["section"], "toggle": False, "on": "@situation_fill_marks:click",
                },
            })
            opacity_conditions.append({"param": "situation_section", "empty": False, "value": 0.48})
        if highlight_section:
            params.append({
                "name": "hovered_situation",
                "select": {
                    "type": "point", "fields": ["section"], "toggle": False,
                    "on": "@situation_fill_marks:pointerover", "clear": "@situation_fill_marks:pointerout",
                },
            })
            opacity_conditions.append({"param": "hovered_situation", "empty": False, "value": 0.34})
        if params:
            area["params"] = params
            area["encoding"]["opacity"]["condition"] = opacity_conditions
        edge_width = config.LINE_WIDTH["profile_footer_divider"]
        edges = {
            "data": {"name": "situation_edges"},
            "mark": {
                "type": "rule", "clip": True, "color": border_color,
                "strokeWidth": edge_width,
                "opacity": config.TRANSPARENCY["profile_footer_divider_situation"],
            },
            "encoding": {
                "y2": bottom,
                "strokeDash": {"condition": {"test": "datum.water", "value": [1, 0]}, "value": [4, 3]},
            },
        }
        layers.append(edges)
        if highlight_section:
            hovered = {"param": "hovered_situation", "empty": False}
            edges["transform"] = [{"filter": {"not": hovered}}]
            layers.append({
                **edges,
                "name": "situation_hover_edges",
                "transform": [{"filter": hovered}],
                "mark": {**edges["mark"], "strokeWidth": edge_width + 1},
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
            {**point, "direction": border.marker_direction(), "marker_index": index}
            for index in range(_BORDER_MARKER_LIMIT)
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
                "transform": [
                    {"calculate": "clamp(scale('y', datum.y), 0, height)", "as": "edge_top"},
                    {
                        "calculate": f"min({_BORDER_MARKER_LIMIT}, floor((height - datum.edge_top) / 12))",
                        "as": "marker_count",
                    },
                    {"filter": "datum.marker_index < datum.marker_count"},
                ],
                "mark": {"type": "point", "clip": True, "filled": True, "color": border_color, "size": 64},
                "encoding": {
                    "y": {"value": {"expr": (
                        "datum.edge_top + (height - datum.edge_top) * (datum.marker_index + 0.5) / datum.marker_count"
                    )}},
                    "shape": {
                        "field": "direction", "type": "nominal", "legend": None,
                        "scale": {"domain": ["left", "right"], "range": _BORDER_MARKER_SHAPES},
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
