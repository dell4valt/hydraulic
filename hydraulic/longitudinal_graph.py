"""Чертёж продольного профиля для печати и отчёта."""

from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from math import ceil, isfinite
from textwrap import fill

import numpy as np
from matplotlib.colors import to_hex
from matplotlib.figure import Figure
from matplotlib.ticker import AutoLocator, FixedLocator

from hydraulic.precision import display, plot_station_label, station_label
from hydraulic import config


WATER_SLOPE = "Уклон свободной поверхности, ‰"


@dataclass(frozen=True)
class LongitudinalStation:
    number: int
    distance: float | None
    elevations: Mapping[str, float]
    water_slope: float | None = None


_LEVEL_STYLES = {
    "Низшее дно": ("profile_bottom", "-"),
    "Урез воды": ("water_line", "-"),
    "Предельный размыв": ("erosion_limit_line", "--"),
    "Верхняя граница сооружения": ("top_limit_line", "-."),
    "РУВВ": ("water_reference_line", "--"),
}
_OTHER_COLORS = ("#007e69", "#844a94", "#b76300", "#38597d", "#8d5968", "#577a1e")


def _number(value: float) -> str:
    return display(value, "station")


def _picket(distance: float) -> str:
    return plot_station_label(distance)


def _water_level(name: str) -> bool:
    return name in {"Урез воды", "РУВВ"} or name.startswith("Обеспеченность ")


def profile_line_levels(profile):
    occurrences = {}
    for line in profile["top_limits"]:
        name = line["description"].strip() or "Без названия"
        occurrences[name] = occurrences.get(name, 0) + 1
        suffix = f" ({occurrences[name]})" if occurrences[name] > 1 else ""
        yield f"Линия «{name}»{suffix}", line["elevation"]


def _level_style(name: str, index: int) -> tuple[str, str, float]:
    if name in _LEVEL_STYLES:
        style, linestyle = _LEVEL_STYLES[name]
        color = config.COLOR[style]
        width = config.LINE_WIDTH.get(style, 1.8)
    else:
        color = _OTHER_COLORS[index % len(_OTHER_COLORS)]
        linestyle = ("-", "--", "-.", ":")[(index // len(_OTHER_COLORS)) % 4]
        width = 1.8
    if name.startswith("Обеспеченность "):
        probability = name.removeprefix("Обеспеченность ").partition("%")[0].strip()
        color = config.LONGITUDINAL_PROBABILITY_COLORS.get(probability, color)
    elif name.startswith("Линия «"):
        color = config.LONGITUDINAL_LINE_COLORS.get(name, config.COLOR["top_limit_line"])
    else:
        color = config.LONGITUDINAL_LINE_COLORS.get(name, color)
    return to_hex(color), linestyle, width


def normalize_probability_label(level: str) -> str:
    if level.startswith("Обеспеченность ") and not level.startswith("Обеспеченность «"):
        return level.replace(" %", "%", 1)
    return level


def longitudinal_level_colors(levels):
    return [_level_style(level, index)[0] for index, level in enumerate(levels)]


def _label_lanes(positions, values, units_per_point, font_size, vertical):
    """Разносит близкие подписи по высоте, сохраняя их продольные координаты."""
    groups = []
    for position, value in zip(positions, values):
        half_width = (font_size * (1 if vertical else 0.65 * len(value)) + 4) * units_per_point / 2
        left, right = position - half_width, position + half_width
        if not groups or left > groups[-1][0]:
            groups.append((right, [0], [right]))
            continue
        edge, lanes, right_edges = groups[-1]
        lane = next((index for index, end in enumerate(right_edges) if left > end), len(right_edges))
        if lane == len(right_edges):
            right_edges.append(right)
        else:
            right_edges[lane] = right
        lanes.append(lane)
        groups[-1] = (max(edge, right), lanes, right_edges)
    offsets = [lane - (len(edges) - 1) / 2 for _, lanes, edges in groups for lane in lanes]
    return offsets, max((len(edges) for _, _, edges in groups), default=1)


def _draw_sheet(stations, levels, styles, metric_axis, y_limits, y_ticks, page, total, horizontal_scale=None):
    x = np.array([station.distance if metric_axis else station.number for station in stations], dtype=float)
    padding = (x[-1] - x[0]) * 0.055 or 0.5
    limits = (x[0] - padding, x[-1] + padding)

    format_station = station_label if horizontal_scale is not None else _picket
    level_rows = [(fill(f"{normalize_probability_label(level)}, м", width=24), [
        display(value, "elevation") if isfinite(value := station.elevations.get(level, np.nan)) else "—"
        for station in stations
    ], styles[level]) for level in levels]
    rows = [
        ("Пикетаж", [format_station(station.distance) if station.distance is not None else "—"
                     for station in stations], None),
        ("№ створа", [str(station.number) for station in stations], None),
        ("Расстояние, м", [
            _number(abs(right.distance - left.distance))
            if left.distance is not None and right.distance is not None else "—"
            for left, right in zip(stations, stations[1:])
        ], None),
        *level_rows,
    ]
    if any(station.water_slope is not None for station in stations):
        rows.insert(3, (fill(WATER_SLOPE, width=22), [
            display(station.water_slope, "slope") if station.water_slope is not None else "—" for station in stations
        ], None))
    width, height = config.PROFILE_SIZE
    # Extend the station area when the whole profile is placed on one sheet.
    label_width = width * 0.20
    plot_width = (width - label_width) * max(1, len(stations) / 12)
    if horizontal_scale is not None:
        plot_width = (limits[1] - limits[0]) * 1000 / horizontal_scale / 25.4 / 0.935
    units_per_point = (limits[1] - limits[0]) / (0.935 * plot_width * 72)
    interval_centers = (x[:-1] + x[1:]) / 2
    layouts = []
    for name, values, style in rows:
        positions = interval_centers if name == "Расстояние, м" else x
        font_size = config.FONT_SIZE["bottom_small" if style else "bottom_main"]
        lanes, lane_count = _label_lanes(positions, values, units_per_point, font_size, style is not None)
        line_height = 16 if style else 10
        layouts.append((positions, font_size, lanes, line_height, line_height * lane_count))
    boundaries = np.r_[0, np.cumsum([layout[-1] for layout in layouts])]
    footer_height = boundaries[-1] * 0.035

    figure = Figure(figsize=(label_width + plot_width, max(height, 9.5 + footer_height)), facecolor="white")
    grid = figure.add_gridspec(
        2, 2, width_ratios=(label_width, plot_width), height_ratios=(8.6, footer_height),
        left=0.035, right=0.97, top=0.9, bottom=0.02, wspace=0, hspace=0,
    )
    axis = figure.add_subplot(grid[0, 1])
    footer = figure.add_subplot(grid[1, 1], sharex=axis)
    labels = figure.add_subplot(grid[1, 0], sharey=footer)

    notes = []
    if not metric_axis:
        notes.append("По горизонтали — порядок створов в проекте, без масштаба")
    if total > 1 and config.LONGITUDINAL_SHOW_SHEET_NUMBER:
        notes.append(f"Лист {page} из {total}")
    if notes:
        figure.text(0.97, 0.005, "   ".join(notes), ha="right", fontsize=config.FONT_SIZE["bottom_small"])

    axis.set_xlim(limits)
    axis.set_ylim(*y_limits)
    from hydraulic.graph import style_profile_axes

    style_profile_axes(axis, "Продольный профиль")
    axis.yaxis.set_major_locator(FixedLocator(y_ticks))
    bottom_tick = axis.yaxis.get_major_ticks(len(y_ticks))[0]
    bottom_tick.label1.set_visible(False)
    bottom_tick.label2.set_visible(False)
    axis.tick_params(axis="x", which="both", labelbottom=False)

    series = {level: np.array([station.elevations.get(level, np.nan) for station in stations]) for level in levels}
    guide_top = np.maximum.reduce([
        np.where(np.isfinite(values), values, y_limits[0]) for values in series.values()
    ])
    bottom = series.get("Низшее дно")
    if bottom is not None:
        guide_top = np.where(np.isfinite(bottom), bottom, guide_top)
    axis.vlines(
        x, y_limits[0], guide_top, colors=config.COLOR["profile_point_line"],
        linewidth=config.LINE_WIDTH["profile_point_line"], zorder=1,
    )
    for level, values in series.items():
        color, linestyle, line_width = styles[level]
        axis.plot(
            x, values, color=color, linestyle=linestyle, linewidth=line_width,
            marker="o", markersize=4, label=normalize_probability_label(level), zorder=10 if level == "Низшее дно" else 5,
        )
        if bottom is not None and config.LONGITUDINAL_WATER_FILL and _water_level(level):
            axis.fill_between(
                x, bottom, values, where=values >= bottom, interpolate=True,
                color=config.COLOR["water_fill"], alpha=0.2, zorder=2,
            )

    border = config.COLOR["border"]
    divider = config.LINE_WIDTH["profile_footer_divider"]
    alpha = config.TRANSPARENCY["profile_footer_divider"]
    footer.set_ylim(boundaries[-1], 0)
    footer.set_axis_off()
    labels.set_xlim(0, 1)
    labels.set_axis_off()
    frame = {"color": border, "linewidth": config.LINE_WIDTH["profile_bottom"], "clip_on": False, "zorder": 4}
    footer.vlines(limits, 0, boundaries[-1], **frame)
    footer.hlines(boundaries, *limits, **frame)
    labels.hlines(boundaries, 0, 1, **frame)
    labels.vlines(0, 0, boundaries[-1], **frame)

    level_names = iter(levels)
    for index, ((name, values, style), (positions, font_size, lanes, line_height, _)) in enumerate(zip(rows, layouts)):
        level_name = next(level_names) if style is not None else None
        top, bottom_edge = boundaries[index:index + 2]
        y = (top + bottom_edge) / 2
        labels.text(
            0.05, y, name, va="center", color=config.COLOR["bottom_text"],
            fontsize=config.FONT_SIZE["bottom_medium"],
        )
        if style is not None:
            color, linestyle, line_width = style
            labels.plot((0.82, 0.96), (y, y), color=color, linestyle=linestyle, linewidth=line_width)

        if name == "Расстояние, м":
            footer.vlines(x, top, bottom_edge, color=border, linewidth=divider, alpha=alpha)
        else:
            tick_length = 1.5
            tick_width = divider * 1.3
            footer.vlines(x, top, top + tick_length, color=border, linewidth=tick_width, alpha=alpha)
            footer.vlines(x, bottom_edge - tick_length, bottom_edge, color=border, linewidth=tick_width, alpha=alpha)
        for col, (position, value, lane) in enumerate(zip(positions, values, lanes)):
            gid = "profile_station" if name == "Пикетаж" else None
            if level_name is not None:
                elevation = stations[col].elevations.get(level_name, np.nan)
                if isfinite(elevation):
                    gid = f"dxf_elevation:{elevation:.2f}"
            footer.text(
                position, y + lane * line_height, value,
                gid=gid,
                ha="center", va="center", color=config.COLOR["bottom_text"], fontsize=font_size,
                rotation="vertical" if style else "horizontal",
            )
    return figure


def longitudinal_profile_figures(
    stations: Sequence[LongitudinalStation], levels: Sequence[str], *, horizontal_scale: int | None = None,
) -> list[Figure]:
    """Строит листы чертежа с общей вертикальной шкалой и повтором граничных створов."""
    values = [
        value for station in stations for level in levels
        if isfinite(value := station.elevations.get(level, np.nan))
    ]
    if not values:
        raise ValueError("Для построения нужна хотя бы одна отметка выбранного уровня.")
    distances = {station.distance for station in stations}
    metric_axis = None not in distances and len(distances) == len(stations)
    ordered = sorted(stations, key=lambda station: station.distance if metric_axis else station.number)
    low, high = min(values), max(values)
    padding = (high - low) * 0.10 or 0.5
    ticks = AutoLocator().tick_values(low - padding, high + padding)
    lower = next(tick for tick in reversed(ticks) if tick <= low)
    tick_tolerance = (ticks[1] - ticks[0]) * 1e-8
    upper = next(tick for tick in ticks if tick > high + tick_tolerance)
    y_limits = (lower, upper)
    y_ticks = ticks[(ticks >= lower) & (ticks <= upper)]
    styles = {level: _level_style(level, index) for index, level in enumerate(levels)}

    if horizontal_scale is not None:
        if not metric_axis or len(stations) < 2 or not all(map(isfinite, distances)):
            raise ValueError("Укажите разные расстояния минимум для двух створов.")
        if horizontal_scale <= 0:
            raise ValueError("Знаменатель масштаба должен быть положительным.")
        return [_draw_sheet(ordered, levels, styles, True, y_limits, y_ticks, 1, 1, horizontal_scale)]

    if not config.LONGITUDINAL_SPLIT_SHEETS:
        return [_draw_sheet(ordered, levels, styles, metric_axis, y_limits, y_ticks, 1, 1)]

    # Adjacent sheets share one station so their intervening reach remains visible.
    sheet_width, sheet_height = config.LONGITUDINAL_SHEET_FORMATS[config.LONGITUDINAL_SHEET_FORMAT]
    # Subtract binding and frame margins and keep the A4 landscape density as a reference.
    station_capacity = max(2, round(12 * (sheet_width - 30) / (297 - 30)))
    level_capacity = max(1, round(7 * (sheet_height - 20) / (210 - 20)))
    station_step = station_capacity - 1
    station_pages = max(1, ceil((len(ordered) - 1) / station_step))
    level_pages = ceil(len(levels) / level_capacity)
    sheets = []
    for station_index in range(station_pages):
        start = station_index * station_step
        for level_index in range(level_pages):
            level_start = level_index * level_capacity
            sheets.append(_draw_sheet(
                ordered[start:start + station_capacity], levels[level_start:level_start + level_capacity],
                styles, metric_axis, y_limits, y_ticks, len(sheets) + 1, station_pages * level_pages,
            ))
    return sheets
