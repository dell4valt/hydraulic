"""Геометрия прогнозируемого профиля размыва по рис. 9 ВСН 163-83."""

import re
from math import isfinite, radians, tan


Point = tuple[float, float]
Slope = tuple[Point, Point]

CHANNEL_PROCESSES = {
    "free_meandering": "Свободное меандрирование",
    "limited_meandering": "Ограниченное меандрирование",
    "incomplete_meandering": "Незавершённое меандрирование",
    "ribbon_ridge": "Ленточногрядовый",
    "alternate_bar": "Побочневый",
    "mid_channel_bar": "Осередковый",
    "channel_braiding": "Русловая многорукавность",
    "floodplain_braiding": "Пойменная многорукавность",
    "mountain_floodplain_braiding": "Горная пойменная многорукавность",
    "valley_wandering": "Долинное блуждание",
}
VERTICAL_PROCESSES = {"ribbon_ridge", "alternate_bar"}
REDUCED_SURVEY_PROCESSES = VERTICAL_PROCESSES | {"limited_meandering"}


def horizontal_scour_line(points: list[Point], elevation: float | None) -> list[Point]:
    """Горизонталь ППР между крайними пикетами съёмки."""
    if elevation is None or not isfinite(elevation) or len(points) < 2:
        return []
    start, end = points[0][0], points[-1][0]
    if start >= end or elevation > min(y for _, y in points):
        return []
    return [(start, elevation), (end, elevation)]


def parse_scour_profile(text: str) -> list[Point]:
    """Читает пары пикетажа и отметки из двух колонок."""
    points = []
    for row, line in enumerate(text.splitlines(), 1):
        if not line.strip():
            continue
        columns = re.split(r"[;\s]+", line.strip())
        try:
            x, elevation = (float(column.replace(",", ".")) for column in columns)
        except ValueError:
            raise ValueError(f"Строка {row}: укажите пикетаж и отметку через пробел, табуляцию или точку с запятой.") from None
        if not all(map(isfinite, (x, elevation))) or (points and x < points[-1][0]):
            raise ValueError(f"Строка {row}: проверьте значения и порядок пикетажа.")
        points.append((x, elevation))
    if len(points) < 2 or points[0][0] == points[-1][0]:
        raise ValueError("Укажите хотя бы две точки с разным пикетажем.")
    return points


def retreat_from_widths(maximum_width: float, section_width: float) -> float:
    """Отступление каждой бровки по п. 9.10, формула (26)."""
    if not all(map(isfinite, (maximum_width, section_width))) or not 0 < section_width <= maximum_width:
        raise ValueError("Максимальная ширина участка должна быть не меньше положительной ширины в створе.")
    return max(20.0, (maximum_width - section_width) / 2)



def _cross(a: Point, b: Point) -> float:
    return a[0] * b[1] - a[1] * b[0]


def _intersection_parameters(start: Point, end: Point, ground_start: Point, ground_end: Point) -> list[float]:
    """Параметры пересечения прямой размыва с отрезком профиля дна."""
    direction = (end[0] - start[0], end[1] - start[1])
    ground = (ground_end[0] - ground_start[0], ground_end[1] - ground_start[1])
    offset = (ground_start[0] - start[0], ground_start[1] - start[1])
    denominator = _cross(direction, ground)
    if denominator:
        position = _cross(offset, direction) / denominator
        return [_cross(offset, ground) / denominator] if 0 <= position <= 1 else []
    if _cross(offset, direction) or direction == (0, 0):
        return []
    axis = 0 if abs(direction[0]) >= abs(direction[1]) else 1
    return [offset[axis] / direction[axis], (offset[axis] + ground[axis]) / direction[axis]]


def bounded_scour_line(points, elevation, start, end, left_angle=None, right_angle=None):
    """Горизонталь между заданными пикетами и откосы до пересечения с землёй."""
    if not start < end:
        raise ValueError("Левая граница ППР должна быть раньше правой по пикетажу.")
    toes = [(start, elevation), (end, elevation)]
    ends = toes.copy()
    for index, direction, angle in ((0, -1, left_angle), (1, 1, right_angle)):
        if angle is None:
            continue
        if not 0 < angle <= 90:
            raise ValueError("Угол откоса к горизонту должен быть больше 0° и не больше 90°.")
        x, y = toes[index]
        dx, dy = (0, 1) if angle == 90 else (direction, tan(radians(angle)))
        hit = min((
            distance for left, right in zip(points, points[1:])
            for distance in _intersection_parameters((x, y), (x + dx, y + dy), left, right)
            if distance >= 0
        ), default=None)
        if hit is None:
            side = "Левый" if index == 0 else "Правый"
            raise ValueError(f"{side} откос не пересекает линию земли в границах съёмки.")
        ends[index] = (x + dx * hit, y + dy * hit)
    vertices = [ends[0], *toes, ends[1]]
    return [point for i, point in enumerate(vertices) if i == 0 or point != vertices[i - 1]]


def join_scour_line_to_bed(
    line: list[Point], bed_profile: list[Point], *, join_left: bool = True, join_right: bool = True,
) -> list[Point]:
    """Обрезает или продлевает выбранные края линии до фактического профиля."""
    if len(line) < 2 or len(bed_profile) < 2 or not (join_left or join_right):
        return line

    bottom = min(y for _, y in line)
    lowest = next(index for index, (_, y) in enumerate(line) if y == bottom)
    last_lowest = lowest
    while last_lowest + 1 < len(line) and line[last_lowest + 1][1] == bottom:
        last_lowest += 1
    center = (lowest + last_lowest) / 2
    ground_segments = list(zip(bed_profile, bed_profile[1:]))
    last_segment = len(line) - 2
    left_hit = right_hit = None
    for index, (start, end) in enumerate(zip(line, line[1:])):
        if start == end:
            continue
        for ground_start, ground_end in ground_segments:
            for fraction in _intersection_parameters(start, end, ground_start, ground_end):
                # Только крайние отрезки разрешено продолжать за исходные вершины.
                if (fraction < 0 and index != 0) or (fraction > 1 and index != last_segment):
                    continue
                position = index + fraction
                point = (
                    start[0] + fraction * (end[0] - start[0]),
                    start[1] + fraction * (end[1] - start[1]),
                )
                if join_left and position < center and (left_hit is None or position > left_hit[0]):
                    left_hit = (position, point)
                elif join_right and position > center and (right_hit is None or position < right_hit[0]):
                    right_hit = (position, point)

    left_position, left_point = left_hit if left_hit is not None else (0, line[0])
    right_position, right_point = right_hit if right_hit is not None else (len(line) - 1, line[-1])
    return [
        left_point,
        *(point for index, point in enumerate(line[1:-1], 1) if left_position < index < right_position),
        right_point,
    ]

def build_scour_line(
    left: Slope,
    right: Slope,
    left_retreat: float,
    right_retreat: float,
    bed: float,
    scour: float,
    *,
    elastic_bend: bool,
    bed_profile: list[Point] | None = None,
) -> list[Point]:
    """Сопрягает смещённые склоны с горизонталью глубинного размыва."""
    values = (left_retreat, right_retreat, bed, scour, *(v for slope in (left, right) for point in slope for v in point))
    if not all(map(isfinite, values)) or min(left_retreat, right_retreat) < 0 or scour > bed:
        raise ValueError("Проверьте отметки дна и размыва и величины отступления берегов.")
    (lx, lz), (lx_inner, lz_inner) = left
    (rx_inner, rz_inner), (rx, rz) = right
    if not lx < lx_inner <= rx_inner < rx or not lz > lz_inner or not rz > rz_inner:
        raise ValueError("Выберите левый и правый склоны, направленные вниз к руслу.")

    left_dx_dz = (lx_inner - lx) / (lz_inner - lz)
    right_dx_dz = (rx_inner - rx) / (rz_inner - rz)
    left_b = lx + (bed - lz) * left_dx_dz
    right_b = rx + (bed - rz) * right_dx_dz
    if bed >= min(lz, rz) or left_b > right_b:
        raise ValueError("Выбранные склоны должны ограничивать русло на отметке существующего дна.")

    left_top = (lx - left_retreat, lz)
    right_top = (rx + right_retreat, rz)
    if elastic_bend:
        vertices = [
            left_top, (left_b - left_retreat, bed), (left_b, scour),
            (right_b, scour), (right_b + right_retreat, bed), right_top,
        ]
    else:
        left_bottom = left_top[0] + (scour - lz) * left_dx_dz
        right_bottom = right_top[0] + (scour - rz) * right_dx_dz
        if left_bottom > right_bottom:
            # Вариант «а»: при пересечении склонов выше Нр горизонталь исчезает.
            intersection_z = scour + (right_bottom - left_bottom) / (left_dx_dz - right_dx_dz)
            vertices = [left_top, (left_bottom + (intersection_z - scour) * left_dx_dz, intersection_z), right_top]
        else:
            vertices = [left_top, (left_bottom, scour), (right_bottom, scour), right_top]

    line = [point for index, point in enumerate(vertices) if index == 0 or point != vertices[index - 1]]
    if bed_profile is None:
        return line
    return join_scour_line_to_bed(line, bed_profile, join_left=left_retreat > 0, join_right=right_retreat > 0)
