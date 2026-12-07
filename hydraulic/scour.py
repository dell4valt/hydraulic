"""Геометрия прогнозируемого профиля размыва по рис. 9 ВСН 163-83."""

import re
from math import isfinite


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


def build_scour_line(
    left: Slope,
    right: Slope,
    left_retreat: float,
    right_retreat: float,
    bed: float,
    scour: float,
    *,
    elastic_bend: bool,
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

    return [point for index, point in enumerate(vertices) if index == 0 or point != vertices[index - 1]]
