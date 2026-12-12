"""Изменение точек профиля и связанных с ними индексов."""

from bisect import bisect_left
from math import isfinite

from hydraulic.profile_validation import validate_profile_sectors


def check_profile_points(points: list[dict]) -> None:
    if len(points) < 2:
        raise ValueError("В профиле должно остаться не меньше двух точек.")
    if any(value is None or not isfinite(value) for point in points for value in (point["x"], point["y"])):
        raise ValueError("Заполните пикетажи и отметки всех точек профиля.")
    x = [point["x"] for point in points]
    if x[0] == x[-1] or any(left > right for left, right in zip(x, x[1:])):
        raise ValueError("Пикетаж должен идти по возрастанию, а ширина профиля должна быть положительной.")


def point_shift_bounds(points, indices):
    """Общий диапазон сдвига для всех выделенных цепочек точек."""
    group = set(indices)
    lower = max((points[i - 1]["x"] - points[i]["x"] for i in group if i and i - 1 not in group), default=None)
    upper = min((points[i + 1]["x"] - points[i]["x"] for i in group
                 if i + 1 < len(points) and i + 1 not in group), default=None)
    return lower, upper


def move_profile_points(points, indices, dx, dy, *, exact=False):
    check_profile_points(points)
    lower, upper = point_shift_bounds(points, indices)
    shift = max(lower if lower is not None else dx, min(dx, upper if upper is not None else dx))
    if exact and shift != dx:
        raise ValueError("При таком сдвиге точки выйдут за соседние пикетажи.")
    group = set(indices)
    updated = points.copy()
    for i in group:
        x = points[i]["x"] + shift
        # Сохраняем точный пикетаж соседа при образовании вертикальной стенки.
        if i and i - 1 not in group and shift == points[i - 1]["x"] - points[i]["x"]:
            x = points[i - 1]["x"]
        if i + 1 < len(points) and i + 1 not in group and shift == points[i + 1]["x"] - points[i]["x"]:
            x = points[i + 1]["x"]
        updated[i] = {"x": x, "y": points[i]["y"] + dy}
    check_profile_points(updated)
    return updated


def _reindex(rows: list[dict], fields: tuple[str, ...], mapping: list[int]) -> list[dict]:
    return [
        {**row, **{
            field: mapping[row[field]]
            for field in fields if type(row[field]) is int and 0 <= row[field] < len(mapping)
        }}
        for row in rows
    ]


def _updates(points, sectors, situation, borders, mapping) -> dict:
    return {
        "points": points,
        "sectors": _reindex(sectors, ("start_point", "end_point"), mapping),
        "situation": _reindex(situation, ("start_point", "end_point"), mapping),
        "borders": _reindex(borders, ("point",), mapping),
    }


def insert_profile_point(points, sectors, situation, borders, index, x, y) -> dict:
    """Вставляет точку в указанную позицию, сохраняя привязки к прежним точкам."""
    updated = [*points[:index], {"x": x, "y": y}, *points[index:]]
    check_profile_points(updated)
    last = len(points) - 1
    changes = _updates(updated, sectors, situation, borders, [
        old if old < index else old + 1 for old in range(len(points))
    ])
    for sector in changes["sectors"]:
        if index == 0 and sector["start_point"] == 1:
            sector["start_point"] = 0
        if index == len(points) and sector["end_point"] == last:
            sector["end_point"] = last + 1
    return changes


def delete_profile_points(points, sectors, situation, borders, indexes) -> dict:
    """Удаляет выбранные точки и сохраняет порядок привязанных границ."""
    check_profile_points(points)
    deleted = set(indexes)
    retained = [index for index in range(len(points)) if index not in deleted]
    updated = [points[index] for index in retained]
    check_profile_points(updated)

    anchors = {old: new for new, old in enumerate(retained)}
    anchors[0] = 0
    anchors[len(points) - 1] = len(updated) - 1
    candidates = [(points[index]["x"], index) for index in retained]

    def nearest(index: int, lower: int, upper: int) -> int:
        x = points[index]["x"]
        right = bisect_left(candidates, (x, index), lower, upper + 1)
        return min(
            range(max(lower, right - 1), min(upper + 1, right + 1)),
            key=lambda new: (abs(candidates[new][0] - x), abs(retained[new] - index)),
        )

    if sectors:
        validate_profile_sectors(sectors, len(points))
        boundaries = [0, *(sector["end_point"] for sector in sectors)]
        fixed = [position for position, old in enumerate(boundaries) if old in anchors]
        for left, right in zip(fixed, fixed[1:]):
            lower, upper = anchors[boundaries[left]], anchors[boundaries[right]]
            if upper - lower < right - left:
                raise ValueError("После удаления одному или нескольким расчётным участкам не хватит граничных точек.")
            for position in range(left + 1, right):
                old = boundaries[position]
                lower = nearest(old, lower + 1, upper - (right - position))
                anchors[old] = lower

    mapping = [0] * len(points)
    for index, mapped in anchors.items():
        mapping[index] = mapped
    ordered = sorted(anchors)
    for left, right in zip(ordered, ordered[1:]):
        for index in range(left + 1, right):
            mapping[index] = nearest(index, anchors[left], anchors[right])
    return _updates(updated, sectors, situation, borders, mapping)
