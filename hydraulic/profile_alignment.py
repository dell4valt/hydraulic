"""Совмещение поперечников и нижняя огибающая по ВСН 163-83."""

from bisect import bisect_right
from itertools import combinations
from math import isfinite

from hydraulic.scour import Point


def lower_envelope(profiles: list[list[Point]]) -> list[Point]:
    """Строит огибающую ломаных на общей части, включая пересечения отрезков."""
    if len(profiles) < 2 or any(len(profile) < 2 for profile in profiles):
        raise ValueError("Для совмещения нужны как минимум два поперечника.")
    if any(
        not all(isfinite(x) and isfinite(y) for x, y in profile)
        or any(left[0] > right[0] for left, right in zip(profile, profile[1:]))
        for profile in profiles
    ):
        raise ValueError("Пикетаж каждого поперечника должен идти по возрастанию.")

    coordinates = [[x for x, _ in profile] for profile in profiles]
    start = max(xs[0] for xs in coordinates)
    end = min(xs[-1] for xs in coordinates)
    if start >= end:
        raise ValueError("У совмещённых поперечников нет общего участка положительной ширины.")
    breaks = sorted({start, end, *(x for xs in coordinates for x in xs if start < x < end)})
    envelope = []
    for left, right in zip(breaks, breaks[1:]):
        spans = []
        for xs, profile in zip(coordinates, profiles):
            index = bisect_right(xs, left) - 1
            x1, y1 = profile[index]
            x2, y2 = profile[index + 1]
            slope = (y2 - y1) / (x2 - x1)
            spans.append((y1 + (left - x1) * slope, y1 + (right - x1) * slope))
        fractions = {0.0, 1.0}
        for (a0, a1), (b0, b1) in combinations(spans, 2):
            before, after = a0 - b0, a1 - b1
            if before * after < 0:
                fractions.add(before / (before - after))
        for fraction in sorted(fractions):
            position = right if fraction == 1 else left + (right - left) * fraction
            elevation = min(y1 if fraction == 0 else y2 if fraction == 1 else y1 + (y2 - y1) * fraction
                            for y1, y2 in spans)
            point = (position, elevation)
            if not envelope or point != envelope[-1]:
                envelope.append(point)
    return envelope
