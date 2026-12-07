"""Расчёты по пикетажу и урезам воды продольного профиля."""

from collections import Counter

from hydraulic.lib import station_from_title
from hydraulic.profile_validation import is_number


def station_distance(profile_id: str, profile: dict, distances: dict) -> float | None:
    return distances.get(profile_id, station_from_title(profile["title"]))


def water_surface_slopes(observations: dict[str, tuple[float | None, float | None]]) -> dict[str, float]:
    """Безразмерный уклон на участке до следующего створа, для последнего — от предыдущего."""
    stations = sorted(
        ((distance, profile_id, level) for profile_id, (distance, level) in observations.items() if is_number(distance)),
    )
    counts = Counter(distance for distance, _, _ in stations)
    slopes = {}
    for index, (left, right) in enumerate(zip(stations, stations[1:])):
        x1, first, h1 = left
        x2, last, h2 = right
        if counts[x1] != 1 or counts[x2] != 1 or not is_number(h1) or not is_number(h2):
            continue
        slope = (h1 - h2) / (x2 - x1)
        if is_number(slope):
            slopes[first] = slope
            if index == len(stations) - 2:
                slopes[last] = slope
    return slopes
