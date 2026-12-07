"""Расчёты по пикетажу и урезам воды продольного профиля."""

from collections import Counter

from hydraulic.lib import station_from_title
from hydraulic.profile_validation import is_number


def station_distance(profile_id: str, profile: dict, distances: dict) -> float | None:
    return distances.get(profile_id, station_from_title(profile["title"]))


def water_surface_slopes(observations: dict[str, tuple[float | None, float | None]]) -> dict[str, float]:
    """Безразмерный уклон между соседями створа, на краях — по ближайшей паре."""
    stations = sorted(
        ((distance, profile_id, level) for profile_id, (distance, level) in observations.items() if is_number(distance)),
    )
    if len(stations) < 2:
        return {}

    counts = Counter(distance for distance, _, _ in stations)
    slopes = {}
    last_index = len(stations) - 1
    for index, (distance, profile_id, _) in enumerate(stations):
        x1, _, h1 = stations[max(0, index - 1)]
        x2, _, h2 = stations[min(last_index, index + 1)]
        if any(counts[x] != 1 for x in (x1, distance, x2)) or not is_number(h1) or not is_number(h2):
            continue
        slope = (h1 - h2) / (x2 - x1)
        if is_number(slope):
            slopes[profile_id] = slope
    return slopes
