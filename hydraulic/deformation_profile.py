"""Данные о деформациях для интерактивного профиля и отчёта."""

from typing import NamedTuple

import pandas as pd

from hydraulic.longitudinal import station_distance, water_surface_slopes
from hydraulic.mountain_scour import mountain_depths
from hydraulic.profile_alignment import lower_envelope
from hydraulic.profile_data import make_morfostvor
from hydraulic.profile_validation import is_number
from hydraulic.scour import (
    Point,
    REDUCED_SURVEY_PROCESSES,
    VERTICAL_PROCESSES,
    bounded_scour_line,
    build_scour_line,
    horizontal_scour_line,
    join_scour_line_to_bed,
    parse_scour_profile,
    retreat_from_widths,
)


CREST_FIELDS = {"Левая": "left_crest", "Правая": "right_crest"}


class ScourProfile(NamedTuple):
    line: list[Point]
    retreats: tuple[float, float] | None = None


def saved_point(points, coordinates):
    return next((index for index, point in enumerate(points) if list(point) == coordinates), None)


def bank_crests(points, borders, parameters):
    lowest = min(y for _, y in points)
    bottom = [index for index, (_, y) in enumerate(points) if y == lowest]
    crests = {}
    for bank, bottom_index in zip(CREST_FIELDS, (bottom[0], bottom[-1])):
        override = saved_point(points, parameters.get(CREST_FIELDS[bank]))
        candidates = [
            border["point"] for border in borders
            if border["type"].strip().casefold() == f"бровка {bank.lower()}"
        ]
        crests[bank] = override if override is not None else min(
            candidates, key=lambda index: abs(points[index][0] - points[bottom_index][0]), default=None,
        )
    return crests


def bank_slope(points, crest, step):
    end = crest + step
    while 0 <= end < len(points) and points[end][1] == points[crest][1]:
        end += step
    if not 0 <= end < len(points) or points[end][1] >= points[crest][1]:
        raise ValueError("От каждой бровки в направлении русла должен идти нисходящий склон.")
    start, end = sorted((crest, end))
    return points[start], points[end]


def automatic_alignment_axis(process, points, crests):
    if process in VERTICAL_PROCESSES:
        left, right = crests["Левая"], crests["Правая"]
        if left is not None and right is not None and points[left][0] < points[right][0]:
            return (points[left][0] + points[right][0]) / 2
    return None


def _saved_alignment_forecast(profile_id, parameters, profiles, details=None):
    seasonal = parameters.get("alignment_seasonal")
    selected = [item for item in parameters.get("alignment_profiles", []) if item in profiles and item != profile_id]
    if seasonal is None or not selected:
        return []
    axes = parameters.get("alignment_axes", {})
    aligned = []
    for item in [profile_id, *selected]:
        data = profiles[item]
        points = data["points"]
        axis = axes.get(item)
        if axis is None:
            crests = bank_crests(points, data.get("situation_borders", []), parameters if item == profile_id else {})
            axis = automatic_alignment_axis(parameters.get("channel_process"), points, crests)
        origin = 0.0 if axis is None else axis
        aligned.append([(x - origin, y) for x, y in points])
    project_axis = profiles[profile_id]["points"][0][0] - aligned[0][0][0]
    envelope = lower_envelope(aligned)
    if details is not None:
        details.update(aligned=list(zip([profile_id, *selected], aligned)), envelope=envelope, origin=project_axis)
    return [(x + project_axis, y - seasonal) for x, y in envelope]


def _five_percent_mask(probabilities):
    labels = probabilities.astype(str).str.strip().str.rstrip("%").str.replace(",", ".", regex=False)
    return pd.to_numeric(labels, errors="coerce").eq(5)


def five_percent_elevation(levels):
    five_percent = pd.to_numeric(levels.loc[_five_percent_mask(levels["P"]), "H"], errors="coerce")
    candidates = five_percent[five_percent.map(is_number)].unique()
    return float(candidates[0]) if len(candidates) == 1 else None


def calculate_five_percent_elevation(source):
    probabilities = pd.DataFrame(source["probability"], columns=["P", "Q"])
    discharges = probabilities.loc[_five_percent_mask(probabilities["P"]), "Q"].unique()
    if len(discharges) == 0:
        raise ValueError("Добавьте расход 5%-ной обеспеченности в исходные данные створа или введите отметку вручную.")
    if len(discharges) > 1:
        raise ValueError("В створе задано несколько разных расходов 5%-ной обеспеченности. Уточните расход или введите отметку вручную.")
    discharge = float(discharges[0])
    if discharge == 0:
        return min(y for _, y in source["points"])
    profile = make_morfostvor({**source, "probability": [[5, discharge]], "design_water_level_index": 0})
    profile.calculate(levels_only=True)
    elevation = five_percent_elevation(profile.levels_result)
    if elevation is None:
        raise ValueError("Гидравлический расчёт не вернул отметку для расхода 5%-ной обеспеченности.")
    return elevation


def dune_deformation(bed, surveyed, water):
    if not all(map(is_number, (bed, surveyed, water))) or not bed <= surveyed <= water:
        return None
    return 0.1 * 1.3 * (water - surveyed)


def reach_survey_parameters(profile_id, parameters, profiles, *, details=None):
    """Подбирает значения по промерным створам и возвращает их с источниками."""
    selected = parameters.get("reach_profiles", profiles)
    observations = []
    depths = []
    for key in selected:
        if key == profile_id or key not in profiles:
            continue
        model = make_morfostvor(profiles[key])
        bottom = min(model.y)
        water_at_bottom = None
        lines = model.situation_waterlines
        if lines:
            for sector, _ in lines:
                start, end = sector.start_point, sector.end_point
                left, right = model.x[start], model.x[end]
                for index in range(start, end + 1):
                    fraction = (model.x[index] - left) / (right - left)
                    water = model.y[start] + fraction * (model.y[end] - model.y[start])
                    depth = water - model.y[index]
                    if depth >= 0:
                        depths.append((depth, key))
                        if model.y[index] == bottom:
                            water_at_bottom = water if water_at_bottom is None else max(water_at_bottom, water)
        else:
            water = model.longitudinal_water_elevation
            if water is not None and water >= bottom:
                water_at_bottom = water
                depths.append((water - bottom, key))
        observations.append((bottom, water_at_bottom, key))
        if details is not None:
            maximum = max((value for value, item in depths if item == key), default=None)
            details.setdefault("observations", []).append((key, bottom, water_at_bottom, maximum))

    automatic = {}
    if observations:
        bottom, water, key = min(observations, key=lambda row: (row[0], row[1] is None))
        automatic["reach_bottom"] = (bottom, key)
        if water is not None:
            automatic["reach_water"] = (water, key)
    if depths:
        automatic["reach_depth"] = max(depths, key=lambda row: row[0])
    return automatic


def effective_reach_parameters(parameters, automatic):
    return {**{field: value for field, (value, _) in automatic.items()}, **parameters}


def reach_minimum_ppr(parameters, surveyed, water):
    """Отметка ППР, высота гряд, поправка по ВСН и погрешность промеров."""
    bottom = parameters.get("reach_bottom")
    depth = parameters.get("reach_depth")
    reach_water = parameters.get("reach_water")
    if bottom is None or surveyed is None or water is None or (depth is None and reach_water is None):
        return None
    depth = reach_water - bottom if depth is None else depth
    coefficient = parameters.get("reach_dune_coefficient", 0.13)
    error = parameters.get("reach_survey_error", 0.02)
    if depth < 0 or water < surveyed:
        raise ValueError("Проверьте глубину участка и уровни воды. Отметка 5% должна быть не ниже уреза в створе.")
    height = coefficient * depth
    delta = 0.1 * 1.3 * (water - surveyed)
    return bottom - height - delta - error, height, delta, error


def reach_minimum_line(source, parameters, elevation):
    points = source["points"]
    start, end = (parameters.get(field) for field in ("reach_left_limit", "reach_right_limit"))
    angles = tuple(parameters.get(field) for field in ("reach_left_angle", "reach_right_angle"))
    rates = tuple(parameters.get(field) for field in ("reach_left_rate", "reach_right_rate"))
    years = parameters.get("reach_years")
    retreats = None
    if elevation > min(y for _, y in points):
        raise ValueError("Отметка ППР должна быть не выше минимальной отметки дна в проектном створе.")
    if start is not None or end is not None:
        if start is None or end is None:
            raise ValueError("Укажите обе границы горизонтального участка ППР.")
    elif any(rate is not None for rate in rates) or years is not None:
        left, right = bank_crests(points, source.get("situation_borders", []), parameters).values()
        if any(value is None for value in (left, right, years, *rates)):
            raise ValueError("Для расчёта ширины задайте обе бровки, обе скорости и срок прогноза.")
        retreats = (rates[0] * years, rates[1] * years)
        start, end = points[left][0] - retreats[0], points[right][0] + retreats[1]
    elif any(angle is not None for angle in angles):
        raise ValueError("Чтобы построить откосы, задайте границы горизонтального участка или параметры отступления бровок.")
    else:
        return ScourProfile(horizontal_scour_line(points, elevation))
    return ScourProfile(bounded_scour_line(points, elevation, start, end, *angles), retreats)


def mountain_profile_slope(profile_id, water_level, profiles, longitudinal):
    manual_slopes = longitudinal.get("slopes", {})
    if profile_id in manual_slopes:
        return manual_slopes[profile_id]
    selection = longitudinal.get("profiles", profiles)
    if profile_id not in selection:
        return None

    observations = {}
    for key in selection:
        if key not in profiles:
            continue
        source = profiles[key]
        distance = station_distance(key, source, longitudinal.get("stations", {}))
        if distance is not None:
            elevation = water_level if key == profile_id else make_morfostvor(source).longitudinal_water_elevation
            observations[key] = (distance, elevation)
    return water_surface_slopes(observations).get(profile_id)


def armor_diameter(armor, deposits, turbidity):
    if armor is None and deposits is not None and turbidity is not None and 500 <= turbidity <= 10_000:
        return 1.8 * deposits
    return armor


def mountain_scenarios(levels):
    for probability, discharge, elevation in levels[["P", "Q", "H"]].itertuples(index=False, name=None):
        if is_number(discharge) and discharge > 0 and is_number(elevation):
            label = f"{probability} · Q={discharge:g} м³/с · уровень"
            yield f"{label} {elevation:g} м", f"{label} {elevation:.2f} м", discharge, elevation


def mountain_forecast(discharge, elevation, slope, turbidity, armor, coefficient):
    selected, depth, maximum = mountain_depths(discharge, slope, turbidity, armor, coefficient=coefficient)
    return selected, depth, maximum, elevation - maximum


def _mountain_base(profile_id, calculated, parameters, profiles, longitudinal, lowest_bed, details=None):
    slope = parameters.get("mountain_slope")
    if slope is None:
        slope = mountain_profile_slope(
            profile_id, calculated.longitudinal_water_elevation, profiles, longitudinal,
        )
    if slope is None or slope <= 0:
        return None

    turbidity = parameters.get("mountain_turbidity")
    armor = armor_diameter(parameters.get("mountain_armor"), parameters.get("mountain_deposits"), turbidity)
    coefficient = parameters.get("mountain_coefficient")
    if coefficient is None and (turbidity is None or armor is None):
        return None

    forecasts = {}
    for key, _, discharge, elevation in mountain_scenarios(calculated.levels_result):
        try:
            k, mean, maximum, forecast = mountain_forecast(
                discharge, elevation, slope, turbidity / 1000 if turbidity is not None else None,
                armor / 1000 if armor is not None else None, coefficient,
            )
        except ValueError as exc:
            if details is not None:
                details.setdefault("excluded", []).append((key, str(exc)))
            continue
        forecasts[key] = forecast
        if details is not None:
            details.setdefault("scenarios", []).append((key, discharge, elevation, k, mean, maximum, forecast))
    if not forecasts:
        return None
    selected = parameters.get("mountain_scenario")
    if selected not in forecasts:
        selected = min(forecasts, key=forecasts.get)
    if details is not None:
        details.update(slope=slope, armor=armor, selected=selected)
    return min(lowest_bed, forecasts[selected])


def profile_scour(profile_id, calculated, parameters, profiles, longitudinal, *, details=None) -> ScourProfile:
    """Восстанавливает линию размыва и отступления бровок по параметрам деформаций."""
    if not parameters:
        return ScourProfile([])
    source = profiles[profile_id]
    points = source["points"]
    process = parameters.get("channel_process")
    reduced_survey = process in REDUCED_SURVEY_PROCESSES and parameters.get("reduced_survey")
    use_scheme = process in (None, "free_meandering") or reduced_survey
    mountain = parameters.get("vertical_method") == "mountain_1972"
    if details is not None:
        details.update(scheme=bool(use_scheme), reduced=bool(reduced_survey))
    try:
        if parameters.get("vertical_method") == "reach_minimum":
            automatic = reach_survey_parameters(profile_id, parameters, profiles, details=details)
            effective = effective_reach_parameters(parameters, automatic)
            surveyed = parameters.get("survey")
            water = parameters.get("five_percent")
            if surveyed is None:
                model = calculated if calculated is not None else make_morfostvor(source)
                surveyed = model.longitudinal_water_elevation
            if water is None and calculated is not None:
                water = five_percent_elevation(calculated.levels_result)
            if water is None and "reach_bottom" in effective:
                water = calculate_five_percent_elevation(source)
            result = reach_minimum_ppr(effective, surveyed, water)
            if details is not None:
                details.update(reach=result, effective=effective, automatic=automatic, survey=surveyed, water=water)
            return reach_minimum_line(source, parameters, result[0]) if result is not None else ScourProfile([])
        if not use_scheme:
            text = parameters.get("scour_profile", {}).get(process)
            if text:
                manual = parse_scour_profile(text)
                if details is not None:
                    details["manual"] = manual
                return ScourProfile(join_scour_line_to_bed(manual, points))
            if process in VERTICAL_PROCESSES and not mountain:
                aligned = _saved_alignment_forecast(profile_id, parameters, profiles, details)
                if aligned:
                    return ScourProfile(aligned)

        lowest_bed = min(y for _, y in points)
        if mountain:
            if calculated is None:
                return ScourProfile([])
            base = _mountain_base(profile_id, calculated, parameters, profiles, longitudinal, lowest_bed, details)
        else:
            base = parameters.get("base")
            if base is None and use_scheme:
                aligned = _saved_alignment_forecast(profile_id, parameters, profiles, details)
                base = min((y for _, y in aligned), default=None)
            if base is None or base > lowest_bed:
                return ScourProfile([])
            if use_scheme and parameters.get("include_dunes", True):
                vertical = saved_point(points, parameters.get("vertical"))
                bed = points[vertical][1] if vertical is not None else lowest_bed
                surveyed = parameters.get("survey")
                if surveyed is None:
                    profile = calculated if calculated is not None else make_morfostvor(source)
                    surveyed = profile.longitudinal_water_elevation
                water = parameters.get("five_percent")
                if water is None and calculated is not None:
                    water = five_percent_elevation(calculated.levels_result)
                if water is None:
                    water = calculate_five_percent_elevation(source)
                deformation = dune_deformation(bed, surveyed, water)
                if deformation is None:
                    return ScourProfile([])
                if details is not None:
                    details.update(survey=surveyed, water=water, bed=bed, vertical=vertical, dune=deformation,
                                   unadjusted=base)
                base -= deformation
        if base is None or base > lowest_bed:
            return ScourProfile([])

        if details is not None:
            details["base"] = base
        horizontal = ScourProfile(horizontal_scour_line(points, base))
        if not use_scheme:
            return horizontal
        left, right = bank_crests(points, source.get("situation_borders", []), parameters).values()
        if left is None or right is None:
            return horizontal
        if reduced_survey and process in VERTICAL_PROCESSES:
            maximum_width = parameters.get("maximum_width")
            if maximum_width is None:
                return horizontal
            retreat = retreat_from_widths(maximum_width, points[right][0] - points[left][0])
            retreats = (retreat, retreat)
        else:
            retreats = (parameters.get("left_retreat"), parameters.get("right_retreat"))
            if None in retreats:
                return horizontal
        line = build_scour_line(
            bank_slope(points, left, 1), bank_slope(points, right, -1), *retreats, lowest_bed, base,
            elastic_bend=parameters.get("elastic_bend", True), bed_profile=points,
        )
        return ScourProfile(line, retreats)
    except ValueError:
        if details is not None:
            raise
        # Незаполненная или некорректная схема не мешает выпуску гидравлического отчёта.
        return ScourProfile([])
