from types import SimpleNamespace

import numpy as np
import pandas as pd
import pytest

from hydraulic import lib
from hydraulic.deformation_profile import profile_scour
from hydraulic.models import ProfileSector, SituationSector, WaterSection
from hydraulic.profile import Morfostvor
from hydraulic.scour import build_scour_line, join_scour_line_to_bed


def make_sector(name="русло", x=None, y=None, start=0, end=2):
    return ProfileSector(
        id=1,
        name=name,
        start_point=start,
        end_point=end,
        roughness=0.035,
        slope=3.0,
        coord=(x or [0.0, 1.0, 2.0], y or [1.0, 0.0, 1.0]),
    )


def test_profile_sector_calculates_length_and_known_color():
    sector = make_sector()

    assert sector.length == 2.0
    assert sector.color == [0, 0.5, 1]


@pytest.mark.parametrize("field,value", [("id", "1"), ("roughness", "0.035"), ("slope", "3")])
def test_profile_sector_rejects_invalid_types(field, value):
    params = {
        "id": 1,
        "name": "русло",
        "start_point": 0,
        "end_point": 2,
        "roughness": 0.035,
        "slope": 3.0,
        "coord": ([0.0, 1.0, 2.0], [1.0, 0.0, 1.0]),
    }
    params[field] = value

    with pytest.raises(TypeError):
        ProfileSector(**params)


@pytest.mark.parametrize(
    "surface,expected",
    [("луг", "honeydew"), ("бетон", "gainsboro"), ("поле", "burlywood"), ("неизвестно", "white")],
)
def test_situation_sector_maps_surface_to_color(surface, expected):
    assert SituationSector(1, surface, 0, 1).get_color() == expected


def test_water_section_calculates_trapezoidal_section_parameters():
    section = WaterSection([0.0, 1.0, 2.0], [1.0, 0.0, 1.0], water_level=1.0)

    assert section.width == pytest.approx(2.0)
    assert section.area == pytest.approx(1.0)
    assert section.average_depth == pytest.approx(0.5)
    assert section.max_depth == pytest.approx(1.0)
    assert section.wet_perimeter == pytest.approx(round(2 * np.sqrt(2), 3))
    assert section.r_hydraulic == pytest.approx(round(1 / round(2 * np.sqrt(2), 3), 3))


def test_water_section_combines_disconnected_pools():
    section = WaterSection(
        [0.0, 1.0, 2.0, 3.0, 4.0],
        [2.0, 0.0, 2.0, 0.0, 2.0],
        water_level=1.0,
    )

    assert len(section.segments) == 2
    assert section.width == pytest.approx(2.0)
    assert section.area == pytest.approx(1.0)
    assert section.average_depth == pytest.approx(0.5)


def test_water_section_average_depth_is_total_area_over_total_width_for_unequal_pools():
    section = WaterSection(
        [0.0, 1.0, 2.0, 3.0, 4.0, 5.0, 8.0, 9.0],
        [2.0, 0.0, 2.0, 2.0, 2.0, -1.0, -1.0, 2.0],
        water_level=1.0,
    )

    assert len(section.segments) == 2
    assert section.average_depth == pytest.approx(round(section.area / section.width, 3))

    # The former unweighted average of each pool's mean depth differs when
    # the pools have different widths and depths.
    pool_depths = [
        section._calculate_parameters(segment)[0]["average_depth"]
        for segment in section.segments
    ]
    assert section.average_depth != pytest.approx(np.average(pool_depths))


def test_water_section_filters_segments_by_start_point():
    section = WaterSection(
        [0.0, 1.0, 2.0, 3.0, 4.0],
        [2.0, 0.0, 2.0, 0.0, 2.0],
        water_level=1.0,
        start_point=3.0,
    )

    assert len(section.segments) == 1
    assert section.width == pytest.approx(1.0)
    assert section.area == pytest.approx(0.5)


def test_water_section_rejects_level_below_profile():
    with pytest.raises(ValueError, match="ниже низшей точки"):
        WaterSection([0.0, 1.0], [1.0, 0.0], water_level=-0.1)


def test_water_section_rejects_start_point_outside_water_segment():
    with pytest.raises(ValueError, match="не попадает ни в один сегмент"):
        WaterSection([0.0, 1.0, 2.0], [1.0, 0.0, 1.0], water_level=1.0, start_point=99.0)


def test_get_water_sections_returns_sections_for_non_overflow_mode():
    sector = make_sector()
    morfostvor = SimpleNamespace(sectors=[sector], get_min_sector=lambda: (0, sector))

    sections, sectors = lib.get_water_sections(morfostvor, water_level=1.0)

    assert len(sections) == 1
    assert sectors == [sector]
    assert sections[0].area == pytest.approx(1.0)


def test_get_water_sections_returns_empty_for_dry_sectors():
    sector = make_sector(y=[2.0, 1.5, 2.0])
    morfostvor = SimpleNamespace(sectors=[sector], get_min_sector=lambda: (0, sector))

    sections, sectors = lib.get_water_sections(morfostvor, water_level=1.0)

    assert sections == []
    assert sectors == []


def test_get_water_sections_starts_from_lowest_sector_in_overflow_mode():
    sector = make_sector()
    morfostvor = SimpleNamespace(sectors=[sector], get_min_sector=lambda: (0, sector))

    sections, sectors = lib.get_water_sections(morfostvor, water_level=1.0, overflow=True)

    assert len(sections) == 1
    assert sectors == [sector]
    assert sections[0].area == pytest.approx(1.0)


def test_surveyed_water_elevations_follow_situation_in_profile_order():
    profile = Morfostvor(
        x=[0, 1, 2, 3, 4], y=[2, 0, 3, 1, 4], waterline=9.0,
        situation=[
            SituationSector(1, "Протка №2", 2, 4),
            SituationSector(2, " УВ ", 0, 1),
            SituationSector(3, "сухая канава", 1, 2),
        ],
    )

    assert [(sector.start_point, level) for sector, level in profile.situation_waterlines] == [(0, 1), (2, 3.5)]
    assert profile.surveyed_water_elevations == [1, 3.5]

    profile.situation.clear()
    assert profile.surveyed_water_elevations == [9]


def test_longitudinal_water_elevation_prefers_channel_then_deepest_wet_section():
    profile = Morfostvor(
        x=[0, 1, 2, 3, 4, 5, 6], y=[2, 0, 2, 4, 3, 2, 4],
        waterline=9.0, manual_waterline=False,
        situation=[SituationSector(1, "Протока", 0, 2), SituationSector(2, "УВ", 3, 6)],
        sectors=[make_sector("Основное русло", x=[2, 3, 4, 5], y=[2, 4, 3, 2], start=2, end=5)],
    )

    assert profile.longitudinal_water_elevation == 4.0
    profile.sectors[0].name = "Пойма"
    assert profile.longitudinal_water_elevation == 2.0

    profile.manual_waterline = True
    assert profile.longitudinal_water_elevation == 9.0

    profile.manual_waterline = False
    profile.situation.clear()
    assert profile.longitudinal_water_elevation is None

    profile.manual_waterline = None
    assert profile.longitudinal_water_elevation == 9.0


def test_scour_line_extends_its_slopes_to_the_existing_bed():
    line = [(2, 1), (4, -1), (6, -1), (8, 1)]
    bed = [(0, 2), (3, 2), (4, 0), (6, 0), (7, 2), (10, 2)]

    assert join_scour_line_to_bed(line, bed) == [(1, 2), (4, -1), (6, -1), (9, 2)]


def test_scour_line_is_trimmed_at_its_intersections_with_the_existing_bed():
    line = [(0, 4), (4, 0), (6, 0), (10, 4)]
    bed = [(0, 2), (10, 2)]

    assert join_scour_line_to_bed(line, bed) == [(2, 2), (4, 0), (6, 0), (8, 2)]


def test_scour_line_keeps_its_edges_when_the_survey_does_not_reach_an_intersection():
    line = [(2, 1), (4, -1), (6, -1), (8, 1)]
    bed = [(0, 5), (10, 5)]

    assert join_scour_line_to_bed(line, bed) == line


@pytest.mark.parametrize("elastic_bend", [False, True])
def test_scour_line_keeps_each_unmoved_bank_crest(elastic_bend):
    bed = [(0, 4), (2, 4), (4, 2), (5.5, 0), (6.5, 0), (8, 2), (10, 4), (14, 6)]
    left, right = ((2, 4), (4, 2)), ((8, 2), (10, 4))
    both_fixed = build_scour_line(left, right, 0, 0, 0, -1, elastic_bend=elastic_bend, bed_profile=bed)
    assert both_fixed[0] == (2, 4)
    assert both_fixed[-1] == (10, 4)

    right_moved = build_scour_line(left, right, 0, 1, 0, -1, elastic_bend=elastic_bend, bed_profile=bed)
    assert right_moved[0] == (2, 4)
    assert right_moved[-1] == pytest.approx((12, 5))

    left_moved = build_scour_line(left, right, 1, 0, 0, -1, elastic_bend=elastic_bend, bed_profile=bed)
    assert left_moved[0] == pytest.approx((1, 4))
    assert left_moved[-1] == (10, 4)


def test_report_scour_line_uses_the_saved_mountain_scenario_and_bank_crests():
    points = [[0, 4], [2, 4], [4, 2], [6, 0], [8, 0], [10, 2], [12, 4], [14, 4]]
    profiles = {"a": {"points": points, "situation_borders": [
        {"type": "бровка левая", "point": 1}, {"type": "бровка правая", "point": 6},
    ]}}
    calculated = SimpleNamespace(
        longitudinal_water_elevation=1.0,
        levels_result=pd.DataFrame({"P": [1, 5], "Q": [230, 120], "H": [1.0, 1.0]}),
    )
    parameters = {
        "vertical_method": "mountain_1972", "mountain_slope": 0.009, "mountain_coefficient": 0.38,
        "mountain_scenario": "5 · Q=120 м³/с · уровень 1 м",
        "left_retreat": 0, "right_retreat": 0,
    }

    line, retreats = profile_scour("a", calculated, parameters, profiles, {})
    assert retreats == (0, 0)
    assert line[0] == tuple(points[1]) and line[-1] == tuple(points[6])
    assert min(y for _, y in line) == pytest.approx(-2.0103365, abs=1e-5)
    parameters.pop("mountain_scenario")
    default_line = profile_scour("a", calculated, parameters, profiles, {}).line
    assert min(y for _, y in default_line) < min(y for _, y in line)
