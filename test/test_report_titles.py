from types import SimpleNamespace
from unittest.mock import patch

import pytest

from hydraulic import config
from hydraulic.graph import LEGACY_EROSION_LIMIT, PROFILE_POINT_GUIDE
from hydraulic.profile_data import make_morfostvor, validate_profile_data
from hydraulic.report import _insert_profile_figure, generate_morfostvor_report


class ReportConstructionReached(Exception):
    pass


def test_graphics_titles_text_reads_existing_lowercase_graph_attributes():
    def graph():
        return SimpleNamespace(fig=object(), _ax_title_text="Заголовок")

    morfostvor = SimpleNamespace(
        fig_profile=SimpleNamespace(fig=object(), morfostvor=SimpleNamespace(title="Профиль")),
        fig_qh=graph(),
        fig_qhv=graph(),
        fig_qv=graph(),
        fig_vh=graph(),
        fig_qf=graph(),
        fig_fh=graph(),
        fig_qwvh=graph(),
    )

    with (
        patch.object(config, "GRAPHICS_TITLES_TEXT", True),
        patch("hydraulic.report.Report", side_effect=ReportConstructionReached),
        pytest.raises(ReportConstructionReached),
    ):
        generate_morfostvor_report(morfostvor, "unused.docx")


def test_report_profile_labels_scour_elevation_on_the_line_and_in_the_levels_block():
    data = validate_profile_data({
        "title": "Проверочный створ", "points": [[0, 100], [5, 95], [15, 95], [20, 100]],
        "sectors": [{"name": "Русло", "start_point": 0, "end_point": 3, "roughness": 0.03, "slope": 0.001}],
        "probability": [[5, 3]], "design_water_level_index": 0, "dh": 10, "erosion_limit": 93,
    })
    model = make_morfostvor(data)
    model.calculate()
    profile = model.fig_profile
    initial_limits = profile.ax.get_ylim()
    captions = []

    def insert_figure(figure, **kwargs):
        ax = figure.axes[1]
        captions.extend(artist.get_text() for artist in ax.texts)
        assert not any(line.get_gid() == LEGACY_EROSION_LIMIT for line in ax.lines)
        line = next(line for line in ax.lines if tuple(line.get_ydata()) == (100, 89.5, 89.5, 100))
        assert line.get_color() == config.COLOR["erosion_limit_line"]
        assert line.get_linewidth() == config.LINE_WIDTH["erosion_limit_line"]
        assert line.get_linestyle() == "--"
        label = next(item for item in ax.texts if item.get_text() == r"▼$H_{\mathrm{ППР}} = 89.50$")
        assert label.get_color() == config.COLOR["erosion_limit_text"]
        assert label.get_fontweight() == "bold"
        assert label.get_position() == (14, 89.51)
        assert all(guide.get_ydata()[1] == ax.get_ylim()[0] for guide in ax.lines if guide.get_gid() == PROFILE_POINT_GUIDE)

    _insert_profile_figure(
        SimpleNamespace(insert_mpl_figure=insert_figure),
        profile, "", [(0, 100), (5, 89.5), (15, 89.5), (20, 100)],
    )
    assert any(r"$H_{\mathrm{ППР}} = 89.50$ м" in caption and "РУВВ" in caption for caption in captions)
    assert not any("Отступы от бровок" in caption for caption in captions)
    assert any(line.get_gid() == LEGACY_EROSION_LIMIT for line in profile.ax.lines)
    assert profile.ax.get_ylim() == initial_limits
