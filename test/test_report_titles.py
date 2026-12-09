from types import SimpleNamespace
from unittest.mock import patch

import matplotlib.pyplot as plt
import pytest

from hydraulic import config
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


def test_report_profile_labels_actual_left_and_right_bank_retreats():
    fig, ax = plt.subplots()
    captions = []

    def insert_figure(figure, **kwargs):
        captions.extend(artist.get_text() for artist in figure.axes[0].texts)

    try:
        _insert_profile_figure(
            SimpleNamespace(insert_mpl_figure=insert_figure),
            SimpleNamespace(fig=fig, ax=ax), "", [(0, 0), (1, -1), (2, 0)], (0, 12.5),
        )
        assert captions == ["Профиль возможного размыва\nОтступы от бровок · левый 0.00 м · правый 12.50 м"]
        assert not ax.texts
    finally:
        plt.close(fig)
