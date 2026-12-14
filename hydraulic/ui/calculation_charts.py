"""Экранные снимки графиков одного расчёта в текущей сессии."""

from dataclasses import dataclass, field
from io import BytesIO

import streamlit as st
from PIL import Image


# Ширина, до которой Streamlit уменьшает PNG при width="stretch".
_DISPLAY_WIDTH = 1460


def _png(figure) -> bytes:
    buffer = BytesIO()
    figure.savefig(buffer, format="png", dpi=200, bbox_inches="tight", pil_kwargs={"compress_level": 1})
    with Image.open(buffer) as image:
        if image.width <= _DISPLAY_WIDTH:
            return buffer.getvalue()
        height = int(image.height * _DISPLAY_WIDTH / image.width)
        preview = image.resize((_DISPLAY_WIDTH, height), Image.Resampling.BILINEAR)
        output = BytesIO()
        preview.save(output, format="PNG")
        return output.getvalue()


@dataclass
class CalculationCharts:
    calculation_key: str
    _curves: dict[type, bytes] = field(default_factory=dict, init=False)
    _profile: bytes | None = field(default=None, init=False)
    _line: tuple = field(default=(), init=False)

    def curve(self, graph) -> None:
        kind = type(graph)
        if kind not in self._curves:
            self._curves[kind] = _png(graph.fig)
        st.image(self._curves[kind], width="stretch", output_format="PNG")

    def profile(self, graph, scour_line) -> None:
        # Линия размыва может измениться без нового гидравлического расчёта.
        line = tuple(map(tuple, scour_line))
        if self._profile is None or self._line != line:
            with graph.with_scour_line(scour_line) as figure:
                self._profile = _png(figure)
            self._line = line
        st.image(self._profile, width="stretch", output_format="PNG")
