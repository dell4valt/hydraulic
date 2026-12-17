"""Экранные снимки графиков последних расчётов в текущей сессии."""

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
    _curves: dict[type | str, bytes] = field(default_factory=dict, init=False)
    _profile: bytes | None = field(default=None, init=False)
    _line: tuple = field(default=(), init=False)

    @property
    def size(self):
        return len(self._profile or b"") + sum(map(len, self._curves.values()))

    def curve(self, graph, name=None) -> None:
        kind = name or type(graph)
        if kind not in self._curves:
            if name is None:
                self._curves[kind] = _png(graph.fig)
            else:
                try:
                    self._curves[kind] = _png(getattr(graph, name).fig)
                finally:
                    graph.release_figures()
        st.image(self._curves[kind], width="stretch", output_format="PNG")

    def profile(self, graph, scour_line, *, model=False) -> None:
        # Линия размыва может измениться без нового гидравлического расчёта.
        line = tuple(map(tuple, scour_line))
        if self._profile is None or self._line != line:
            if model:
                self._profile = _png(graph.build_profile_figure(scour_line).fig)
            else:
                with graph.with_scour_line(scour_line) as figure:
                    self._profile = _png(figure)
            self._line = line
        st.image(self._profile, width="stretch", output_format="PNG")


def remember_charts(cache, source, charts, *, budget=12 * 1024**2):
    """Оставляет последние просмотренные створы в пределах бюджета PNG."""
    cache.pop(source, None)
    if charts.size > budget:
        return
    cache[source] = charts
    while len(cache) > 4 or sum(item.size for item in cache.values()) > budget:
        del cache[next(iter(cache))]
