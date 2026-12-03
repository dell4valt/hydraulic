"""Передача координат щелчка на SVG-графике в редактор профиля."""

import streamlit as st


def click_anchors(points: list[dict]) -> list[dict]:
    x = [point["x"] for point in points]
    y = [point["y"] for point in points]
    low_x, high_x = min(x), max(x)
    low_y, high_y = min(y), max(y)
    return [
        {"x": low_x, "y": low_y},
        {"x": high_x if high_x != low_x else low_x + 1, "y": high_y if high_y != low_y else low_y + 1},
    ]


_POINT_CLICK = st.components.v2.component(
    "hydraulic_profile_point_click",
    js="""
function distanceToSegment(px, py, ax, ay, bx, by) {
  const dx = bx - ax;
  const dy = by - ay;
  const length = dx * dx + dy * dy;
  const fraction = length ? Math.max(0, Math.min(1, ((px - ax) * dx + (py - ay) * dy) / length)) : 0;
  return Math.hypot(px - ax - fraction * dx, py - ay - fraction * dy);
}

export default function ({data, setTriggerValue}) {
  const selector = ".st-key-chart_insert_point [data-testid='stVegaLiteChart'] svg.marks";
  let start;

  function pointerdown(event) {
    start = event.button === 0 && event.target.closest(selector)
      ? {x: event.clientX, y: event.clientY} : null;
  }

  function click(event) {
    const svg = event.target.closest(selector);
    if (!svg || !start || Math.hypot(event.clientX - start.x, event.clientY - start.y) > 4) return;
    const anchors = [...svg.querySelectorAll(".profile_insert_anchors_marks > path")];
    if (anchors.length !== 2) return;
    const [a, b] = anchors.map(anchor => anchor.getScreenCTM());
    if (!a || !b) return;
    const [low, high] = data.anchors;
    const sx = (b.e - a.e) / (high.x - low.x);
    const sy = (b.f - a.f) / (high.y - low.y);
    if (!Number.isFinite(sx) || !Number.isFinite(sy) || !sx || !sy) return;
    const pixels = data.points.map(point => [a.e + (point.x - low.x) * sx, a.f + (point.y - low.y) * sy]);
    const nearProfile = pixels.some((point, index) => index > 0 &&
      distanceToSegment(event.clientX, event.clientY, ...pixels[index - 1], ...point) <= 18);
    if (!nearProfile) return;
    setTriggerValue("point", {
      x: low.x + (event.clientX - a.e) / sx,
      y: low.y + (event.clientY - a.f) / sy,
    });
  }

  document.addEventListener("pointerdown", pointerdown, true);
  document.addEventListener("click", click, true);
  return () => {
    document.removeEventListener("pointerdown", pointerdown, true);
    document.removeEventListener("click", click, true);
  };
}
""",
)


def read_profile_click(points: list[dict], key: str) -> dict | None:
    result = _POINT_CLICK(
        key=key, data={"points": points, "anchors": click_anchors(points)},
        on_point_change=lambda: None, height=0,
    )
    return result.point
