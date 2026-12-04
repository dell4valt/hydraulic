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
    html='<span class="point-preview" aria-hidden="true" hidden><span class="point-coordinates"></span></span>',
    css="""
    .point-preview {
      position: fixed;
      z-index: 4;
      width: 10px;
      height: 10px;
      border-radius: 50%;
      border: 2px solid var(--st-background-color);
      background: #da6200;
      transform: translate(-50%, -50%);
      pointer-events: none;
    }
    .point-coordinates {
      position: absolute;
      left: calc(100% + 8px);
      bottom: calc(100% + 4px);
      padding: 5px 8px;
      border-radius: 4px;
      color: white;
      background: #303640;
      font-size: 12px;
      line-height: 15px;
      white-space: pre;
    }
    .point-preview[data-align="left"] .point-coordinates { left: auto; right: calc(100% + 8px); }
    .point-preview[data-align-y="below"] .point-coordinates { bottom: auto; top: calc(100% + 4px); }
    """,
    js="""
const hitRadius = 200;

function distanceToSegment(px, py, ax, ay, bx, by) {
  const dx = bx - ax;
  const dy = by - ay;
  const length = dx * dx + dy * dy;
  const fraction = length ? Math.max(0, Math.min(1, ((px - ax) * dx + (py - ay) * dy) / length)) : 0;
  return Math.hypot(px - ax - fraction * dx, py - ay - fraction * dy);
}

function lowerBound(points, x) {
  let left = 0;
  let right = points.length;
  while (left < right) {
    const mid = Math.floor((left + right) / 2);
    if (points[mid].x < x) left = mid + 1;
    else right = mid;
  }
  return left;
}

export default function ({data, parentElement, setTriggerValue}) {
  const selector = ".st-key-chart_insert_point [data-testid='stVegaLiteChart'] svg.marks";
  const marker = parentElement.querySelector(".point-preview");
  const coordinates = marker.querySelector(".point-coordinates");
  const points = data.points;
  const ordered = points.every((point, index) => !index || points[index - 1].x <= point.x);
  const [low, high] = data.anchors;
  let start;
  let frame;
  let pending;

  function position(event) {
    const svg = event.target.closest?.(selector);
    if (!svg) return null;
    const anchors = svg.querySelectorAll(".profile_insert_anchors_marks > path");
    if (anchors.length !== 2) return null;
    const a = anchors[0].getScreenCTM();
    const b = anchors[1].getScreenCTM();
    if (!a || !b) return null;
    const sx = (b.e - a.e) / (high.x - low.x);
    const sy = (b.f - a.f) / (high.y - low.y);
    if (!Number.isFinite(sx) || !Number.isFinite(sy) || !sx || !sy) return null;
    const {clientX, clientY} = event;
    const x = low.x + (clientX - a.e) / sx;
    const radiusX = hitRadius / Math.abs(sx);
    const first = ordered ? Math.max(1, lowerBound(points, x - radiusX)) : 1;
    for (let index = first; index < points.length; index++) {
      const left = points[index - 1];
      const right = points[index];
      if (ordered && left.x > x + radiusX) break;
      if (distanceToSegment(
        clientX, clientY,
        a.e + (left.x - low.x) * sx, a.f + (left.y - low.y) * sy,
        a.e + (right.x - low.x) * sx, a.f + (right.y - low.y) * sy,
      ) <= hitRadius) return {x, y: low.y + (clientY - a.f) / sy};
    }
    return null;
  }

  function showMarker(event, point) {
    marker.style.left = `${event.clientX}px`;
    marker.style.top = `${event.clientY}px`;
    marker.dataset.align = window.innerWidth - event.clientX < 180 ? "left" : "right";
    marker.dataset.alignY = event.clientY < 56 ? "below" : "above";
    coordinates.textContent = `Пикетаж: ${point.x.toFixed(3)} м\nОтметка: ${point.y.toFixed(3)} м`;
    marker.hidden = false;
  }

  function pointermove(event) {
    pending = event;
    if (frame !== undefined) return;
    frame = requestAnimationFrame(() => {
      frame = undefined;
      const point = pending.buttons ? null : position(pending);
      if (point) showMarker(pending, point);
      else marker.hidden = true;
    });
  }

  function pointerdown(event) {
    start = event.button === 0 && event.target.closest?.(selector)
      ? {x: event.clientX, y: event.clientY} : null;
  }

  function click(event) {
    if (!start || Math.hypot(event.clientX - start.x, event.clientY - start.y) > 4) return;
    const point = position(event);
    if (!point) return;
    showMarker(event, point);
    setTriggerValue("point", point);
  }

  document.addEventListener("pointerdown", pointerdown, true);
  document.addEventListener("pointermove", pointermove, true);
  document.addEventListener("click", click, true);
  return () => {
    cancelAnimationFrame(frame);
    marker.hidden = true;
    document.removeEventListener("pointerdown", pointerdown, true);
    document.removeEventListener("pointermove", pointermove, true);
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
