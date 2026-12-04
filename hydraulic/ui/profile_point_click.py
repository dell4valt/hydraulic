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
    html=(
        '<span class="limit-preview" aria-hidden="true" hidden></span>'
        '<span class="point-preview" aria-hidden="true" hidden><span class="point-coordinates"></span></span>'
    ),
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
    .limit-preview {
      position: fixed;
      z-index: 3;
      border-top: 2px dashed #da6200;
      pointer-events: none;
    }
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
  const container = data.free ? ".st-key-chart_insert_top_limit" : ".st-key-chart_insert_point";
  const selector = container + " [data-testid='stVegaLiteChart'] svg.marks";
  const marker = parentElement.querySelector(".point-preview");
  const line = parentElement.querySelector(".limit-preview");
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
    const y = low.y + (clientY - a.f) / sy;
    if (data.free) {
      const bounds = svg.querySelector(".role-frame .background")?.getBoundingClientRect();
      if (!bounds || clientX < bounds.left || clientX > bounds.right ||
          clientY < bounds.top || clientY > bounds.bottom) return null;
      const anchor = data.anchor;
      return anchor ? {
        x, y: anchor.y, anchorX: a.e + (anchor.x - low.x) * sx, anchorY: a.f + (anchor.y - low.y) * sy,
      } : {x, y};
    }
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
      ) <= hitRadius) return {x, y};
    }
    return null;
  }

  function showMarker(event, point) {
    const y = point.anchorY ?? event.clientY;
    marker.style.left = `${event.clientX}px`;
    marker.style.top = `${y}px`;
    marker.dataset.align = window.innerWidth - event.clientX < 180 ? "left" : "right";
    marker.dataset.alignY = y < 56 ? "below" : "above";
    coordinates.textContent = `Пикетаж: ${point.x.toFixed(3)} м\nОтметка: ${point.y.toFixed(3)} м`;
    marker.hidden = false;
    if (point.anchorX !== undefined) {
      line.style.left = `${Math.min(point.anchorX, event.clientX)}px`;
      line.style.top = `${y}px`;
      line.style.width = `${Math.abs(point.anchorX - event.clientX)}px`;
      line.hidden = false;
    }
  }

  function pointermove(event) {
    pending = event;
    if (frame !== undefined) return;
    frame = requestAnimationFrame(() => {
      frame = undefined;
      const point = pending.buttons ? null : position(pending);
      if (point) showMarker(pending, point);
      else line.hidden = marker.hidden = true;
    });
  }

  function pointerdown(event) {
    start = null;
    if (event.button !== 0 || !event.target.closest?.(selector)) return;
    start = {x: event.clientX, y: event.clientY};
    if (data.free && position(event)) {
      const input = document.querySelector(".st-key-top_limit_visual_description input");
      if (input) {
        start.description = input.value;
        // Отправляем координаты и текст одним событием, без отдельного обновления от потери фокуса.
        if (document.activeElement === input) event.preventDefault();
      }
    }
  }

  function click(event) {
    if (!start || Math.hypot(event.clientX - start.x, event.clientY - start.y) > 4) return;
    const point = position(event);
    if (!point) return;
    showMarker(event, point);
    const value = {x: point.x, y: point.y};
    if (start.description !== undefined) value.description = start.description;
    setTriggerValue("point", value);
  }

  document.addEventListener("pointerdown", pointerdown, true);
  document.addEventListener("pointermove", pointermove, true);
  document.addEventListener("click", click, true);
  return () => {
    cancelAnimationFrame(frame);
    line.hidden = marker.hidden = true;
    document.removeEventListener("pointerdown", pointerdown, true);
    document.removeEventListener("pointermove", pointermove, true);
    document.removeEventListener("click", click, true);
  };
}
""",
)


def read_profile_click(points: list[dict], key: str, *, free: bool = False, anchor: dict | None = None) -> dict | None:
    result = _POINT_CLICK(
        key=key, data={"points": points, "anchors": click_anchors(points), "free": free, "anchor": anchor},
        on_point_change=lambda: None, height=0,
    )
    return result.point
