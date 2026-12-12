"""Выбор точек и редактирование горизонтальных линий на SVG-графике профиля."""

import streamlit as st

from hydraulic import config
from hydraulic.ui.profile_point_axis import POINT_DRAG_JS
from hydraulic.ui.profile_points import point_shift_bounds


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
        '<canvas class="point-drag" aria-hidden="true" hidden></canvas>'
        '<span class="limit-preview" aria-hidden="true" hidden></span>'
        '<span class="point-preview" aria-hidden="true" hidden><span class="point-coordinates"></span></span>'
    ),
    css="""
    .point-drag { position: fixed; z-index: 3; pointer-events: none; }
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
    .point-preview[data-hover] {
      background: transparent;
      border: 2px solid #2563eb;
      box-shadow: 0 0 0 4px rgba(37, 99, 235, .16);
    }
    .point-preview[data-hover] .point-coordinates { display: none; }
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
const hitRadius = 80;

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
  const container = data.editing ? ".st-key-chart_edit_top_limit"
      : data.free ? ".st-key-chart_insert_top_limit" : ".st-key-chart_insert_point";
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

  function lineFields() {
    const inputs = document.querySelectorAll(".st-key-top_limit_inputs input");
    const number = input => input?.value.trim() ? Number(input.value.replace(",", ".")) : null;
    return {description: inputs[0]?.value, elevation: number(inputs[1]),
            start_x: number(inputs[2]), end_x: number(inputs[3])};
  }

  function projection(svg) {
    if (!svg) return null;
    const anchors = svg.querySelectorAll(".profile_insert_anchors_marks > path");
    if (anchors.length !== 2) return null;
    const a = anchors[0].getScreenCTM();
    const b = anchors[1].getScreenCTM();
    if (!a || !b) return null;
    const sx = (b.e - a.e) / (high.x - low.x);
    const sy = (b.f - a.f) / (high.y - low.y);
    if (!Number.isFinite(sx) || !Number.isFinite(sy) || !sx || !sy) return null;
    return {a, sx, sy, bounds: svg.querySelector(".role-frame .background")?.getBoundingClientRect()};
  }

  function previewFields() {
    line.hidden = marker.hidden = true;
    if (!data.free || data.editing) return;
    const {start_x, end_x, elevation} = lineFields();
    if (![start_x, end_x, elevation].every(Number.isFinite) || start_x >= end_x) return;
    const scale = projection(document.querySelector(selector));
    if (!scale?.bounds) return;
    const {a, sx, sy, bounds} = scale;
    const left = Math.max(bounds.left, a.e + (start_x - low.x) * sx);
    const right = Math.min(bounds.right, a.e + (end_x - low.x) * sx);
    const y = a.f + (elevation - low.y) * sy;
    if (y < bounds.top || y > bounds.bottom || left >= right) return;
    Object.assign(line.style, {left: left + "px", top: y + "px", width: (right - left) + "px"});
    line.hidden = false;
  }

  function position(event) {
    const scale = projection(event.target.closest?.(selector));
    if (!scale) return null;
    const {a, sx, sy, bounds} = scale;
    const {clientX, clientY} = event;
    const x = low.x + (clientX - a.e) / sx;
    const y = low.y + (clientY - a.f) / sy;
    if (data.free) {
      if (!bounds || clientX < bounds.left || clientX > bounds.right ||
          clientY < bounds.top || clientY > bounds.bottom) return null;
      if (!data.anchor) {
        let nearest = 8;
        let hit;
        for (const [index, row] of data.lines.entries()) {
          if (![row.start_x, row.end_x, row.elevation].every(Number.isFinite) || row.start_x >= row.end_x) continue;
          const left = a.e + (row.start_x - low.x) * sx;
          const right = a.e + (row.end_x - low.x) * sx;
          const top = a.f + (row.elevation - low.y) * sy;
          const distance = distanceToSegment(clientX, clientY, left, top, right, top);
          if (distance < nearest || (distance === nearest && index === data.selected)) {
            nearest = distance;
            const dl = Math.abs(clientX - left), dr = Math.abs(clientX - right);
            const radius = Math.min(9, (right - left) / 3);
            const field = dl <= radius ? "start_x" : dr <= radius ? "end_x" : "elevation";
            hit = {index, left, right, top, bounds, sx, sy, field};
          }
        }
        if (hit) return {hit};
        if (data.editing) return null;
      }
      const fields = lineFields();
      const level = fields.elevation ?? data.anchor?.y ?? y;
      const first = fields.start_x ?? data.anchor?.x;
      return {
        x, y: level, anchorY: a.f + (level - low.y) * sy,
        anchorX: first == null ? undefined : a.e + (first - low.x) * sx,
      };
    }
    if (!bounds || clientX < bounds.left || clientX > bounds.right ||
        clientY < bounds.top || clientY > bounds.bottom) return null;
    let nearest = 8;
    let pick;
    const tolerance = 8 / Math.abs(sx);
    for (let i = ordered ? lowerBound(points, x - tolerance) : 0; i < points.length; i++) {
      const p = points[i];
      if (ordered && p.x > x + tolerance) break;
      const distance = Math.hypot((p.x - x) * sx, (p.y - y) * sy);
      if (distance <= nearest) {
        nearest = distance;
        pick = i;
      }
    }
    if (pick !== undefined) return {pick, scale};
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
    return {pick: null};
  }

  function cursor(hit) {
    if (hit.index !== data.selected) return "pointer";
    return hit.field === "elevation" ? "ns-resize" : "ew-resize";
  }

  let hovered;
  function clearHover() {
    if (hovered) hovered.style.removeProperty("cursor");
    hovered = null;
    line.style.removeProperty("border-top");
  }

  function showMarker(event, point) {
    delete marker.dataset.hover;
    if (!data.free && !drag) {
      hovered = event.target;
      hovered.style.cursor = point.pick === null ? "default" : point.pick === undefined ? "crosshair" : "move";
      if ("pick" in point) {
        marker.hidden = point.pick === null;
        if (!marker.hidden) {
          const {a, sx, sy} = point.scale;
          const p = points[point.pick];
          marker.dataset.hover = "true";
          marker.style.left = (a.e + (p.x - low.x) * sx) + "px";
          marker.style.top = (a.f + (p.y - low.y) * sy) + "px";
        }
        return;
      }
    }
    if (point.hit) {
      const {left, right, top, bounds} = point.hit;
      hovered = event.target;
      hovered.style.cursor = cursor(point.hit);
      marker.hidden = true;
      Object.assign(line.style, {
        left: Math.max(left, bounds.left) + "px", top: (top - 1.5) + "px",
        width: (Math.min(right, bounds.right) - Math.max(left, bounds.left)) + "px",
        borderTop: "3px solid #2563EB",
      });
      line.hidden = false;
      return;
    }
    const y = point.anchorY ?? event.clientY;
    marker.style.left = `${event.clientX}px`;
    marker.style.top = `${y}px`;
    marker.dataset.align = window.innerWidth - event.clientX < 180 ? "left" : "right";
    marker.dataset.alignY = y < 56 ? "below" : "above";
    coordinates.textContent = `Пикетаж: ${point.x.toFixed(data.decimals.station)} м\nОтметка: ${point.y.toFixed(data.decimals.elevation)} м`;
    marker.hidden = false;
    line.hidden = true;
    if (point.anchorX !== undefined) {
      line.style.left = `${Math.min(point.anchorX, event.clientX)}px`;
      line.style.top = `${y}px`;
      line.style.width = `${Math.abs(point.anchorX - event.clientX)}px`;
      line.hidden = false;
    }
  }

  let drag;
  const cursorStyle = document.createElement("style");

  function moveLine(event) {
    const {hit, x, y} = drag;
    const {field, index, left, right, top, bounds, sx, sy} = hit;
    const vertical = field === "elevation";
    const delta = vertical ? event.clientY - y : event.clientX - x;
    if (Math.abs(delta) < 3) {
      drag.value = null;
      line.hidden = marker.hidden = true;
      return;
    }
    const row = data.lines[index];
    const pixel = vertical ? top : field === "start_x" ? left : right;
    const minimum = vertical ? bounds.top : Math.max(bounds.left, field === "end_x" ? left + 1 : -Infinity);
    const maximum = vertical ? bounds.bottom : Math.min(bounds.right, field === "start_x" ? right - 1 : Infinity);
    if (minimum > maximum) return;
    const target = Math.min(maximum, Math.max(minimum, pixel + delta));
    drag.value = Number((row[field] + (target - pixel) / (vertical ? sy : sx)).toFixed(3));
    const a = field === "start_x" ? target : left;
    const b = field === "end_x" ? target : right;
    const level = vertical ? target : top;
    Object.assign(line.style, {
      left: Math.max(bounds.left, a) + "px", top: level + "px",
      width: (Math.min(bounds.right, b) - Math.max(bounds.left, a)) + "px",
    });
    line.hidden = false;
    marker.style.left = (vertical ? x : target) + "px";
    marker.style.top = level + "px";
    coordinates.textContent = (vertical ? "Отметка: " : "Пикетаж: ") + drag.value.toFixed(vertical ? data.decimals.elevation : data.decimals.station) + " м";
    marker.hidden = false;
  }

""" + POINT_DRAG_JS + """
  function cancelDrag() {
    overlay.hidden = true;
    if (!drag) return;
    drag = null;
    cursorStyle.remove();
    line.hidden = marker.hidden = true;
  }

  function pointerup(event) {
    if (!drag || event.pointerId !== drag.id) return;
    if (!data.free) {
      movePoints(event);
      const {pick, moved, value} = drag;
      cancelDrag();
      setTriggerValue("point", moved ? value : {pick, toggle: event.ctrlKey || event.metaKey, range: event.shiftKey});
      return;
    }
    moveLine(event);
    const {hit, value} = drag;
    cancelDrag();
    if (value != null) setTriggerValue("point", {move: hit.index, field: hit.field, value});
  }

  function pointermove(event) {
    if (drag) {
      if (event.pointerId === drag.id) (data.free ? moveLine : movePoints)(event);
      return;
    }
    pending = event;
    if (frame !== undefined) return;
    frame = requestAnimationFrame(() => {
      frame = undefined;
      clearHover();
      const point = pending.buttons ? null : position(pending);
      if (point) showMarker(pending, point);
      else previewFields();
    });
  }

  function pointerdown(event) {
    start = null;
    if (event.button !== 0 || !event.target.closest?.(selector)) return;
    start = {x: event.clientX, y: event.clientY};
    const point = position(event);
    if (!point) return;
    if (point.pick != null || (point.hit && point.hit.index === data.selected)) {
      event.preventDefault();
      event.stopPropagation();
      cancelAnimationFrame(frame);
      frame = undefined;
      clearHover();
      drag = {...start, ...point, target: event.target, id: event.pointerId};
      line.hidden = marker.hidden = true;
      if (!data.free) {
        const i = point.pick;
        const grouped = data.selected.includes(i);
        drag.group = new Set(grouped ? data.selected : [i]);
        drag.limits = grouped ? data.limits : [
          (points[i - 1]?.x ?? -Infinity) - points[i].x,
          (points[i + 1]?.x ?? Infinity) - points[i].x,
        ];
      }
      start = null;
      event.target.setPointerCapture(event.pointerId);
      cursorStyle.textContent = "* { cursor: " + (data.free ? cursor(point.hit) : "move") + " !important; }";
      document.head.append(cursorStyle);
    } else if (data.free) {
      start.fields = lineFields();
    }
  }

  function click(event) {
    if (!start || Math.hypot(event.clientX - start.x, event.clientY - start.y) > 4) return;
    const point = position(event);
    if (!point) return;
    if ("pick" in point) {
      setTriggerValue("point", {pick: point.pick, toggle: event.ctrlKey || event.metaKey, range: event.shiftKey});
      return;
    }
    if (point.hit) {
      setTriggerValue("point", {pick: point.hit.index});
      return;
    }
    showMarker(event, point);
    const value = {x: point.x, y: point.y};
    if (start.fields) Object.assign(value, start.fields);
    setTriggerValue("point", value);
  }

  window.addEventListener("pointerup", pointerup, true);
  window.addEventListener("pointercancel", cancelDrag, true);
  window.addEventListener("blur", cancelDrag);
  if (!data.free) document.addEventListener("keydown", escape);
  if (data.free) document.addEventListener("input", previewFields);
  document.addEventListener("scroll", previewFields, true);
  window.addEventListener("resize", previewFields);
  document.addEventListener("pointerdown", pointerdown, true);
  document.addEventListener("pointermove", pointermove, true);
  document.addEventListener("click", click, true);
  return () => {
    cancelAnimationFrame(frame);
    clearHover();
    line.hidden = marker.hidden = true;
    cancelDrag();
    document.removeEventListener("keydown", escape);
    window.removeEventListener("pointerup", pointerup, true);
    window.removeEventListener("pointercancel", cancelDrag, true);
    window.removeEventListener("blur", cancelDrag);
    document.removeEventListener("input", previewFields);
    document.removeEventListener("scroll", previewFields, true);
    window.removeEventListener("resize", previewFields);
    document.removeEventListener("pointerdown", pointerdown, true);
    document.removeEventListener("pointermove", pointermove, true);
    document.removeEventListener("click", click, true);
  };
}
""",
)


def read_profile_click(
    points: list[dict], key: str, *, free: bool = False, anchor: dict | None = None,
    lines=(), editing=False, selected=None,
) -> dict | None:
    result = _POINT_CLICK(
        key=key, data={"decimals": config.DECIMALS, "points": points, "anchors": click_anchors(points), "free": free, "anchor": anchor,
                       "lines": lines, "editing": editing, "selected": selected,
                       "limits": None if free else point_shift_bounds(points, selected)},
        on_point_change=lambda: None, height=0,
    )
    return result.point
