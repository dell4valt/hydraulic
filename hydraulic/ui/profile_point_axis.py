"""Предпросмотр перемещения точек в координатах SVG-графика."""

POINT_DRAG_JS = """
  const overlay = parentElement.querySelector(".point-drag");

  function movePoints(event) {
    let px = event.clientX - drag.x, py = event.clientY - drag.y;
    if (!drag.moved && Math.hypot(px, py) <= 4) return;
    drag.moved = true;
    if (event.shiftKey) {
      drag.axis ??= Math.abs(px) >= Math.abs(py) ? "x" : "y";
      if (drag.axis === "x") py = 0;
      else px = 0;
    } else drag.axis = null;
    const {a, sx, sy, bounds} = drag.scale;
    const i = drag.pick, origin = points[i];
    const [lower, upper] = drag.limits;
    const dx = Math.max(lower ?? -Infinity, Math.min(upper ?? Infinity, Number((px / sx).toFixed(3))));
    const dy = Number((py / sy).toFixed(3));
    drag.value = {move: i, origin, dx, dy};
    const screenX = x => a.e + (x - low.x) * sx;
    const screenY = y => a.f + (y - low.y) * sy;
    const x = origin.x + dx, y = origin.y + dy;
    const context = overlay.getContext("2d");
    overlay.width = Math.ceil(bounds.width);
    overlay.height = Math.ceil(bounds.height);
    overlay.style.left = bounds.left + "px";
    overlay.style.top = bounds.top + "px";
    context.translate(-bounds.left, -bounds.top);
    context.strokeStyle = "#da6200";
    context.lineWidth = 2;
    context.beginPath();
    for (const j of drag.group) {
      const px = screenX(points[j].x + dx), py = screenY(points[j].y + dy);
      context.moveTo(px, py);
      context.arc(px, py, 5, 0, Math.PI * 2);
      for (const k of [j - 1, j + 1]) {
        if (!points[k] || (k < j && drag.group.has(k))) continue;
        context.moveTo(px, py);
        context.lineTo(screenX(points[k].x + (drag.group.has(k) ? dx : 0)),
                       screenY(points[k].y + (drag.group.has(k) ? dy : 0)));
      }
    }
    context.stroke();
    if (drag.axis) {
      context.setLineDash([4, 4]);
      context.lineWidth = 1;
      context.beginPath();
      if (drag.axis === "x") {
        context.moveTo(bounds.left, screenY(y));
        context.lineTo(bounds.right, screenY(y));
      } else {
        context.moveTo(screenX(x), bounds.top);
        context.lineTo(screenX(x), bounds.bottom);
      }
      context.stroke();
    }
    overlay.hidden = false;
    showMarker({clientX: screenX(x), clientY: screenY(y), target: drag.target}, {x, y});
    if (drag.group.size > 1) {
      coordinates.textContent = "ΔX: " + dx.toFixed(data.decimals.station) + " м\\nΔY: " + dy.toFixed(data.decimals.elevation) + " м";
    }
  }

  function escape(event) {
    if (event.key !== "Escape" || event.defaultPrevented || event.isComposing) return;
    if (drag) {
      cancelDrag();
      event.preventDefault();
    } else if (!document.querySelector('[role="dialog"], [role="listbox"]') &&
               !event.composedPath().some(node => node instanceof Element &&
                 (node.isContentEditable || node.matches('input,textarea,select,[role="grid"]')))) {
      setTriggerValue("point", {pick: null});
    }
  }
"""
