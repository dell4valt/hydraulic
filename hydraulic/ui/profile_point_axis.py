"""Ограничение перетаскивания точки одной осью при нажатом Shift."""

import streamlit as st


_POINT_AXIS = st.components.v2.component(
    "hydraulic_profile_point_axis",
    js="""
export default function () {
  const selector = ".st-key-profile_chart_surface .profile_point_handle_marks";
  let drag;
  let forwarding = false;

  function begin(event) {
    if (event.button !== 0 || !event.target.closest?.(selector)) return;
    drag = {id: event.pointerId, x: event.clientX, y: event.clientY, axis: null, target: event.target};
  }

  function move(event) {
    if (forwarding || !drag || event.pointerId !== drag.id || !(event.buttons & 1)) return;
    if (!event.shiftKey) {
      drag.axis = null;
      return;
    }
    const dx = Math.abs(event.clientX - drag.x);
    const dy = Math.abs(event.clientY - drag.y);
    if (!drag.axis && Math.max(dx, dy) >= 4) drag.axis = dx >= dy ? "x" : "y";
    const clientX = drag.axis === "x" ? event.clientX : drag.x;
    const clientY = drag.axis === "y" ? event.clientY : drag.y;
    if (clientX === event.clientX && clientY === event.clientY) return;

    // Vega receives the constrained pointer coordinates through its usual drag handlers.
    event.stopImmediatePropagation();
    event.preventDefault();
    forwarding = true;
    try {
      drag.target.dispatchEvent(new PointerEvent("pointermove", {
        bubbles: true, cancelable: true, composed: true,
        pointerId: event.pointerId, pointerType: event.pointerType, isPrimary: event.isPrimary,
        button: event.button, buttons: event.buttons, shiftKey: true,
        clientX, clientY,
      }));
    } finally {
      forwarding = false;
    }
  }

  function end(event) {
    if (event.pointerId === drag?.id) drag = null;
  }

  document.addEventListener("pointerdown", begin, true);
  window.addEventListener("pointermove", move, true);
  window.addEventListener("pointerup", end, true);
  window.addEventListener("pointercancel", end, true);
  return () => {
    document.removeEventListener("pointerdown", begin, true);
    window.removeEventListener("pointermove", move, true);
    window.removeEventListener("pointerup", end, true);
    window.removeEventListener("pointercancel", end, true);
  };
}
""",
)


def lock_profile_point_axis() -> None:
    _POINT_AXIS(key="profile_point_axis", height=0, width="content")
