"""Перетаскивание поперечников на SVG-графике совмещения."""

import streamlit as st


_ALIGNMENT_DRAG = st.components.v2.component(
    "hydraulic_alignment_drag",
    js=r"""
export default function ({data, parentElement, setTriggerValue}) {
  const surface = (parentElement.host ?? parentElement).closest(".st-key-" + CSS.escape(data.surface));
  if (!surface) return;
  let drag;

  function start(event) {
    if (event.button !== 0) return;
    if (drag?.pointer === event.pointerId) cancel();
    if (drag) return;
    const handle = event.target.closest?.('[class*="alignment_handle_"]');
    const svg = handle?.closest("svg.marks");
    const marker = handle && [...handle.classList].find(name => /^alignment_handle_\d+_marks$/.test(name));
    if (!svg || !marker || !surface.contains(svg)) return;
    const index = Number(marker.split("_")[2]);
    const profile = data.profiles[index];
    const anchors = svg.querySelectorAll(".alignment_drag_anchors_marks > path");
    if (!profile || anchors.length !== 2) return;
    const first = anchors[0].getScreenCTM();
    const last = anchors[1].getScreenCTM();
    const matrix = handle.getScreenCTM();
    const pixelsPerMeter = first && last && (last.e - first.e) / data.anchorSpan;
    if (!matrix?.a || !pixelsPerMeter) return;
    const marks = [...svg.querySelectorAll(
      [ "profile", "water", "crest", "handle" ].map(kind => `.alignment_${kind}_${index}_marks`).join(",")
    )];
    drag = {
      profile, startX: event.clientX, pointer: event.pointerId, pixelsPerMeter, scale: matrix.a,
      axis: profile.axis, marks: marks.map(element => [element, element.getAttribute("transform")]),
    };
    event.preventDefault();
  }

  function updatePreview(event) {
    const {profile, pixelsPerMeter, startX, scale, marks} = drag;
    const axis = profile.axis - (event.clientX - startX) / pixelsPerMeter;
    if (!Number.isFinite(axis)) return;
    drag.axis = axis;
    const shift = (profile.axis - drag.axis) * pixelsPerMeter / scale;
    for (const [element, original] of marks) {
      element.setAttribute("transform", `translate(${shift},0)${original ? " " + original : ""}`);
    }
  }

  function move(event) {
    if (!drag || drag.pointer !== event.pointerId) return;
    if (!(event.buttons & 1)) cancel();
    else updatePreview(event);
  }

  function cancel() {
    if (!drag) return;
    const {marks} = drag;
    drag = undefined;
    for (const [element, original] of marks) {
      if (original === null) element.removeAttribute("transform");
      else element.setAttribute("transform", original);
    }
  }

  function finish(event) {
    if (!drag || drag.pointer !== event.pointerId) return;
    updatePreview(event);
    const {profile, axis, startX} = drag;
    cancel();
    if (Math.abs(event.clientX - startX) >= 3 && axis !== profile.axis) {
      setTriggerValue("shift", {id: profile.id, axis});
    }
  }

  window.addEventListener("pointerdown", start, true);
  window.addEventListener("pointermove", move, true);
  window.addEventListener("pointerup", finish, true);
  window.addEventListener("pointercancel", cancel, true);
  window.addEventListener("blur", cancel);
  return () => {
    cancel();
    window.removeEventListener("pointerdown", start, true);
    window.removeEventListener("pointermove", move, true);
    window.removeEventListener("pointerup", finish, true);
    window.removeEventListener("pointercancel", cancel, true);
    window.removeEventListener("blur", cancel);
  };
}
""",
)


def enable_alignment_drag(key, surface, profiles, anchor_span, on_shift):
    _ALIGNMENT_DRAG(
        key=key, height=0,
        data={"surface": surface, "profiles": profiles, "anchorSpan": anchor_span},
        on_shift_change=lambda: on_shift(st.session_state[key].get("shift")),
    )
