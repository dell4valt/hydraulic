"""Сегментированный выбор бровки с независимым отключением сброса."""

import streamlit as st


_CREST_CONTROL = st.components.v2.component(
    "hydraulic_crest_control",
    html="""
<div class="segments" role="group">
  <button type="button" class="pick" aria-pressed="false">
    <svg class="edit-icon" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor"
         stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" hidden>
      <path d="m14 5 5 5M4 20l5-1L20 8l-4-4L5 15z"/>
    </svg>
    <span class="pick-label"></span>
  </button>
  <span class="reset-segment"><button type="button" class="reset" aria-describedby="reset-tooltip" disabled>
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor"
         stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
      <path d="M3 5v6h6M3.5 11a8.5 8.5 0 1 1 1.8 7"/>
    </svg>
  </button></span>
</div>
<div id="reset-tooltip" role="tooltip" popover="manual"></div>
""",
    css="""
.segments {
  display: inline-flex;
  max-width: 100%;
  vertical-align: middle;
}
button {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-height: 2rem;
  padding: 0.25rem 0.6rem;
  border: 1px solid var(--st-border-color);
  color: var(--st-text-color);
  background: var(--st-background-color);
  font: inherit;
  font-size: 0.875rem;
  line-height: 1.4;
  cursor: pointer;
}
.pick { border-radius: var(--st-button-radius, 0.4rem) 0 0 var(--st-button-radius, 0.4rem); }
.pick { gap: 0.35rem; }
.edit-icon { flex-shrink: 0; }
.edit-icon[hidden] { display: none; }
.reset-segment { display: inline-flex; flex-shrink: 0; }
.reset-segment[hidden] { display: none; }
.segments.single .pick { border-radius: var(--st-button-radius, 0.4rem); }
.reset {
  flex-shrink: 0;
  border-radius: 0 var(--st-button-radius, 0.4rem) var(--st-button-radius, 0.4rem) 0;
  border-left: 0;
}
button[aria-pressed="true"], button:enabled:hover {
  color: var(--st-primary-color);
  background: color-mix(in srgb, var(--st-primary-color) 10%, var(--st-background-color));
}
button:focus-visible { outline: 2px solid var(--st-primary-color); outline-offset: -2px; }
button:disabled { opacity: 0.4; cursor: default; }
.reset:disabled { pointer-events: none; }
#reset-tooltip {
  position: fixed;
  inset: auto;
  margin: 0;
  max-width: min(18rem, calc(100vw - 16px));
  padding: 0.25rem 0.75rem;
  border: 0;
  border-radius: var(--st-base-radius, 0.5rem);
  background: var(--st-secondary-background-color);
  color: var(--st-text-color);
  box-shadow: 0 1px 4px rgba(0, 0, 0, 0.16);
  font: inherit;
  font-size: 0.875rem;
  pointer-events: none;
}
#reset-tooltip:popover-open { animation: tooltip-in 120ms ease-in 50ms both; }
@keyframes tooltip-in { from { opacity: 0; } to { opacity: 1; } }
@media (prefers-reduced-motion: reduce) {
  #reset-tooltip:popover-open { animation: none; }
}
""",
    js="""
export default function ({data, parentElement, setTriggerValue}) {
  const group = parentElement.querySelector(".segments");
  const pick = group.querySelector(".pick");
  const reset = group.querySelector(".reset");
  const resetSegment = reset.parentElement;
  const tooltip = parentElement.querySelector("#reset-tooltip");
  resetSegment.hidden = !data.resetLabel;
  group.classList.toggle("single", resetSegment.hidden);
  group.setAttribute("aria-label", data.label);
  pick.querySelector(".pick-label").textContent = data.label;
  pick.querySelector(".edit-icon").toggleAttribute("hidden", !data.editIcon);
  pick.setAttribute("aria-pressed", String(data.active));
  reset.disabled = !data.canReset;
  tooltip.textContent = data.canReset
    ? data.resetLabel + ". Если бровка отмечена в створе, вернётся исходная точка."
    : "Сброс доступен после ручного выбора точки.";
  reset.setAttribute("aria-label", data.resetLabel);
  pick.onclick = () => setTriggerValue("action", "pick");
  reset.onclick = () => setTriggerValue("action", "reset");
  let hoverTimer;
  const hideTooltip = () => {
    clearTimeout(hoverTimer);
    tooltip.hidePopover();
  };
  const showTooltip = () => {
    tooltip.showPopover();
    const rect = resetSegment.getBoundingClientRect();
    const centered = rect.left + (rect.width - tooltip.offsetWidth) / 2;
    const left = Math.max(8, Math.min(centered, window.innerWidth - tooltip.offsetWidth - 8));
    const top = rect.top >= tooltip.offsetHeight + 18
      ? rect.top - tooltip.offsetHeight - 10
      : rect.bottom + 10;
    Object.assign(tooltip.style, {left: left + "px", top: top + "px"});
  };
  resetSegment.onpointerenter = () => {
    clearTimeout(hoverTimer);
    hoverTimer = setTimeout(showTooltip, 200);
  };
  resetSegment.onpointerleave = hideTooltip;
  reset.onfocus = showTooltip;
  reset.onblur = hideTooltip;
  reset.onkeydown = (event) => {
    if (event.key === "Escape") hideTooltip();
  };
  return hideTooltip;
}
""",
)


def render_crest_control(*, key, label, active, on_change, args, reset_label=None, can_reset=False, edit_icon=False):
    _CREST_CONTROL(
        key=key, width="content",
        data={"label": label, "resetLabel": reset_label, "active": active, "canReset": can_reset, "editIcon": edit_icon},
        on_action_change=lambda: on_change(*args, st.session_state[key].get("action")),
    )
