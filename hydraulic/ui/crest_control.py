"""Сегментированный выбор бровки с независимым отключением сброса."""

import streamlit as st


_CREST_CONTROL = st.components.v2.component(
    "hydraulic_crest_control",
    html="""
<div class="segments" role="group">
  <button type="button" class="pick" aria-pressed="false"></button>
  <button type="button" class="reset" disabled>
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor"
         stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
      <path d="M3 5v6h6M3.5 11a8.5 8.5 0 1 1 1.8 7"/>
    </svg>
  </button>
</div>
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
""",
    js="""
export default function ({data, parentElement, setTriggerValue}) {
  const group = parentElement.querySelector(".segments");
  const pick = group.querySelector(".pick");
  const reset = group.querySelector(".reset");
  group.setAttribute("aria-label", data.label);
  pick.textContent = data.label;
  pick.setAttribute("aria-pressed", String(data.active));
  reset.disabled = !data.canReset;
  reset.title = data.resetLabel;
  reset.setAttribute("aria-label", data.resetLabel);
  pick.onclick = () => setTriggerValue("action", "pick");
  reset.onclick = () => setTriggerValue("action", "reset");
}
""",
)


def render_crest_control(*, key, label, reset_label, active, can_reset, on_change, args):
    _CREST_CONTROL(
        key=key, width="content",
        data={"label": label, "resetLabel": reset_label, "active": active, "canReset": can_reset},
        on_action_change=lambda: on_change(*args, st.session_state[key].get("action")),
    )
