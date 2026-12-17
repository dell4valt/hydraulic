"""Ссылки на скачивание и импорт JSON створа."""

import json
from functools import partial

import streamlit as st
from pathvalidate import sanitize_filename

from hydraulic.profile_data import validate_profile_data
from hydraulic.ui import notifications as notify
from hydraulic.ui.project_ui import add_project_profiles


_PROFILE_JSON_LINKS = st.components.v2.component(
    "hydraulic_profile_json_links",
    html="""
<div class="profile-json-links">
  <a class="download">Скачать JSON</a>
  <span aria-hidden="true">•</span>
  <a class="import" href="#import-profile-json">Импортировать JSON</a>
  <input type="file" accept=".json,application/json" hidden>
</div>
""",
    css="""
.profile-json-links {
  display: flex;
  justify-content: center;
  flex-wrap: wrap;
  gap: .15rem .25rem;
  font-size: .75rem;
}
.profile-json-links.docked {
  position: fixed;
  z-index: 3;
  bottom: 0;
  box-sizing: border-box;
  padding-block: .6rem calc(.6rem + env(safe-area-inset-bottom, 0px));
}
.profile-json-links[hidden] { display: none; }
a { color: var(--st-link-color, var(--st-text-color)); text-decoration: underline; }
a:not([href]) { color: var(--st-text-color); opacity: .6; text-decoration: none; }
""",
    js="""
export default function ({data, parentElement, setTriggerValue}) {
  const links = parentElement.querySelector(".profile-json-links");
  const sidebar = (parentElement.host ?? parentElement).closest("[data-testid='stSidebar']");
  const content = sidebar?.querySelector("[data-testid='stSidebarContent']");
  const download = parentElement.querySelector(".download");
  const upload = parentElement.querySelector(".import");
  const input = parentElement.querySelector("input");
  let url;
  let resize;
  let collapse;
  function positionFooter() {
    links.hidden = sidebar.dataset.collapsed === "true";
    if (links.hidden) return;
    const {left, width} = sidebar.getBoundingClientRect();
    const padding = getComputedStyle(content ?? sidebar);
    Object.assign(links.style, {
      left: `${left}px`, width: `${width}px`,
      paddingInlineStart: padding.paddingInlineStart, paddingInlineEnd: padding.paddingInlineEnd,
      backgroundColor: getComputedStyle(sidebar).backgroundColor,
    });
  }
  if (sidebar) {
    links.classList.add("docked");
    resize = new ResizeObserver(positionFooter);
    resize.observe(sidebar);
    collapse = new MutationObserver(positionFooter);
    collapse.observe(sidebar, {attributes: true, attributeFilter: ["data-collapsed"]});
    sidebar.addEventListener("transitionend", positionFooter);
    positionFooter();
  }
  if (data.export) {
    url = URL.createObjectURL(new Blob([data.export.text], {type: "application/json"}));
    download.href = url;
    download.download = data.export.filename;
    download.removeAttribute("aria-disabled");
  } else {
    download.removeAttribute("href");
    download.removeAttribute("download");
    download.setAttribute("aria-disabled", "true");
  }
  upload.onclick = event => {
    event.preventDefault();
    input.click();
  };
  input.onchange = async () => {
    const file = input.files[0];
    input.value = "";
    if (!file) return;
    if (file.size > data.maximumSize) {
      setTriggerValue("request", {error: "Файл JSON превышает допустимый размер."});
      return;
    }
    try {
      const text = new TextDecoder("utf-8", {fatal: true}).decode(await file.arrayBuffer());
      setTriggerValue("request", {text});
    } catch {
      setTriggerValue("request", {error: "Не удалось прочитать файл JSON в кодировке UTF-8."});
    }
  };
  return () => {
    resize?.disconnect();
    collapse?.disconnect();
    sidebar?.removeEventListener("transitionend", positionFooter);
    if (url) URL.revokeObjectURL(url);
  };
}
""",
)


def render_profile_json_links(profile: dict | None) -> None:
    export = None
    if profile is not None:
        export = {
            "text": json.dumps(profile, ensure_ascii=False, indent=2),
            "filename": f"{sanitize_filename(profile['title']) or 'profile'}.json",
        }
    st.html("""
        <style>
        .st-key-profile_json_footer { min-height: 2.5rem; }
        </style>
    """)
    error_box = st.sidebar.empty()
    with st.sidebar.container(key="profile_json_footer"):
        result = _PROFILE_JSON_LINKS(
            key="profile_json_links", data={
                "export": export,
                "maximumSize": min(st.get_option("server.maxUploadSize"), st.get_option("server.maxMessageSize")) * 1024**2,
            },
            on_request_change=lambda: None,
        )
    if not result.request:
        return
    if "error" in result.request:
        notify.error(result.request["error"], target=error_box)
        return
    try:
        imported = validate_profile_data(json.loads(result.request["text"]))
    except (ValueError, RecursionError) as exc:
        notify.error(f"Не удалось импортировать створ. {notify.reason(exc)}", target=error_box)
        return
    st.session_state["profile_leave_action"] = partial(_import_profile, imported)


def _import_profile(imported):
    add_project_profiles([imported])
    st.session_state.pop("new_profile_draft", None)
    notify.success("Створ импортирован")
    st.rerun()
