"""Браузерное меню проекта с системным выбором файла."""

from collections.abc import Callable

import streamlit as st


# The pickers need the original browser click, before a Streamlit rerun.
_PROJECT_MENU = st.components.v2.component(
    "hydraulic_project_menu",
    html="""
<button type="button" class="project-menu" popovertarget="project-actions">
  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor"
       stroke-width="2" stroke-linejoin="round" aria-hidden="true">
    <path d="M3 19V6a1 1 0 0 1 1-1h5l2 2h8a1 1 0 0 1 1 1v2M3 19h16l3-9H6z"/>
  </svg>
  Проект <span class="chevron" aria-hidden="true"></span>
</button>
<div id="project-actions" popover aria-label="Проект">
  <button type="button" data-action="create">Создать</button>
  <button type="button" data-action="open">Открыть</button>
  <button type="button" data-action="save">Сохранить</button>
  <button type="button" data-action="settings">Настройки проекта</button>
</div>
<input type="file" accept=".json,application/json" hidden>
""",
    css="""
button {
  font: inherit;
  font-size: 0.875rem;
  color: var(--st-text-color);
  background: transparent;
  border: 0;
  border-radius: var(--st-button-radius, 0.4rem);
  cursor: pointer;
}
button:hover { background: var(--st-secondary-background-color); }
button:focus-visible { outline: 2px solid var(--st-primary-color); }
.project-menu {
  display: inline-flex;
  align-items: center;
  gap: 0.45rem;
  padding: 0.25rem 0.4rem;
  line-height: 1.5;
  white-space: nowrap;
}
.project-menu:hover {
  background: color-mix(in srgb, currentColor 8%, transparent);
}
.chevron {
  width: 0.38rem;
  height: 0.38rem;
  border-right: 1px solid currentColor;
  border-bottom: 1px solid currentColor;
  transform: translateY(-1px) rotate(45deg);
}
#project-actions {
  position: fixed;
  inset: auto;
  margin: 0;
  padding: 0.25rem;
  background: var(--st-background-color);
  border: 1px solid var(--st-border-color);
  border-radius: var(--st-base-radius, 0.5rem);
  box-shadow: 0 4px 12px #0002;
}
#project-actions button {
  display: block;
  width: 100%;
  padding: 0.35rem 0.55rem;
  text-align: left;
  white-space: nowrap;
}
""",
    js="""
const pendingSaves = new WeakMap();

async function saveFile(root, {id, text, filename}) {
  const pending = pendingSaves.get(root);
  if (pending?.id !== id) return false;
  pendingSaves.delete(root);
  const file = new Blob([text], {type: "application/json"});
  if (pending.handle) {
    const writer = await pending.handle.createWritable();
    try {
      await writer.write(file);
      await writer.close();
    } catch (error) {
      await writer.abort().catch(() => {});
      throw error;
    }
  } else {
    const link = document.createElement("a");
    link.href = URL.createObjectURL(file);
    link.download = filename;
    root.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(link.href), 30000);
    return false;  // Браузер не сообщает, завершилось ли скачивание.
  }
  return true;
}

export default function ({data, parentElement, setTriggerValue}) {
  const trigger = parentElement.querySelector(".project-menu");
  const actions = parentElement.querySelector("#project-actions");
  const input = parentElement.querySelector("input");
  const request = (action, fields = {}) => setTriggerValue("request", {action, ...fields});

  actions.onbeforetoggle = (event) => {
    if (event.newState === "open") {
      const {left, bottom} = trigger.getBoundingClientRect();
      actions.style.left = `${left}px`;
      actions.style.top = `${bottom + 4}px`;
    }
  };
  input.onchange = async () => {
    const file = input.files[0];
    input.value = "";
    if (!file) return;
    try {
      if (file.size > data.maximumSize) {
        request("error", {message: "Файл проекта превышает допустимый размер."});
        return;
      }
      const text = new TextDecoder("utf-8", {fatal: true}).decode(await file.arrayBuffer());
      const payloadSize = new Blob([JSON.stringify(text)]).size;
      if (payloadSize > data.maximumSize) {
        request("error", {message: "Файл проекта превышает допустимый размер."});
        return;
      }
      request("open", {text});
    } catch {
      request("error", {message: "Не удалось прочитать файл проекта в кодировке UTF-8."});
    }
  };
  actions.onclick = async (event) => {
    const action = event.target.closest("button")?.dataset.action;
    if (!action) return;
    actions.hidePopover();
    if (action === "open") {
      input.click();
    } else if (action === "save") {
      let handle = null;
      if (typeof window.showSaveFilePicker === "function") {
        try {
          handle = await window.showSaveFilePicker({
            suggestedName: data.filename,
            types: [{description: "Проект Hydraulic", accept: {"application/json": [".hydraulic.json", ".json"]}}],
          });
        } catch (error) {
          if (error.name === "AbortError") return;
          if (!["SecurityError", "NotAllowedError"].includes(error.name)) {
            request("error", {message: "Не удалось открыть системное окно сохранения."});
            return;
          }
        }
      }
      const id = String(Date.now());
      pendingSaves.set(parentElement, {id, handle});
      request("save", {id});
    } else {
      request(action);
    }
  };
  if (data.export) {
    saveFile(parentElement, data.export).then(saved => {
      if (saved) request("exported", {id: data.export.id});
    }).catch(() => {
      request("error", {message: "Не удалось сохранить файл проекта."});
    });
  }
}
""",
)


def render_file_menu(data: dict, on_request: Callable[[], None]) -> None:
    _PROJECT_MENU(key="project_menu", data=data, on_request_change=on_request, width="content")
