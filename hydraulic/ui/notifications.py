"""Сообщения и статусы общего интерфейса Hydraulic."""

import logging
import re
from contextlib import contextmanager
from html import escape
from json import JSONDecodeError

import streamlit as st


def success(message: str) -> None:
    """Вызывать только в обработчике события, когда результат иначе легко пропустить."""
    st.toast(message, icon=":material/check_circle:", duration="short")


def info(message: str, *, target=st) -> None:
    target.info(message, icon=":material/info:")


def warning(message: str, *, target=st) -> None:
    target.warning(message, icon=":material/warning:")


def error(message: str, *, target=st) -> None:
    target.error(message, icon=":material/error:")


def level_errors(failures: list[str], *, target=st) -> None:
    error("Не удалось рассчитать уровни для створов.  \n" + "  \n".join(failures), target=target)


def reason(exc: Exception) -> str:
    """Оставляем прикладные пояснения, технические подробности пишем в журнал."""
    if isinstance(exc, (JSONDecodeError, UnicodeError, RecursionError)):
        return "Проверьте формат и кодировку файла."
    if isinstance(exc, ValueError) and re.match(r"[А-Яа-яЁё]", str(exc)):
        return str(exc)
    logging.getLogger(__name__).error("Ошибка операции", exc_info=exc)
    return "Проверьте исходные данные и повторите попытку."


def status(message: str, *, target) -> None:
    target.caption(message)


def save_status(changed: bool, *, target) -> None:
    status("Есть изменения" if changed else "Сохранено в проекте", target=target)


@contextmanager
def busy(message: str, *, target=st):
    """После выхода освобождаем место под итоговый статус, в том числе при ошибке."""
    slot = target.empty()
    try:
        slot.html(f'<span class="hydraulic-busy" role="status" data-notice="busy">{escape(message)}</span>',
                  width="content")
        yield
    finally:
        slot.empty()


# Компоненты карты используют собственную область стилей.
COMPONENT_CSS = """
[data-notice]:not(:empty):not([hidden]) {
    --accent: #2563eb;
    display: flex; align-items: flex-start; gap: .5rem;
    color: #1e293b; font-size: .875rem; line-height: 1.45;
    overflow-wrap: anywhere; padding: .5rem .75rem; border-radius: .5rem;
    background: color-mix(in srgb, var(--accent) 6%, white);
}
[data-notice="error"]:not(:empty) { --accent: #dc2626; }
[data-notice="success"]:not(:empty) { --accent: #15803d; }
[data-notice]:not(:empty)::before {
    content: "info"; color: var(--accent); font: 1.125rem/1.15 "Material Symbols Rounded";
}
[data-notice="error"]:not(:empty)::before { content: "error"; }
[data-notice="success"]:not(:empty)::before { content: "check_circle"; }
[data-notice="busy"]:not(:empty)::before { content: "progress_activity"; }
@media (prefers-reduced-motion: no-preference) {
    [data-notice="busy"]:not(:empty)::before { animation: hydraulic-spin 1s linear infinite; }
}
@keyframes hydraulic-spin { to { transform: rotate(360deg); } }
"""

STYLE = "<style>" + COMPONENT_CSS + """
.hydraulic-busy[data-notice]:not(:empty):not([hidden]) { background: none; padding: 0; }
.stAlertContainer {
    --accent: #2563eb;
    background: color-mix(in srgb, var(--accent) 6%, white);
    border: 0; border-radius: .5rem; padding: .5rem .75rem; color: #1e293b;
}
.stAlertContainer:has([data-testid="stAlertContentWarning"]) { --accent: #a16207; }
.stAlertContainer:has([data-testid="stAlertContentError"]) { --accent: #dc2626; }
.stToastContainer {
    top: var(--hydraulic-toast-top, 7rem) !important;
    right: 1rem; width: min(21rem, calc(100vw - 2rem)); max-width: calc(100vw - 2rem);
}
body:has([role="dialog"]) .stToastContainer { top: .25rem !important; }
.stToastContainer .stToast { --accent: #15803d; border-radius: .5rem; width: 100%; }
[data-hydraulic-busy] { opacity: .6; }
.stAlertContainer p, .stToast p {
    font-size: .875rem; line-height: 1.45; overflow-wrap: anywhere; color: #1e293b;
}
[data-testid="stAlertDynamicIcon"], [data-testid="stToastDynamicIcon"] {
    font-size: 1.125rem; color: var(--accent);
}
</style>
"""

# Высота меню меняется при переносе кнопок и сворачивании боковой панели.
LAYOUT_JS = """
if (!window.hydraulicNotices) {
    const size = new ResizeObserver(([entry]) => {
        const bottom = entry.target.getBoundingClientRect().bottom;
        document.documentElement.style.setProperty("--hydraulic-toast-top", (bottom + 8) + "px");
    });
    // Блокируем повторное нажатие мышью и с клавиатуры только во время операции.
    const actions = [
        ".st-key-page_heading .stButton", ".st-key-fit_cross_x .stButton", ".st-key-fit_cross_y .stButton",
        '[class*="import_excel_submit"]', '[class*="import_json_submit"]'
    ].join(",");
    let header;
    const sync = () => {
        const next = header?.isConnected ? header : document.querySelector(".st-key-workspace_header");
        if (next !== header) {
            size.disconnect();
            header = next;
            if (header) size.observe(header);
        }
        if (document.querySelector(".hydraulic-busy")) {
            for (const control of document.querySelectorAll(actions)) {
                if (control.inert) continue;
                control.inert = true;
                control.dataset.hydraulicBusy = "";
            }
        } else {
            for (const control of document.querySelectorAll("[data-hydraulic-busy]")) {
                control.inert = false;
                delete control.dataset.hydraulicBusy;
            }
        }
    };
    window.hydraulicNotices = new MutationObserver(sync);
    window.hydraulicNotices.observe(document.body, {childList: true, subtree: true});
    sync();
}
"""
