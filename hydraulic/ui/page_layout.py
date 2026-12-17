"""Общие элементы навигации и заголовка рабочей области."""

from contextlib import contextmanager
from contextvars import ContextVar

import streamlit as st

from hydraulic.ui import notifications as notify


_toolbar = ContextVar("page_toolbar")
_WORKSPACE_SPACING = ".stMain .stMainBlockContainer { padding-inline: clamp(1rem, 3vw, 2rem); }"
_SECTOR_HISTORY_SHORTCUTS = r"""
if (!document.documentElement.dataset.hydraulicSectorHistoryShortcuts) {
    document.documentElement.dataset.hydraulicSectorHistoryShortcuts = "true";
    document.addEventListener("keydown", event => {
        if (event.defaultPrevented || event.repeat || event.isComposing || event.altKey
            || (!event.ctrlKey && !event.metaKey) || document.querySelector('[role="dialog"]')) return;
        if (event.composedPath().some(node => node instanceof Element
            && (node.isContentEditable || node.matches('input, textarea, select, [role="grid"]')))) return;

        const undo = event.code === "KeyZ" && !event.shiftKey;
        const redo = (event.code === "KeyZ" && event.shiftKey)
            || (event.code === "KeyY" && event.ctrlKey && !event.metaKey && !event.shiftKey);
        if (!undo && !redo) return;
        const buttons = document.querySelectorAll(
            '.st-key-chart_sector_history button[data-variant="segmented_control"]'
        );
        const button = buttons[undo ? 0 : 1];
        if (!button || button.disabled || button.getAttribute("aria-disabled") === "true"
            || !button.getClientRects().length) return;
        event.preventDefault();
        button.click();
    });
}
"""
_WIDGET_TRANSLATIONS = r"""
if (document.documentElement.dataset.hydraulicRussianWidgets !== "6") {
    document.documentElement.dataset.hydraulicRussianWidgets = "6";
    const labels = new Map([
        ["Choose options", "Выберите варианты"],
        ["Choose an option", "Выберите вариант"],
        ["No options to select", "Нет доступных вариантов"],
        ["No options to select.", "Нет доступных вариантов"],
        ["No results", "Ничего не найдено"],
        ["Select all", "Выбрать все"],
        ["Selected values", "Выбранные значения"],
        ["Open", "Открыть список"],
        ["Drag and drop a file here", "Перетащите файл сюда"],
        ["Drag and drop files here", "Перетащите файлы сюда"],
        ["Drag and drop directories here", "Перетащите папки сюда"],
        ["Upload", "Загрузить"],
        ["Upload directories", "Загрузить папки"],
        ["Add files", "Добавить файлы"],
        ["Browse files", "Выбрать файлы"],
        ["Browse", "Выбрать"],
        ["Clear all", "Очистить выбор"],
        ["Skip to main content", "Перейти к основному содержимому"],
        ["Press Enter to apply", "Нажмите Enter, чтобы применить"],
    ]);
    const fileUnits = {
        B: "Б", KB: "КБ", MB: "МБ", GB: "ГБ", TB: "ТБ",
        KiB: "КиБ", MiB: "МиБ", GiB: "ГиБ", TiB: "ТиБ",
    };
    const uploadErrors = new Map([
        ["Error:", "Ошибка:"],
        ["Only one file is allowed.", "Можно загрузить только один файл."],
        ["Too many files", "Загружено слишком много файлов."],
        ["File size is too small.", "Размер файла меньше допустимого."],
        ["Unexpected error. Please try again.", "Не удалось загрузить файл. Попробуйте ещё раз."],
        ["Upload failed", "Не удалось загрузить файл"],
    ]);
    function translateUploadError(value) {
        const size = value.match(/^File must be (\d+(?:[.,]\d+)?)\s*([A-Za-z]+) or smaller\.$/);
        if (size) return `Размер файла превышает лимит ${size[1].replace(".", ",")} ${fileUnits[size[2]] ?? size[2]}.`;
        if (/^(?:\S+ )?files are not allowed\.$/.test(value)) return "Формат файла не поддерживается.";
        return uploadErrors.get(value);
    }
    const widgets = [
        '[data-testid="stFileUploader"]', '[data-baseweb="select"]',
        '[data-testid="stMultiSelect"]', '[data-testid="stMultiSelectDropdown"]',
        '[data-testid="InputInstructions"]', '[data-testid="stInputInstructions"]',
        '[role="listbox"]', '[role="tooltip"]', 'a[href="#stMain"]',
    ].join(",");
    function translateWidget(root) {
        const nodes = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
        for (let node = nodes.nextNode(); node; node = nodes.nextNode()) {
            const value = node.nodeValue.trim();
            const dropdown = node.parentElement.closest('[data-testid="stMultiSelectDropdown"]');
            const matches = dropdown && value.match(/^Select (\d+) matches$/);
            const bulkAction = dropdown && (value === "Select all" || matches);
            const emptyState = value === "No results" && (dropdown || root.matches('[role="listbox"]'));
            if (node.parentElement.closest('[role="option"]') && !bulkAction && !emptyState) continue;
            const uploader = root.matches('[data-testid="stFileUploader"]');
            if (root.matches('[role="tooltip"]') || (uploader && node.parentElement.closest('[role="alert"]'))) {
                const error = translateUploadError(value);
                if (error) node.nodeValue = node.nodeValue.replace(value, error);
                continue;
            }
            if (uploader && !node.parentElement.closest('[data-testid="stFileUploaderDropzone"]')) continue;
            const limit = uploader && value.match(/^(\d+(?:[.,]\d+)?)\s*([A-Za-z]+) per file$/);
            const translated = matches ? `Выбрать найденные (${matches[1]})`
                : limit ? `До ${limit[1].replace(".", ",")} ${fileUnits[limit[2]] ?? limit[2]} на файл`
                    : labels.get(value);
            if (translated) node.nodeValue = node.nodeValue.replace(value, translated);
        }
        for (const element of root.querySelectorAll("[placeholder], [aria-label]")) {
            for (const attribute of ["placeholder", "aria-label"]) {
                const value = element.getAttribute(attribute);
                const translated = labels.get(value)
                    ?? (attribute === "aria-label" && root.matches('[data-testid="stMultiSelect"]')
                        && value?.startsWith("Remove ") ? `Убрать ${value.slice(7)}` : null);
                if (translated) element.setAttribute(attribute, translated);
            }
        }
    }
    // Streamlit обновляет страницу частями. Обходим только изменённые виджеты
    // и новые ветви DOM, сохраняя контекст вложенных списков и загрузчиков.
    const pending = new Set();
    let frame;
    function flush() {
        frame = null;
        const roots = new Set();
        for (const element of pending) {
            if (!element.isConnected) continue;
            for (let root = element.closest(widgets); root; root = root.parentElement?.closest(widgets)) {
                roots.add(root);
            }
            element.querySelectorAll(widgets).forEach(widget => roots.add(widget));
        }
        pending.clear();
        roots.forEach(translateWidget);
    }
    new MutationObserver(records => {
        for (const record of records) {
            if (record.type === "childList") {
                for (const node of record.addedNodes) {
                    if (node.nodeType === Node.ELEMENT_NODE) pending.add(node);
                    else if (node.parentElement) pending.add(node.parentElement);
                }
            } else {
                const element = record.type === "attributes" ? record.target : record.target.parentElement;
                if (element) pending.add(element);
            }
        }
        if (pending.size && !frame) frame = requestAnimationFrame(flush);
    }).observe(document.body, {
        subtree: true, childList: true, characterData: true,
        attributes: true, attributeFilter: ["placeholder", "aria-label"],
    });
    document.querySelectorAll(widgets).forEach(translateWidget);
}
"""


@contextmanager
def page_toolbar(container):
    """Передаёт странице место под меню в пределах текущего запуска."""
    token = _toolbar.set(container)
    try:
        yield
    finally:
        _toolbar.reset(token)


def page_heading(title: str, context: str = ""):
    with _toolbar.get().container(key="page_heading", horizontal=True, vertical_alignment="center"):
        with st.container(width="stretch", gap=None):
            st.title(title, anchor=False)
            if context:
                st.text(context)
        return st.container(horizontal=True, width="content", vertical_alignment="center")


def render_layout_style():
    # Keep spacing in the document head when Streamlit replaces page elements.
    st.html(f"""
    <span class="hydraulic-spacing-bootstrap" hidden></span>
    <script>
    if (!document.getElementById("hydraulic-workspace-spacing")) {{
        const style = document.createElement("style");
        style.id = "hydraulic-workspace-spacing";
        style.textContent = { _WORKSPACE_SPACING!r };
        document.head.append(style);
    }}
    {notify.LAYOUT_JS}
    {_WIDGET_TRANSLATIONS}
    {_SECTOR_HISTORY_SHORTCUTS}
    </script>
    """, unsafe_allow_javascript=True)
    st.html(notify.STYLE + """
    <style>
    .stMain [data-testid="stMarkdownContainer"] hr {
        margin-block: .5rem;
    }
    .project-profile-title { overflow-wrap: anywhere; }
    .project-profile-title > span { font-weight: 400; }
    .project-profile-title > strong { font-weight: 600; }
    h3:has(> .project-profile-count) { color: #000; }
    .project-profile-title > span,
    .project-profile-count,
    .st-key-project_profile_list [data-testid="stCaptionContainer"],
    .st-key-project_profile_list [data-testid="stCaptionContainer"] p {
        color: color-mix(in srgb, var(--st-text-color, #1e293b) 60%, var(--st-background-color, white)) !important;
        opacity: 1;
    }
    .st-key-project_profile_list [data-testid="stCaptionContainer"] p {
        font-size: .75rem;
    }
    .st-key-project_profile_list [class*="st-key-project_remove_"] button {
        min-height: 1.75rem; min-width: 1.75rem; padding: 0; color: #b91c1c;
    }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"]:has(> hr:only-child) {
        display: flow-root;
    }
    [data-testid="stSidebar"] .stElementContainer:has([data-testid="stMarkdownContainer"] > hr:only-child) {
        /* Balance Streamlit's larger layout gap before a standalone divider. */
        margin-block: -.625rem .25rem;
    }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] hr {
        margin-block: 0;
    }
    div:has(> .st-key-workspace_header) {
        position: sticky;
        top: 0;
        z-index: 20;
        background: var(--st-background-color, white);
        border-bottom: 1px solid #e2e8f0;
        padding-block: .35rem .65rem;
    }
    .st-key-page_heading .stElementContainer:has(h1) { min-height: 2.25rem; }
    .st-key-page_heading h1 { font-size: 1.75rem; padding: 0; line-height: 1.25; }
    .st-key-page_heading [data-testid="stText"] {
        font: inherit; font-size: .875rem; color: #475569;
        overflow-wrap: anywhere; max-height: 3em; overflow-y: auto;
    }
    /* Place the brand beside Streamlit's collapse button. */
    [data-testid="stSidebarHeader"] { position: relative; z-index: 5; margin-bottom: -2.5rem; pointer-events: none; }
    [data-testid="stSidebarHeader"] button { pointer-events: auto; }
    .st-key-brand { padding-inline-end: 2.5rem; }
    .st-key-project_context [data-testid="stText"] {
        font-family: inherit; font-style: italic; overflow-wrap: anywhere;
    }
    .st-key-project_name_row { position: relative; }
    .st-key-project_name_row .stElementContainer:has(.hydraulic-project-warning) { position: static; }
    .st-key-project_name_row .stHtml:has(.hydraulic-project-warning) { display: flex; align-items: center; }
    .hydraulic-project-warning {
        display: inline-flex;
        align-items: center;
        height: 1.5rem;
        color: #a16207;
        font: normal 1rem/1 "Material Symbols Rounded";
        font-feature-settings: "liga";
        cursor: default;
    }
    #hydraulic-project-warning-text {
        position: absolute;
        z-index: 6;
        inset-inline: 0;
        top: 100%;
        padding: .5rem .75rem;
        color: var(--st-background-color, white);
        background: var(--st-text-color, #1e293b);
        border-radius: var(--st-base-radius, .5rem);
        font-size: .8125rem;
        line-height: 1.4;
        pointer-events: none;
        visibility: hidden;
    }
    .hydraulic-project-warning:is(:hover, :focus-visible) + #hydraulic-project-warning-text {
        visibility: visible;
    }
    .st-key-page_heading p, .st-key-project_context p { overflow-wrap: anywhere; }
    .stElementContainer:has(.hydraulic-spacing-bootstrap) { display: none; }
    .st-key-profile_editor h3 { font-size: 1.3125rem; padding-top: .5rem; }
    .st-key-profile_editor :is(input, table) { font-variant-numeric: tabular-nums; }
    .st-key-profile_editor [data-testid="stWidgetLabel"] p { font-size: .875rem; }
    .st-key-profile_coordinates { position: relative; }
    .st-key-profile_coordinates [data-baseweb="input"] { padding-inline-end: 2.5rem; }
    .st-key-profile_coordinates .stElementContainer:has(.stButton) {
        position: absolute;
        inset-inline-end: .125rem;
        bottom: .125rem;
        width: auto;
        z-index: 1;
    }
    .st-key-profile_coordinates .stButton button {
        width: 2.25rem;
        min-height: 2.25rem;
        padding: 0;
        color: var(--st-primary-color, #2563eb);
    }
    .st-key-profile_coordinates .stButton button [data-testid="stMarkdownContainer"] {
        position: absolute;
        width: 1px;
        height: 1px;
        overflow: hidden;
        clip-path: inset(50%);
    }
    .st-key-profile_editor :is(input, button, [tabindex], [id]) { scroll-margin-top: 10rem; }
    .st-key-brand p { font-size: 1.25rem; font-weight: 650; color: #2563eb; }
    .st-key-delete_profile button { color: #b91c1c; }
    .st-key-profile_switch { flex-wrap: nowrap; }
    .st-key-profile_switch button kbd { display: none; }
    [data-testid="stMultiSelect"]:not(:has(input:disabled)) [data-tag],
    :is([data-testid="stMultiSelectDropdown"], [data-testid="stSelectboxVirtualDropdown"])
    [role="option"][aria-selected="true"] [data-item-hl] {
        background-color: rgb(237, 245, 255);
        color: var(--st-text-color, #1e293b);
    }
    :is([data-testid="stMultiSelectDropdown"], [data-testid="stSelectboxVirtualDropdown"])
    [role="option"][aria-selected="true"]:is([data-hovered], [data-focused]) [data-item-hl] {
        background-color: color-mix(in srgb, var(--st-primary-color, #2563eb) 20%, var(--st-background-color, white));
    }
    .st-key-settings_category [data-testid="stButtonGroup"] :has(> button[data-variant="segmented_control"]) {
        flex-direction: column;
        flex-wrap: nowrap;
        align-items: stretch;
        gap: .125rem;
        overflow: visible;
    }
    .st-key-settings_category [data-testid="stButtonGroup"] button[data-variant="segmented_control"] {
        width: 100%;
        justify-content: flex-start;
        margin: 0;
        border: 0 !important;
        border-radius: .25rem;
        padding: .5rem .625rem .5rem .8125rem;
        color: inherit;
        background: transparent;
    }
    .st-key-settings_category [data-testid="stButtonGroup"] button[data-variant="segmented_control"]:hover {
        background: color-mix(in srgb, var(--st-primary-color, #2563eb) 5%, transparent);
    }
    .st-key-settings_category [data-testid="stButtonGroup"] button[data-variant="segmented_control"][data-selected] {
        box-shadow: inset .1875rem 0 0 var(--st-primary-color, #2563eb);
        background: rgb(237, 245, 255);
    }
    .st-key-settings_category [data-testid="stButtonGroup"] button[data-variant="segmented_control"]:focus-visible {
        outline: 2px solid var(--st-primary-color, #2563eb);
        outline-offset: -2px;
    }
    :is(.st-key-longitudinal_profile_picker, .st-key-longitudinal_level_picker)
    :has(> [data-testid="stMultiSelectTagsContainer"]) {
        max-height: none;
    }
    :is(.st-key-longitudinal_profile_picker, .st-key-longitudinal_level_picker)
    [data-testid="stMultiSelectTagsContainer"] {
        min-width: 0;
        overflow: visible;
    }
    [data-testid="stMultiSelectTagsContainer"] ~ button {
        align-self: center;
    }
    .st-key-profile_switch [data-testid="stSelectbox"] { min-width: 0; }
    @media (min-height: 680px) {
        div:has(> .st-key-project_context) {
            position: sticky; top: 0; z-index: 4;
            background: var(--st-secondary-background-color, #f8fafc);
            padding-block: 0 .5rem;
        }
    }
    /* Streamlit adds headerHeight to the main padding when the expand button appears. */
    .stAppHeader:has([data-testid="stExpandSidebarButton"]) ~ .stMain .stMainBlockContainer {
        padding-top: .5rem;
    }
    .stAppHeader:has([data-testid="stExpandSidebarButton"]) {
        background: transparent;
        pointer-events: none;
    }
    .stAppHeader:has([data-testid="stExpandSidebarButton"]) [data-testid="stToolbar"] {
        pointer-events: none;
    }
    .stAppHeader button { pointer-events: auto; }
    .stAppHeader:has([data-testid="stExpandSidebarButton"]) ~ .stMain .st-key-page_menu {
        padding-inline-start: 3rem;
        min-height: 2.5rem;
    }
    @media (max-width: 768px) {
        .st-key-page_menu { gap: .125rem; }
    }
    @media (max-width: 768px), (max-height: 500px) {
        .st-key-workspace_header { max-height: 40dvh; overflow-y: auto; }
        .st-key-profile_editor :is(input, button, [tabindex], [id]) { scroll-margin-top: calc(41dvh + 4rem); }
    }
    </style>
    """ + f"<style>{_WORKSPACE_SPACING}</style>")
