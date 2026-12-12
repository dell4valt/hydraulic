"""Сброс выбора на графике без вмешательства в работу полей ввода."""

import streamlit as st


_escape = st.components.v2.component(
    "hydraulic_situation_escape",
    js="""
    export default function ({setTriggerValue}) {
        function cancel(event) {
            if (event.key !== "Escape" || event.repeat || event.defaultPrevented || event.isComposing
                || document.querySelector('[role="dialog"], [role="listbox"]')) return;
            if (event.composedPath().some(node => node instanceof Element
                && (node.isContentEditable || node.matches('input, textarea, select, [role="grid"]')))) return;
            event.preventDefault();
            setTriggerValue("cancel", true);
        }
        document.addEventListener("keydown", cancel);
        return () => document.removeEventListener("keydown", cancel);
    }
    """,
)


def situation_cancelled(key: str) -> bool:
    return bool(_escape(key=key, height=0, on_cancel_change=lambda: None).cancel)
