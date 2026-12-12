"""Компактная таблица выбора коэффициента шероховатости."""

import streamlit as st

from hydraulic import config


_TABLE = st.components.v2.component(
    "hydraulic_roughness_table",
    html="""
<table aria-label="Коэффициенты шероховатости">
  <thead><tr><th scope="col">n</th><th scope="col">Описание</th></tr></thead>
  <tbody></tbody>
</table>
""",
    css="""
table { border-collapse: collapse; width: 100%; font-size: .875rem; line-height: 1.35; }
th, td { padding: .25rem .4rem; text-align: left; vertical-align: top; }
th { position: sticky; top: 0; background: var(--st-background-color, white); }
td { border-top: 1px solid var(--st-border-color, #e2e8f0); white-space: normal; overflow-wrap: anywhere; }
td:first-child { width: 1%; white-space: nowrap; }
tbody tr, button { cursor: pointer; }
tbody tr:hover, tbody tr:focus-within { background: rgb(237, 245, 255); color: #1e293b; }
button { border: 0; padding: 0; background: transparent; color: inherit; font: inherit; }
""",
    js="""
export default function ({parentElement, data, setTriggerValue}) {
  const body = parentElement.querySelector("tbody");
  body.replaceChildren(...data.rows.map(([value, description], index) => {
    const row = document.createElement("tr");
    row.dataset.index = index;
    const number = row.insertCell();
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = value;
    button.setAttribute("aria-label", `Подставить n = ${value}. ${description}`);
    number.append(button);
    row.insertCell().textContent = description;
    return row;
  }));
  body.onclick = event => {
    const row = event.target.closest("tr[data-index]");
    if (row) setTriggerValue("row", Number(row.dataset.index));
  };
  return () => { body.onclick = null; };
}
""",
)


def select_roughness_row(rows, key: str) -> int | None:
    # Соседние нормативные значения должны оставаться различимыми.
    digits = max(3, config.DECIMALS["roughness"])
    result = _TABLE(
        key=key,
        data={"rows": [(f"{value:.{digits}f}".replace(".", ","), description) for value, description in rows]},
        on_row_change=lambda: None,
    )
    return result.row
