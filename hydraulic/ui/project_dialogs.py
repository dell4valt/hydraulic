"""Название проекта и импорт исходных данных."""

from html import escape

import streamlit as st

from hydraulic.precision import display, spec
from hydraulic.profile_data import make_morfostvor
from hydraulic.project_settings import use_project_settings
from hydraulic.ui import notifications as notify
from hydraulic.ui.project_ui import delete_project_profile, mark_profiles_changed, render_profile_selector, render_project_imports


def _render_project_name(name_key: str) -> bool:
    state = st.session_state
    controls = st.container(horizontal=True, vertical_alignment="bottom", gap="small")
    field = controls.container(width="stretch", gap="xsmall")
    name = field.text_input("Название проекта", value=state["project_name"], key=name_key).strip()
    changed = name != state["project_name"]
    if not name:
        notify.error("Введите название проекта.", target=field)
    if controls.button(
        "Сохранить название", icon=":material/save:", type="primary", key=f"{name_key}_save",
        disabled=not name or not changed,
    ):
        state["project_name"] = name
        state["project_name_changed"] = True
        state.pop("profile_export_id", None)
        other_key = "project_page_name_input" if name_key == "project_name_input" else "project_name_input"
        state.pop(other_key, None)
        st.rerun()
    if name and changed:
        notify.status("Есть изменения", target=st)
    return changed


def _profile_related_maps(state):
    longitudinal = state.get("longitudinal_state", {})
    return (
        state.get("project_deformations", {}),
        state.get("calculation_results_by_source", {}),
        longitudinal.get("stations", {}),
        longitudinal.get("slopes", {}),
        longitudinal.get("results", {}),
    )


def _remove_profile(profile_id, removed):
    state = st.session_state
    state_before = {
        "profile": state["project_profiles"][profile_id],
        "related_values": [(mapping, mapping[profile_id]) for mapping in _profile_related_maps(state)
                           if profile_id in mapping],
        "selected_for_longitudinal": profile_id in state.get("longitudinal_state", {}).get("profiles", []),
        "was_active": state["active_profile_id"] == profile_id,
    }
    delete_project_profile(profile_id)
    state_before["fallback_active"] = state["active_profile_id"]
    removed[profile_id] = state_before
    st.rerun()


def _restore_profile(profile_id, order, removed):
    state = st.session_state
    entry = removed.pop(profile_id)
    profiles = state["project_profiles"]
    profiles[profile_id] = entry["profile"]
    state["project_profiles"] = {key: profiles[key] for key in order if key in profiles}
    for mapping, value in entry["related_values"]:
        mapping[profile_id] = value
    if entry["selected_for_longitudinal"]:
        longitudinal = state["longitudinal_state"]
        selected = {*longitudinal.get("profiles", []), profile_id}
        longitudinal["profiles"] = [key for key in order if key in selected]
    active = state["active_profile_id"]
    if active is None or (entry["was_active"] and active == entry["fallback_active"]):
        state["active_profile_id"] = profile_id
    mark_profiles_changed()
    st.rerun()


def _render_profile_title(number: int, title: str) -> None:
    st.html(f'<div class="project-profile-title"><span>{number}.</span> <strong>{escape(title)}</strong></div>')


def _render_profile_list(profiles):
    state = st.session_state
    removed = state.setdefault("project_profile_removals", {})
    order = state.setdefault("project_profile_list_order", list(profiles))
    order.extend(key for key in profiles if key not in order)
    with st.container(key="project_profile_list", gap="xsmall"):
        columns = st.columns(2, gap="small")
        for index, profile_id in enumerate(order):
            with columns[index % 2].container(horizontal=True, gap="xsmall"):
                if profile_id in removed:
                    entry = removed[profile_id]
                    with st.container(width="stretch", gap=None):
                        _render_profile_title(index + 1, entry["profile"]["title"])
                        notify.status("Створ удалён", target=st)
                    if st.button("Отменить", key=f"project_restore_{profile_id}"):
                        _restore_profile(profile_id, order, removed)
                    continue
                profile = profiles[profile_id]
                with st.container(width="stretch", gap=None):
                    _render_profile_title(index + 1, profile["title"])
                    stations = [point[0] for point in profile["points"] if point[0] is not None]
                    length_label = "Длина не указана"
                    if stations:
                        length = display(max(stations) - min(stations), "station").replace(".", ",")
                        length_label = f"{length} м"
                    details = [length_label, f"Участков: {len(profile['sectors'])}"]
                    if profile.get("date"):
                        details.append(profile["date"])
                    st.caption(" · ".join(details))
                    water = make_morfostvor(profile).longitudinal_water_elevation
                    bottom = min(y for _, y in profile["points"])
                    water_label = f"{water:{spec('elevation')}} м".replace(".", ",") if water is not None else "не указан"
                    bottom_label = f"{bottom:{spec('elevation')}} м".replace(".", ",")
                    st.caption(f"Урез воды: {water_label} · Низшее дно: {bottom_label}")
                if st.button("×", key=f"project_remove_{profile_id}", type="tertiary",
                             help=f"Удалить створ «{profile['title']}»"):
                    _remove_profile(profile_id, removed)


def render_project_settings(*, modal: bool = False) -> None:
    state = st.session_state
    prefix = "project_" if modal else "project_page_"
    name_key = f"{prefix}name_input"
    name_changed = _render_project_name(name_key)

    profiles = state["project_profiles"]
    st.markdown(
        f'### Створы проекта <span class="project-profile-count">({len(profiles)})</span>',
        unsafe_allow_html=True,
    )
    if profiles or (modal and state.get("project_profile_removals")):
        if modal:
            _render_profile_list(profiles)
        else:
            render_profile_selector(f"{prefix}profile_select")
    elif modal:
        st.caption("В проекте пока нет створов.")
    if render_project_imports(key_prefix=prefix):
        st.rerun()

    if modal:
        controls = st.container(horizontal=True, horizontal_alignment="right")
        if controls.button(
            "Закрыть без сохранения названия" if name_changed else "Закрыть",
            key="project_settings_close",
        ):
            state.pop("project_dialog", None)
            state.pop("project_profile_removals", None)
            state.pop("project_profile_list_order", None)
            state.pop(name_key, None)
            st.rerun()


@st.dialog("Настройки проекта", width="large", dismissible=False)
def _project_settings_dialog() -> None:
    with use_project_settings(st.session_state["project_settings"]):
        render_project_settings(modal=True)


def render_project_dialog() -> None:
    if st.session_state.get("project_dialog"):
        _project_settings_dialog()
