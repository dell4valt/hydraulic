"""Выбор координат створа на карте."""

import math

import streamlit as st


_MAP = st.components.v2.component(
    "hydraulic_profile_location",
    html='<div class="location-map" aria-label="Карта для выбора координат створа"></div>',
    css=".location-map { height: min(50vh, 26rem); min-height: 14rem; }",
    js="""
let leaflet;
function loadLeaflet() {
  if (!leaflet) {
    const base = "https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/";
    leaflet = import(base + "leaflet-src.esm.js").catch(error => {
      leaflet = null;
      throw error;
    });
  }
  return leaflet;
}

export default function ({parentElement, data, setTriggerValue}) {
  const node = parentElement.querySelector(".location-map");
  const style = document.createElement("link");
  style.rel = "stylesheet";
  style.href = "https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.css";
  node.before(style);
  let map;
  let closed = false;
  loadLeaflet().then(L => {
    if (closed) return;
    map = L.map(node).setView(data.point ?? [55, 60], data.point ? 13 : 3);
    L.tileLayer("https://tile.openstreetmap.org/{z}/{x}/{y}.png", {
      maxZoom: 19,
      attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a>',
    }).addTo(map);
    if (data.point) L.circleMarker(data.point, {radius: 7}).addTo(map);
    map.on("click", ({latlng}) => {
      const point = latlng.wrap();
      setTriggerValue("point", [point.lat, point.lng]);
    });
  }).catch(() => {
    if (!closed) node.textContent = "Не удалось загрузить карту. Координаты можно ввести вручную.";
  });
  return () => {
    closed = true;
    map?.remove();
    style.remove();
  };
}
""",
)


def _parse_point(value: str) -> tuple[float, float] | None:
    try:
        lat, lon = map(float, value.split(","))
    except ValueError:
        return None
    if -90 <= lat <= 90 and -180 <= lon <= 180:
        return lat, lon
    return None


@st.dialog("Координаты створа", width="large")
def select_profile_location(field_key: str, current: str) -> None:
    st.caption("Нажмите на карте, чтобы заполнить широту и долготу в WGS84.")
    result = _MAP(key=f"{field_key}_map", data={"point": _parse_point(current)}, on_point_change=lambda: None)
    if result.point is not None:
        lat, lon = result.point
        if math.isfinite(lat) and math.isfinite(lon) and abs(lat) <= 90 and abs(lon) <= 180:
            st.session_state[f"{field_key}_pending"] = f"{lat:.6f}, {lon:.6f}"
            st.rerun()
    if st.button("Отмена", key=f"{field_key}_cancel_map"):
        st.rerun()
