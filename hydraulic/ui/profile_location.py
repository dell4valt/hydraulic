"""Выбор координат створа на карте."""

import math

import streamlit as st


_MAP = st.components.v2.component(
    "hydraulic_profile_location",
    html="""
<label class="location-layer">
  Подложка
  <select disabled>
    <option value="street">OpenStreetMap</option>
    <option value="topographic">OpenTopoMap</option>
    <option value="satellite">Esri World Imagery</option>
  </select>
</label>
<div class="location-map" aria-label="Карта для выбора координат створа"></div>
""",
    css="""
.location-map { height: min(50vh, 26rem); min-height: 14rem; }
.location-layer { display: flex; align-items: center; gap: .5rem; margin-bottom: .5rem; font-size: .875rem; }
.location-layer select {
  font: inherit;
  color: var(--st-text-color, #1e293b);
  background: var(--st-secondary-background-color, #f8fafc);
  border: 1px solid var(--st-border-color, #cbd5e1);
  border-radius: .5rem;
  min-height: 2.25rem;
  padding-inline: .5rem;
}
.location-map .leaflet-tooltip.station-label {
  max-width: 12rem;
  padding: .2rem .45rem;
  border: 1px solid #cbd5e1;
  border-radius: .375rem;
  background: #f8fafc;
  box-shadow: 0 1px 3px #0f172a26;
  color: #1e293b;
  font: 500 .75rem/1.35 var(--st-font, system-ui), sans-serif;
  white-space: pre-line;
  overflow-wrap: anywhere;
}
.location-map .leaflet-tooltip.station-label.leaflet-tooltip-right::before { display: none; }
.location-map .leaflet-tooltip.station-label-current {
  background: #fff7ed;
  border-color: #fdba74;
  color: #7c2d12;
  font-weight: 600;
}
""",
    js=r"""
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
  const layerPicker = parentElement.querySelector(".location-layer select");
  const style = document.createElement("link");
  style.rel = "stylesheet";
  style.href = "https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.css";
  node.before(style);
  let map;
  let closed = false;
  loadLeaflet().then(L => {
    if (closed) return;
    map = L.map(node).setView([55, 60], 3);
    const osm = '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a>';
    const layers = {
      street: L.tileLayer("https://tile.openstreetmap.org/{z}/{x}/{y}.png", {
        maxNativeZoom: 19, maxZoom: 19, attribution: osm,
      }),
      topographic: L.tileLayer("https://tile.opentopomap.org/{z}/{x}/{y}.png", {
        maxNativeZoom: 17, maxZoom: 19,
        attribution: osm + ' · SRTM · <a href="https://opentopomap.org/">OpenTopoMap</a> (CC BY-SA)',
      }),
      satellite: L.tileLayer("https://services.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}", {
        maxZoom: 19, attribution: "Esri, Maxar, Earthstar Geographics, GIS User Community",
      }),
    };
    let activeLayer = layers[layerPicker.value].addTo(map);
    layerPicker.disabled = false;
    layerPicker.onchange = () => {
      map.removeLayer(activeLayer);
      activeLayer = layers[layerPicker.value].addTo(map);
    };

    const bounds = L.latLngBounds([]);
    for (const {point, titles} of data.stations) {
      const label = document.createElement("span");
      label.textContent = titles.join("\n");
      const isCurrent = data.point && point.every((value, index) => value === data.point[index]);
      L.circleMarker(point, {
        radius: isCurrent ? 7 : 5, color: "white", weight: 2,
        fillColor: isCurrent ? "#b45309" : "#2563eb", fillOpacity: 1,
      }).bindTooltip(label, {
        permanent: true, direction: "right", offset: [8, 0], opacity: 1,
        className: isCurrent ? "station-label station-label-current" : "station-label",
      }).addTo(map);
      bounds.extend(point);
    }
    if (data.point && !data.stations.some(({point}) => point.every((value, index) => value === data.point[index]))) {
      L.circleMarker(data.point, {radius: 7, color: "#b45309"}).addTo(map);
      bounds.extend(data.point);
    }
    if (bounds.isValid()) map.fitBounds(bounds, {padding: [32, 32], maxZoom: 13, animate: false});
    map.on("click", ({latlng}) => {
      const point = latlng.wrap();
      setTriggerValue("point", [point.lat, point.lng]);
    });
  }).catch(() => {
    if (!closed) node.textContent = "Не удалось загрузить карту. Координаты можно ввести вручную.";
  });
  return () => {
    closed = true;
    layerPicker.onchange = null;
    layerPicker.disabled = true;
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
    st.caption("Нажмите на карте, чтобы заполнить широту и долготу створа в WGS84.")
    stations = {}
    for profile in st.session_state["project_profiles"].values():
        point = _parse_point(profile["coords"])
        if point is not None:
            stations.setdefault(point, []).append(profile["title"])
    result = _MAP(
        key=f"{field_key}_map",
        data={
            "point": _parse_point(current),
            "stations": [{"point": point, "titles": titles} for point, titles in stations.items()],
        },
        on_point_change=lambda: None,
    )
    if result.point is not None:
        lat, lon = result.point
        if math.isfinite(lat) and math.isfinite(lon) and abs(lat) <= 90 and abs(lon) <= 180:
            st.session_state[f"{field_key}_pending"] = f"{lat:.6f}, {lon:.6f}"
            st.rerun()
    if st.button("Отмена", key=f"{field_key}_cancel_map"):
        st.rerun()
