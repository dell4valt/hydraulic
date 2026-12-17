"""Выбор координат створа на карте."""

import streamlit as st

from hydraulic.deformation_profile import bank_crests
from hydraulic.precision import display
from hydraulic.profile_validation import is_index, is_number
from hydraulic.ui import notifications as notify
from hydraulic.ui.map_settings import LAYER_OPTIONS, MAP_PREFERENCES_JS, browser_keys
from hydraulic.ui.profile_situation import profile_waterlines


_MAP = st.components.v2.component(
    "hydraulic_profile_location",
    # Стили JavaScript API карт загружаются провайдерами в основной документ.
    isolate_styles=False,
    html="""
<div class="location-controls location-toolbar">
  <div class="location-group" role="group" aria-label="Масштаб карты">
    <button class="locate" disabled>
      <svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="7"/><path d="M12 2v5m0 10v5M2 12h5m10 0h5"/><circle cx="12" cy="12" r="2"/></svg>
      Приблизить створ
    </button>
    <button class="overview" disabled>
      <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 9V3h6m6 0h6v6m0 6v6h-6m-6 0H3v-6M7 14l5-5 5 5"/></svg>
      Все створы
    </button>
  </div>
  <div class="location-group" role="group" aria-label="Направление створа">
    <button class="direction" disabled aria-pressed="false">
      <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 21V3m-5 5 5-5 5 5M2 13h20m-10 4h4v-4"/></svg>
      Перпендикуляр к течению
    </button>
    <button class="reverse" disabled>
      <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 7h18l-4-4M21 17H3l4 4"/></svg>
      Развернуть на 180°
    </button>
  </div>
</div>
<div class="location-viewport">
<div class="location-map" aria-label="Карта для выбора координат створа"></div>
<div class="map-key" hidden>
  <span><b aria-hidden="true">▼</b> Бровка русла</span>
  <span><strong aria-hidden="true">●</strong> Граница расчётного участка</span>
  <span><b class="water" aria-hidden="true">◆</b> Урез воды</span>
</div>
<label class="location-layer">
  <select aria-label="Подложка карты" disabled>
    """ + LAYER_OPTIONS + """
  </select>
</label>
</div>
<div class="location-status" role="status" hidden></div>
<p class="location-hint" role="status"></p>
<div class="location-controls">
  <label>Азимут, °<input class="angle" inputmode="decimal" placeholder="0–360" disabled></label>
  <span class="length"></span>
  <span class="axis-coords"></span>
  <div class="location-actions">
    <button class="apply" disabled><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m4 12 5 5L20 6"/></svg>Применить</button>
    <button class="cancel"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 6 12 12M6 18 18 6"/></svg>Отмена</button>
  </div>
</div>
""",
    css="""
.location-viewport { position: relative; isolation: isolate; margin-top: .5rem; }
.location-map { height: clamp(16rem, 64vh, 52rem); z-index: 0; }
.location-layer {
  position: absolute; top: 10px; right: 10px; z-index: 1;
  max-width: calc(100% - 4.5rem); font-size: .875rem;
}
.location-layer select {
  max-width: 100%; cursor: pointer; box-shadow: 0 1px 5px #0f172a40;
}
.location-controls { display: flex; flex-wrap: wrap; align-items: center; gap: .5rem; font-size: .875rem; }
.location-controls label { display: flex; align-items: center; gap: .5rem; margin: 0; }
.location-toolbar { gap: .75rem; }
.location-group { display: flex; max-width: 100%; }
.location-controls button {
  display: inline-flex; gap: .375rem; align-items: center; justify-content: center; line-height: 1.2;
}
.location-controls button svg {
  width: 18px; height: 18px; flex: none; fill: none; stroke: currentColor;
  stroke-width: 1.8; stroke-linecap: round; stroke-linejoin: round;
}
.location-controls .location-group button {
  padding: .375rem .75rem; border-radius: 0; background: var(--st-background-color, white);
}
.location-controls .location-group button:first-child { border-radius: .5rem 0 0 .5rem; }
.location-controls .location-group button:last-child { border-radius: 0 .5rem .5rem 0; margin-left: -1px; }
.location-controls .location-group button:is(:hover:enabled,:focus-visible,[aria-pressed=true]) {
  color: #1d4ed8; border-color: #2563eb; background: rgb(237, 245, 255); z-index: 1;
}
.location-viewport .map-key {
  position: absolute; bottom: 3.25rem; left: 10px; z-index: 1; pointer-events: none;
  padding: .375rem .625rem; color: #1e293b; background: #fffffff0;
  box-shadow: 0 1px 5px #0f172a40; border-radius: .5rem; font-size: .8125rem; line-height: 1.55;
}
.map-key span { display: block; }
.map-key :is(b,strong) { display: inline-block; width: 1rem; text-align: center; }
.location-map .leaflet-control-scale-line { background: #ffffffe6; color: #1e293b; border-color: #334155; }
@media (max-width: 540px) {
  .location-toolbar .location-group { width: 100%; }
  .location-toolbar .location-group button { flex: 1; padding-inline: .25rem; font-size: .8125rem; }
  .location-viewport .map-key { font-size: .6875rem; bottom: 4.5rem; padding: .25rem; }
}
.map-key b { color: #047857; }
.map-key strong { color: #7c3aed; }
.map-key .water { color: #0284c7; }
.location-map .profile-detail { pointer-events: none; }
.location-controls .axis-coords { font-variant-numeric: tabular-nums; }
.location-controls .angle { width: 5rem; }
.location-controls button { cursor: pointer; }
.location-controls button:disabled { opacity: .5; cursor: default; }
.location-controls .apply {
  color: white; background: var(--st-primary-color, #2563eb);
}
.location-actions { display: flex; gap: .5rem; margin-left: auto; }
.location-controls button:hover:not(:disabled) { border-color: #2563eb; }
.location-status { font-size: .8125rem; margin-top: .5rem; }
.location-hint { font-size: .875rem; margin: .5rem 0; }
.location-map .profile-handle {
  display: grid; place-items: center; background: #2563eb; color: white;
  border: 2px solid white; border-radius: 50%; box-sizing: border-box;
  font: bold 12px system-ui; box-shadow: 0 1px 4px #0f172a66;
}
.location-map .profile-axis { background: #b45309; }
.location-layer select, .location-controls :is(input, button) {
  font: inherit;
  color: var(--st-text-color, #1e293b);
  background: var(--st-secondary-background-color, #f8fafc);
  border: 1px solid var(--st-border-color, #cbd5e1);
  border-radius: .5rem;
  min-height: 2.25rem;
  padding-inline: .5rem;
}
.location-map .leaflet-tooltip.station-label {
  width: max-content;
  max-width: none;
  padding: 0;
  border: none;
  background: transparent;
  box-shadow: none;
  color: #1e293b;
  font: 600 .8125rem/1.35 var(--st-font, system-ui), sans-serif;
  white-space: pre;
  writing-mode: horizontal-tb;
  -webkit-text-stroke: 3px white;
  paint-order: stroke fill;
}
.location-map .leaflet-tooltip.station-label::before { display: none; }
""",
    js=MAP_PREFERENCES_JS + r"""
// Прямая геодезическая задача на эллипсоиде WGS84 (формулы Винценти).
const rad = Math.PI / 180, a = 6378137, f = 1 / 298.257223563, b = a * (1 - f);
function destination([lat, lon], distance, angle) {
  const az = angle * rad, u = Math.atan((1 - f) * Math.tan(lat * rad));
  const sinU = Math.sin(u), cosU = Math.cos(u), sinA = cosU * Math.sin(az);
  const cos2A = 1 - sinA * sinA, u2 = cos2A * (a*a - b*b) / (b*b);
  const A = 1 + u2/16384 * (4096 + u2 * (-768 + u2 * (320 - 175*u2)));
  const B = u2/1024 * (256 + u2 * (-128 + u2 * (74 - 47*u2)));
  const sigma1 = Math.atan2(Math.tan(u), Math.cos(az));
  const base = distance / (b*A);
  let sigma = base;
  for (let i = 0; i < 6; i++) {
    const m = Math.cos(2*sigma1 + sigma), s = Math.sin(sigma), c = Math.cos(sigma);
    sigma = base + B*s*(m + B/4*(c*(2*m*m-1) - B/6*m*(4*s*s-3)*(4*m*m-3)));
  }
  const m = Math.cos(2*sigma1 + sigma), s = Math.sin(sigma), c = Math.cos(sigma);
  const t = sinU*s - cosU*c*Math.cos(az);
  const phi = Math.atan2(sinU*c + cosU*s*Math.cos(az), (1-f)*Math.hypot(sinA,t));
  const lambda = Math.atan2(s*Math.sin(az), cosU*c - sinU*s*Math.cos(az));
  const C = f/16*cos2A*(4 + f*(4-3*cos2A));
  const delta = lambda - (1-C)*f*sinA*(sigma + C*s*(m+C*c*(2*m*m-1)));
  return [phi/rad, lon + delta/rad];
}
function endpoints(center, [left, right], angle) {
  return [destination(center, left, angle+180), destination(center, right, angle)];
}
function bearing([lat, lon], pos, previous, offset) {
  const phi = lat * rad, target = pos.lat * rad, dl = (pos.lng-lon)*rad;
  // Проекция хорды на восток и север в касательной плоскости WGS84.
  const e2 = f*(2-f);
  const ratio = Math.sqrt((1-e2*Math.sin(target)**2)/(1-e2*Math.sin(phi)**2));
  const east = Math.cos(target)*Math.sin(dl);
  const north = Math.cos(phi)*((1-e2)*Math.sin(target) + e2*ratio*Math.sin(phi))
                - Math.sin(phi)*Math.cos(target)*Math.cos(dl);
  if (Math.hypot(east, north) < 1e-12) return previous;
  return (Math.atan2(east, north)/rad + offset + 360) % 360;
}

const cdn = "https://cdn.jsdelivr.net/npm/";
const scripts = new Map();
function loadScript(url) {
  if (!scripts.has(url)) {
    const script = document.createElement("script");
    const ready = new Promise((resolve, reject) => {
      const timer = setTimeout(reject, 15000);
      script.onload = () => { clearTimeout(timer); resolve(); };
      script.onerror = () => { clearTimeout(timer); reject(); };
      script.src = url;
      document.head.appendChild(script);
    });
    scripts.set(url, ready.catch(() => {
      scripts.delete(url);
      script.remove();
      throw new Error("Сервис карт недоступен");
    }));
  }
  return scripts.get(url);
}

async function loadLeaflet() {
  // Оба адаптера регистрируют слои в глобальном объекте Leaflet.
  if (!window.L) await loadScript(cdn + "leaflet@1.9.4/dist/leaflet.js");
  return window.L;
}

async function satelliteLayer(L, provider, key) {
  if (provider === "yandex") {
    if (!window.ymaps) {
      await loadScript("https://api-maps.yandex.ru/2.1/?lang=ru_RU&apikey=" + encodeURIComponent(key));
    }
    await new Promise((resolve, reject) => window.ymaps.ready(resolve, reject));
    if (!L.yandex) await loadScript(cdn + "leaflet-plugins@3.4.0/layer/tile/Yandex.js");
    return L.yandex("yandex#satellite");
  }
  if (!window.google?.maps?.importLibrary) {
    await loadScript("https://maps.googleapis.com/maps/api/js?language=ru&key=" + encodeURIComponent(key));
  }
  await window.google.maps.importLibrary("maps");
  if (!L.gridLayer.googleMutant) {
    await loadScript(cdn + "leaflet.gridlayer.googlemutant@0.14.0/dist/Leaflet.GoogleMutant.js");
  }
  return L.gridLayer.googleMutant({type: "satellite", maxZoom: 19});
}

export default function ({parentElement, data, setTriggerValue}) {
  const node = parentElement.querySelector(".location-map");
  const layerPicker = parentElement.querySelector(".location-layer select");
  parentElement.querySelector(".cancel").onclick = () => setTriggerValue("cancel", true);
  const style = document.createElement("link");
  style.rel = "stylesheet";
  style.href = "https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.css";
  node.before(style);
  let map;
  let closed = false;
  loadLeaflet().then(L => {
    if (closed) return;
    map = L.map(node).setView([55, 60], 3);
    const scale = L.control.scale({position: "bottomleft", imperial: false, maxWidth: 120}).addTo(map);
    const scaleLabel = scale.getContainer().querySelector(".leaflet-control-scale-line");
    function localizeScale() {
      scaleLabel.textContent = scaleLabel.textContent.replace(/km$/, "км").replace(/m$/, "м").replace(".", ",");
    }
    map.on("move", localizeScale);
    localizeScale();
    const osm = '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a>';
    const preferences = readPreferences();
    const providers = providerKeys(preferences, data.providers);
    const layers = {
      street: L.tileLayer(imagery.street, {
        maxNativeZoom: 19, maxZoom: 19, attribution: osm,
      }),
      topographic: L.tileLayer(imagery.topographic, {
        maxNativeZoom: 17, maxZoom: 19,
        attribution: osm + ' · SRTM · <a href="https://opentopomap.org/">OpenTopoMap</a> (CC BY-SA)',
      }),
      satellite: L.tileLayer(imagery.satellite, {
        maxZoom: 19, attribution: "Esri, Maxar, Earthstar Geographics, GIS User Community",
      }),
    };
    const status = parentElement.querySelector(".location-status");
    for (const option of layerPicker.options) {
      if (Object.hasOwn(providers, option.value) && !providers[option.value]) {
        option.disabled = true;
        option.textContent += " (нужен API-ключ)";
      }
    }
    let current = "street";
    let preferred = preferences.layer;
    if (!preferred || preferred === "last") {
      try { preferred = localStorage.getItem(layerPreference); } catch {}
    }
    if (Object.hasOwn(layers, preferred)) current = preferred;
    layers[current].addTo(map);
    layerPicker.value = current;
    layerPicker.disabled = false;
    async function switchLayer(name) {
      if (closed || name === current) return;
      layerPicker.disabled = true;
      status.hidden = true;
      let timer;
      try {
        if (!Object.hasOwn(layers, name)) {
          status.dataset.notice = "busy";
          status.textContent = "Подключается спутниковая подложка…";
          status.hidden = false;
          const timeout = new Promise((_, reject) => { timer = setTimeout(reject, 30000); });
          layers[name] = await Promise.race([satelliteLayer(L, name, providers[name]), timeout]);
        }
        if (closed) return;
        layers[name].addTo(map);
        map.removeLayer(layers[current]);
        current = name;
        layerPicker.value = name;
        status.hidden = true;
        try { localStorage.setItem(layerPreference, name); } catch {}
      } catch {
        if (closed) return;
        if (layers[name] && map.hasLayer(layers[name])) map.removeLayer(layers[name]);
        layerPicker.value = current;
        status.dataset.notice = "error";
        status.textContent = "Не удалось подключить подложку. Проверьте доступ к сервису и API-ключ.";
        status.hidden = false;
      } finally {
        clearTimeout(timer);
        if (!closed) layerPicker.disabled = false;
      }
    }
    layerPicker.onchange = () => switchLayer(layerPicker.value);
    if (Object.hasOwn(providers, preferred) && providers[preferred]) switchLayer(preferred);

    const get = name => parentElement.querySelector("." + name);
    const input = get("angle"), apply = get("apply"), reverse = get("reverse");
    const direction = get("direction"), locate = get("locate"), hint = get("location-hint");
    get("length").textContent = "Длина " + data.length + " м";
    const bounds = L.latLngBounds([]);
    function label(titles) {
      const text = document.createElement("span");
      text.textContent = titles.map(t => t.replace(/\s+/g, " ").trim()).join("\n");
      return text;
    }
    const tooltip = {permanent: true, direction: "auto", offset: [10, 0], opacity: 1, className: "station-label"};
    // Порог зависит от длины линии на экране, а не от номера уровня масштабирования.
    const minLinePixels = 100;
    const savedLines = [];
    function details(positions) {
      return positions.map(({offset, crest, boundary, water}) => {
        const circle = '<circle cx="16" cy="16" r="3.5" fill="#7c3aed"/>';
        const triangle = '<path d="M10 1 H22 L16 11 Z" fill="#047857"/>';
        const diamond = '<path d="M16 9 L23 16 L16 23 L9 16 Z" fill="#0284c7"/>';
        const icon = L.divIcon({
          className: "profile-detail", iconSize: [32, 32], iconAnchor: [16, 16],
          html: '<svg width="32" height="32" stroke="white" stroke-width="1.5" stroke-linejoin="round">'
            + (water ? diamond : "") + (boundary ? circle : "") + (crest ? triangle : "") + "</svg>",
        });
        const marker = L.marker([0, 0], {icon, interactive: false, keyboard: false, zIndexOffset: -100});
        return {offset, marker};
      });
    }
    function drawDetails(items, origin, azimuth, ends) {
      if (!items.length) return false;
      const visible = ends.length && map.project(ends[0]).distanceTo(map.project(ends[1])) >= minLinePixels;
      for (const {offset, marker} of items) {
        if (!visible) {
          marker.remove();
          continue;
        }
        marker.setLatLng(destination(origin, Math.abs(offset), azimuth + (offset < 0 ? 180 : 0)));
        if (!map.hasLayer(marker)) marker.addTo(map);
        marker.getElement().firstElementChild.style.transform = "rotate(" + (azimuth - 90) + "deg)";
      }
      return Boolean(visible);
    }
    const activeDetails = details(data.marks);
    let savedVisible = false;
    function updateDetails() {
      savedVisible = false;
      for (const args of savedLines) {
        if (drawDetails(...args)) savedVisible = true;
      }
    }
    for (const {point, titles, lines} of data.stations) {
      for (const [arms, angle, marks] of lines) {
        const ends = endpoints(point, arms, angle);
        L.polyline(ends, {color: "#475569", weight: 3, interactive: false}).addTo(map);
        savedLines.push([details(marks), point, angle, ends]);
        bounds.extend(ends);
      }
      L.circleMarker(point, {
        radius: 5, color: "white", weight: 2, fillColor: "#475569", fillOpacity: 1,
      }).bindTooltip(label(titles), tooltip).addTo(map);
      bounds.extend(point);
    }

    let center = data.point, angle = data.angle;
    let mode = !center ? "place" : angle == null ? "right" : null;
    const line = L.polyline([], {color: "#2563eb", weight: 4, interactive: false}).addTo(map);
    const overview = get("overview");
    const handles = [];
    let dragging = false;
    function render() {
      const fixed = !mode && angle != null;
      node.style.cursor = mode ? "crosshair" : "";
      overview.disabled = !center && !bounds.isValid();
      input.disabled = direction.disabled = locate.disabled = !center;
      reverse.disabled = apply.disabled = !fixed;
      direction.setAttribute("aria-pressed", String(mode === "flow"));
      hint.textContent = !center ? "Укажите ось русла на карте."
        : mode === "flow" ? "Щёлкните ниже по течению от оси. Створ повернётся поперёк русла."
        : mode ? "Щёлкните в сторону правого берега или введите азимут от севера по часовой стрелке."
        : "Перетащите оранжевую точку для перемещения, Л или П — для поворота вокруг оси.";
      if (!input.matches(":focus")) {
        input.setCustomValidity("");
        input.value = angle == null ? "" : String(Number(angle.toFixed(3)) % 360).replace(".", ",");
      }
      get("map-key").hidden = !savedVisible;
      if (!center) return;
      const axis = L.latLng(center).wrap();
      get("axis-coords").textContent = "Ось " + axis.lat.toFixed(6) + ", " + axis.lng.toFixed(6);
      const ends = angle == null ? [] : endpoints(center, data.arms, angle);
      if (drawDetails(activeDetails, center, angle, ends)) get("map-key").hidden = false;
      line.setLatLngs(ends.length ? [ends[0], center, ends[1]] : []);
      while (handles.length > ends.length + 1) handles.pop().remove();
      [center, ...ends].forEach((point, i) => {
        if (!handles[i]) {
          const size = i ? 22 : 16;
          const marker = L.marker(point, {
            draggable: true, autoPan: true, zIndexOffset: i ? 200 : 400,
            icon: L.divIcon({className: "profile-handle" + (i ? "" : " profile-axis"),
              html: ["", "Л", "П"][i], iconSize: [size, size]}),
          }).addTo(map);
          marker.getElement().setAttribute("aria-label", ["Ось русла", "Левый берег", "Правый берег"][i]);
          handles[i] = marker;
          if (!i) marker.bindTooltip(label([data.title]), {...tooltip, direction: "top", offset: [0,-9]});
          marker.on("dragstart", () => dragging = true);
          marker.on("click", () => {
            if (i && mode === "right") { mode = null; render(); }
          });
          marker.on("drag", () => {
            const pos = marker.getLatLng();
            if (!i) center = [pos.lat, pos.lng];
            else {
              angle = bearing(center, pos, angle, i === 1 ? 180 : 0);
              mode = null;
            }
            render();
          });
          marker.on("dragend", () => { dragging = false; render(); });
        }
        handles[i].setLatLng(point);
      });
    }
    function focus() {
      map.fitBounds(endpoints(center, data.arms, angle ?? 90), {padding: [52, 48], maxZoom: 19, animate: false});
    }
    function showAll() {
      const area = L.latLngBounds([]);
      if (bounds.isValid()) area.extend(bounds);
      if (center) {
        area.extend(center);
        if (angle != null) area.extend(endpoints(center, data.arms, angle));
      }
      if (area.isValid()) map.fitBounds(area, {padding: [44, 60], maxZoom: 18, animate: false});
    }
    overview.onclick = showAll;
    showAll();
    updateDetails();
    render();
    map.on("zoomend", () => { updateDetails(); render(); });
    map.on("dragstart", () => dragging = true);
    map.on("dragend", () => dragging = false);
    map.on("mousemove", ({latlng}) => {
      if (!center || !mode || dragging) return;
      angle = bearing(center, latlng, angle, mode === "flow" ? 90 : 0);
      render();
    });
    map.on("click", ({latlng}) => {
      if (!center) {
        center = [latlng.lat, latlng.lng];
        mode = "right";
        focus();
      } else if (mode) {
        angle = bearing(center, latlng, angle, mode === "flow" ? 90 : 0);
        if (angle != null) mode = null;
      } else return;
      render();
    });
    locate.onclick = focus;
    let savedAngle;
    direction.onclick = () => {
      if (mode === "flow") {
        angle = savedAngle;
        mode = angle == null ? "right" : null;
      } else {
        savedAngle = angle;
        mode = "flow";
      }
      render();
    };
    reverse.onclick = () => { angle = (angle + 180) % 360; render(); };
    input.oninput = () => {
      const value = input.value.trim().replace(",", ".");
      const valid = /^\d+(\.\d*)?$/.test(value) && Number(value) <= 360;
      input.setCustomValidity(valid ? "" : "Введите азимут от 0 до 360°.");
      if (!valid) {
        apply.disabled = reverse.disabled = true;
        hint.textContent = input.validationMessage;
        return;
      }
      mode = null;
      angle = Number(value) % 360;
      render();
    };
    apply.onclick = () => {
      if (!center || mode || angle == null) return;
      const pos = L.latLng(center).wrap();
      setTriggerValue("point", [pos.lat, pos.lng, angle]);
    };
  }).catch(() => {
    if (!closed) {
      node.dataset.notice = "error";
      node.setAttribute("role", "alert");
      node.textContent = "Не удалось загрузить карту. Координаты можно ввести вручную.";
    }
  });
  return () => {
    closed = true;
    for (const control of parentElement.querySelectorAll(".location-controls button, .angle")) {
      control.onclick = control.oninput = null;
    }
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


def profile_arms(points, borders):
    """Расстояния от оси русла до начала и конца профиля по пикетажу."""
    if len(points) < 2 or not all(is_number(v) for row in points for v in row):
        return None
    start, end = points[0][0], points[-1][0]
    if start >= end or any(a[0] > b[0] for a, b in zip(points, points[1:])):
        return None
    valid = [b for b in borders if is_index(b.get("point"), len(points)) and isinstance(b.get("type"), str)]
    crests = bank_crests(points, valid, {})
    left, right = crests["Левая"], crests["Правая"]
    if left is not None and right is not None and points[left][0] < points[right][0]:
        axis = (points[left][0] + points[right][0]) / 2
    else:
        axis = (start + end) / 2
    return [axis - start, end - axis]


def profile_marks(points, borders, sectors, arms, situation=(), waterline=None, manual_waterline=None):
    """Объединяем знаки, если у них совпадает пикетаж."""
    axis = points[0][0] + arms[0]
    marks = {}

    def add(x, kind):
        mark = marks.setdefault(x, {"offset": x - axis, "crest": False, "boundary": False, "water": False})
        mark[kind] = True

    for row in borders:
        kind = (row.get("type") or "").strip().casefold()
        if is_index(row.get("point"), len(points)) and kind in {"бровка левая", "бровка правая"}:
            add(points[row["point"]][0], "crest")

    for sector in sectors:
        for field in ("start_point", "end_point"):
            index = sector.get(field)
            if is_index(index, len(points)) and points[0][0] < points[index][0] < points[-1][0]:
                add(points[index][0], "boundary")

    try:
        level = float(str(waterline).strip().replace(",", "."))
    except ValueError:
        level = None
    rows = {i: {"x": x, "y": y} for i, (x, y) in enumerate(points)}
    for line in profile_waterlines(rows, situation, level if is_number(level) else None, manual_waterline):
        for x, y in (("x", "y"), ("x2", "y2")):
            # Подтопленный край съёмки не является пересечением с берегом.
            edge = points[0] if x == "x" else points[-1]
            if line[x] == edge[0] and line[y] > edge[1]:
                continue
            add(line[x], "water")
    return [marks[x] for x in sorted(marks)]


@st.dialog("Координаты створа", width=1536)
def select_profile_location(
    field_key, current, angle, title, points, borders, sectors, situation, waterline, manual_waterline,
):
    state = st.session_state
    points = [[row["x"], row["y"]] for row in points]
    arms = profile_arms(points, borders)
    if not arms:
        notify.warning("Для построения линии заполните точки профиля в порядке возрастания пикетажа.")
        return
    active = None if state.get("new_profile_draft") else state["active_profile_id"]
    stations = {}
    for key, profile in state["project_profiles"].items():
        point = _parse_point(profile["coords"])
        if key == active or point is None:
            continue
        station = stations.setdefault(point, {"point": point, "titles": [], "lines": []})
        station["titles"].append(profile["title"])
        if profile.get("azimuth") is not None:
            saved_arms = profile_arms(profile["points"], profile["situation_borders"])
            marks = profile_marks(
                profile["points"], profile["situation_borders"], profile["sectors"], saved_arms,
                profile["situation"], profile["waterline"], profile["manual_waterline"],
            )
            station["lines"].append([saved_arms, profile["azimuth"], marks])
    original = _parse_point(current)
    result = _MAP(
        key=f"{field_key}_map",
        data={
            "point": original, "angle": angle, "arms": arms, "title": title,
            "length": display(sum(arms), "station").replace(".", ","),
            "marks": profile_marks(points, borders, sectors, arms, situation, waterline, manual_waterline),
            "stations": list(stations.values()),
            "providers": browser_keys(),
        },
        on_point_change=lambda: None,
        on_cancel_change=lambda: None,
    )
    if result.cancel:
        st.rerun()
    if result.point is not None:
        lat, lon, azimuth = result.point
        if (all(map(is_number, (lat, lon, azimuth))) and abs(lat) <= 90 and abs(lon) <= 180
                and 0 <= azimuth < 360):
            coords = current if original == (lat, lon) else f"{lat:.8f}, {lon:.8f}"
            state[f"{field_key}_pending"] = (coords, azimuth)
            st.rerun()
