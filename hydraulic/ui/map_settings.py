"""Личные настройки карты остаются в браузере, вне данных проекта."""

import os

import streamlit as st

from hydraulic.ui import notifications as notify


LAYER_OPTIONS = """
<option value="street">OpenStreetMap</option>
<option value="topographic">OpenTopoMap</option>
<option value="satellite">Esri World Imagery</option>
<option value="yandex">Яндекс Карты · Спутник</option>
<option value="google">Google Maps · Satellite</option>
"""


def browser_keys():
    return {
        "yandex": os.getenv("HYDRAULIC_YANDEX_MAPS_KEY", "").strip(),
        "google": os.getenv("HYDRAULIC_GOOGLE_MAPS_KEY", "").strip(),
    }


MAP_PREFERENCES_JS = r"""
const layerPreference = "hydraulic.profile.basemap";
const settingsKey = "hydraulic.map.settings.v1";
function readPreferences() {
  try {
    const saved = JSON.parse(localStorage.getItem(settingsKey));
    if (saved && typeof saved === "object") return saved;
  } catch {}
  return {};
}
function providerKeys(local, defaults) {
  return {
    google: local.google || defaults.google,
    yandex: local.yandex || defaults.yandex,
  };
}
const imagery = {
  street: "https://tile.openstreetmap.org/{z}/{x}/{y}.png",
  topographic: "https://tile.opentopomap.org/{z}/{x}/{y}.png",
  satellite: "https://services.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
};
"""


_MAP_SETTINGS = st.components.v2.component(
    "hydraulic_map_settings",
    html="""
<form>
  <div class="bar"><span class="status" role="status"></span>
    <button type="submit" disabled>Сохранить настройки</button>
  </div>
  <label>Подложка по умолчанию<select name="layer">
    <option value="last">Последняя выбранная на карте</option>
    """ + LAYER_OPTIONS + """
  </select></label>
  <div class="keys">
    <label>API-ключ Яндекс Карт<input type="password" name="yandex" autocomplete="off"></label>
    <label>API-ключ Google Maps<input type="password" name="google" autocomplete="off"></label>
  </div>
  <details>
    <summary>Как получить ключ Яндекс Карт</summary>
    <ol>
      <li>Войдите в <a href="https://developer.tech.yandex.ru/" target="_blank" rel="noopener noreferrer">Кабинет разработчика Яндекса</a> с Яндекс ID.</li>
      <li>Нажмите «Подключить API», выберите JavaScript API Яндекс Карт, проверьте условия тарифа и заполните заявку.</li>
      <li>Откройте настройки выданного ключа. В поле «Ограничение по HTTP Referer» укажите домен приложения <code class="map-domain"></code> и сохраните изменения.</li>
      <li>Скопируйте ключ в поле «API-ключ Яндекс Карт». Активация может занять до 15 минут.</li>
    </ol>
  </details>
  <details>
    <summary>Как получить ключ Google Maps</summary>
    <ol>
      <li>Войдите в <a href="https://console.cloud.google.com/" target="_blank" rel="noopener noreferrer">Google Cloud Console</a>. Создайте или выберите проект и подключите платёжный аккаунт. Запросы могут быть платными.</li>
      <li>В разделе APIs &amp; Services → Library откройте <a href="https://console.cloud.google.com/apis/library/maps-backend.googleapis.com" target="_blank" rel="noopener noreferrer">Maps JavaScript API</a> и нажмите Enable.</li>
      <li>В разделе <a href="https://console.cloud.google.com/apis/credentials" target="_blank" rel="noopener noreferrer">Credentials</a> выберите Create credentials → API key.</li>
      <li>В настройках ключа выберите Websites и добавьте адрес <code class="map-origin"></code>. В API restrictions выберите Restrict key, оставьте только Maps JavaScript API и нажмите Save.</li>
      <li>Скопируйте ключ в поле «API-ключ Google Maps».</li>
    </ol>
  </details>
  <p>Нажмите «Проверить подключение», затем «Сохранить настройки». Для OpenStreetMap, OpenTopoMap и Esri World Imagery ключи не нужны.</p>
  <p>Используйте браузерные ключи с ограничением по адресу приложения. Они хранятся в этом браузере в открытом виде. Чтобы удалить ключ, очистите поле и сохраните настройки.</p>
  <button type="button" class="check">Проверить подключение</button>
  <div class="results" role="status"></div>
</form>
""",
    css=notify.COMPONENT_CSS + """
form { font: 14px/1.45 var(--st-font, system-ui), sans-serif; color: var(--st-text-color); }
.bar, .keys { display: flex; flex-wrap: wrap; gap: 12px; }
.bar { justify-content: flex-end; align-items: center; margin-bottom: 12px; }
.keys label { flex: 1 1 240px; }
label { display: grid; gap: 6px; }
input, select, button { box-sizing: border-box; font: inherit; color: inherit; min-height: 40px;
  padding: 6px 12px; border: 1px solid var(--st-border-color, #cbd5e1); border-radius: 8px;
  background: var(--st-background-color, white); }
input, select { width: 100%; background: var(--st-secondary-background-color, #f8fafc); }
button { cursor: pointer; }
button[type=submit] { background: var(--st-primary-color, #2563eb); color: white; border: none; }
button:disabled { opacity: .55; cursor: default; }
p, .status { font-size: 13px; color: var(--st-gray-text-color, #64748b); }
p { margin: 6px 0 16px; }
details { border-bottom: 1px solid var(--st-border-color, #e2e8f0); }
details:first-of-type { margin-top: 16px; }
summary { cursor: pointer; font-weight: 600; padding: 10px 0; }
ol { padding-left: 1.5rem; margin: 0 0 12px; }
li { margin-bottom: 6px; }
a { color: var(--st-primary-color, #2563eb); }
code { overflow-wrap: anywhere; }
.results { margin-top: 10px; white-space: pre-line; }
""",
    js=MAP_PREFERENCES_JS + r"""
// Изолированная проверка не подменяет SDK открытой карты и не использует координаты проекта.
function probe(provider, key, host) {
  return new Promise(resolve => {
    const frame = document.createElement("iframe");
    frame.style.cssText = "position:absolute;width:256px;height:256px;visibility:hidden;pointer-events:none";
    frame.title = "Проверка подключения";
    const timer = setTimeout(() => finish(false), 20000);
    function finish(ok) {
      clearTimeout(timer);
      window.removeEventListener("message", receive);
      frame.remove();
      resolve(ok);
    }
    function receive(event) {
      if (event.source === frame.contentWindow && typeof event.data?.connected === "boolean") {
        finish(event.data.connected);
      }
    }
    window.addEventListener("message", receive);
    const google = provider === "google";
    const url = google ? "https://maps.googleapis.com/maps/api/js?callback=start&key="
                       : "https://api-maps.yandex.ru/2.1/?lang=ru_RU&onload=start&apikey=";
    frame.srcdoc = `<div id="map" style="height:240px"></div><script>
      function done(connected) { parent.postMessage({connected}, "*"); }
      window.gm_authFailure = () => done(false);
      window.onerror = () => done(false);
      function start() {
        if (${google}) {
          const map = new window.google.maps.Map(document.getElementById("map"), {
            center:{lat:55.75,lng:37.62}, zoom:8, mapTypeId:"satellite"
          });
          map.addListener("tilesloaded", () => done(true));
        } else {
          const map = new ymaps.Map("map", {center:[55.75,37.62], zoom:8, type:"yandex#satellite", controls:[]});
          map.layers.get(0).events.add("tileloadchange", event => {
            if (event.get("readyTileNumber") > 0) done(true);
          });
        }
      }
    </script><script onerror="done(false)" src="${url + encodeURIComponent(key)}"></script>`;
    host.appendChild(frame);
  });
}

function testImage(url) {
  return new Promise(resolve => {
    const image = new Image();
    const timer = setTimeout(() => resolve(false), 20000);
    image.onload = image.onerror = () => { clearTimeout(timer); resolve(image.naturalWidth > 0); };
    image.src = url.replace("{z}",3).replace("{x}",4).replace("{y}",2);
  });
}

export default function ({parentElement, data}) {
  const form = parentElement.querySelector("form");
  form.querySelector(".map-domain").textContent = location.hostname;
  form.querySelector(".map-origin").textContent = location.origin + "/*";
  const {layer, google, yandex} = form.elements;
  const status = form.querySelector(".status"), save = form.querySelector("[type=submit]");
  const check = form.querySelector(".check"), results = form.querySelector(".results");
  const saved = readPreferences();
  layer.value = saved.layer || "last";
  if (!layer.value) layer.value = "street";
  for (const field of [google, yandex]) {
    field.value = saved[field.name] || "";
    field.placeholder = data.providers[field.name] ? "Настроен на сервере" : "Не задан";
  }
  const values = () => ({layer:layer.value, google:google.value.trim(), yandex:yandex.value.trim()});
  let initial = JSON.stringify(values());
  form.oninput = () => {
    results.textContent = "";
    save.disabled = initial === JSON.stringify(values());
    delete status.dataset.notice;
    status.textContent = save.disabled ? "" : "Есть изменения";
  };
  form.onsubmit = event => {
    event.preventDefault();
    const next = values(), keys = providerKeys(next, data.providers);
    if (Object.hasOwn(keys, next.layer) && !keys[next.layer]) {
      status.dataset.notice = "error";
      status.textContent = "Введите ключ выбранной подложки или выберите другую.";
      return;
    }
    try {
      const previous = JSON.parse(initial);
      localStorage.setItem(settingsKey, JSON.stringify(next));
      initial = JSON.stringify(next);
      save.disabled = true;
      delete status.dataset.notice;
      status.textContent = previous.google !== next.google || previous.yandex !== next.yandex
        ? "Сохранено в браузере. Если карта уже открывалась с прежним ключом, обновите страницу."
        : "Сохранено в браузере";
    } catch {
      status.dataset.notice = "error";
      status.textContent = "Не удалось сохранить настройки в браузере. Разрешите локальное хранилище.";
    }
  };
  check.onclick = async () => {
    const current = values(), keys = providerKeys(current, data.providers);
    let name = current.layer;
    if (name === "last") {
      try { name = localStorage.getItem(layerPreference); } catch {}
      if (!Object.hasOwn(keys,name) && !Object.hasOwn(imagery,name)) name = "street";
    }
    const names = new Set([name, ...Object.keys(keys).filter(k => keys[k])]);
    check.disabled = true;
    results.dataset.notice = "busy";
    results.textContent = "Проверяется подключение…";
    let failed = false;
    const lines = await Promise.all([...names].map(async id => {
      const title = [...layer.options].find(option => option.value === id).textContent;
      if (Object.hasOwn(keys,id) && !keys[id]) { failed = true; return title + " — ключ не задан"; }
      const ok = await (keys[id] ? probe(id, keys[id], form) : testImage(imagery[id])).catch(() => false);
      if (!ok) failed = true;
      return title + (ok ? " — снимок загружен" : " — не удалось загрузить карту. Проверьте сеть и настройки доступа.");
    }));
    if (JSON.stringify(current) === JSON.stringify(values())) {
      results.dataset.notice = failed ? "error" : "success";
      results.textContent = lines.join("\n");
    }
    check.disabled = false;
  };
  return () => { form.oninput = form.onsubmit = check.onclick = null; };
}
""",
)


def render_map_settings():
    st.caption("Настройки карты действуют для всех проектов в этом браузере. В файл проекта ключи не попадают.")
    _MAP_SETTINGS(key="personal_map_settings", data={"providers": browser_keys()})
