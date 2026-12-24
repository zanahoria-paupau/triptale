/* TripTale: ubicaciones (Nominatim/OpenStreetMap), pronóstico (Open-Meteo) y mapa del día (Leaflet).
   Ninguno pide clave. Expone window.TripTaleLugares. */
(function () {
  'use strict';

  const X = window.TripTaleExcel;
  const PLACES_KEY = 'triptale:lugares2';
  const FORECAST_KEY = 'triptale:clima';
  const FORECAST_DAYS = 16;
  const FRESH_MS = 3 * 3600000;

  const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

  function readCache(key) {
    try { return JSON.parse(localStorage.getItem(key)) || {}; } catch { return {}; }
  }
  function writeCache(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); } catch { /* sin espacio: se vuelve a consultar */ }
  }

  async function fetchJSON(url) {
    const response = await fetch(url, { signal: AbortSignal.timeout(20000) });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    return response.json();
  }

  /* ---------- Direcciones ---------- */

  // Nominatim permite una petición por segundo: todas pasan por la misma fila
  let queue = Promise.resolve();
  function nominatim(params) {
    const url = `https://nominatim.openstreetmap.org/search?${new URLSearchParams({ format: 'jsonv2', 'accept-language': 'es', ...params })}`;
    const result = queue.then(() => fetchJSON(url));
    queue = result.catch(() => {}).then(() => wait(1100));
    return result;
  }

  const split = (address) => address.split(',').map((s) => s.trim()).filter(Boolean);
  const places = readCache(PLACES_KEY);
  const missing = new Set(); // direcciones sin resultado en esta visita
  const running = new Map();

  // Prueba la dirección completa, luego sin el barrio, luego solo con la última parte y al final sin la primera
  async function search(address) {
    const parts = split(address);
    const attempts = [parts, [parts[0], ...parts.slice(2)], [parts[0], parts[parts.length - 1]], parts.slice(1)].map((p) => p.join(', '));
    for (const q of new Set(attempts.filter(Boolean))) {
      const [hit] = await nominatim({ q, limit: 1, addressdetails: 1, extratags: 1 });
      if (!hit) continue;
      const a = hit.address || {};
      // Sin ciudad (parques, puertos, islas) se usa la localidad que escribió la persona, no el condado
      const city = a.city || a.town || a.village || parts[Math.max(0, parts.length - 2)];
      const found = { lat: Number(hit.lat), lon: Number(hit.lon), city: String(city || '').slice(0, 60) };
      // Horario y web, solo si el resultado es el sitio pedido y no otra sucursal o la ciudad entera
      if ((q === attempts[0] || q === attempts[1]) && parts.length > 1 && hit.name) {
        const tags = hit.extratags || {};
        found.name = String(hit.name).slice(0, 120);
        if (tags.opening_hours) found.hours = String(tags.opening_hours).slice(0, 300);
        const website = String(tags.website || tags['contact:website'] || '');
        if (/^https:\/\/[^\s"'<>]+$/.test(website)) found.website = website.slice(0, 300);
      }
      places[address] = found;
      writeCache(PLACES_KEY, places);
      return found;
    }
    missing.add(address);
    return null;
  }

  function locate(address) {
    if (Object.hasOwn(places, address)) return Promise.resolve(places[address]);
    if (missing.has(address)) return Promise.resolve(null);
    if (!running.has(address)) running.set(address, search(address).finally(() => running.delete(address)));
    return running.get(address);
  }

  // Para el clima basta la zona: no se envía la calle y el número
  function area(address) {
    const parts = split(address);
    return (/\d/.test(parts[0]) && parts.length >= 3 ? parts.slice(1) : parts).join(', ');
  }

  // El lugar que mejor representa cada día. Sin lugar propio, vale el del día anterior
  function dayAreas(trip) {
    const areas = {};
    let previous = null;
    for (const { n } of trip.days) {
      const events = trip.events.filter((e) => e.day === n && e.place);
      const best = events.find((e) => !['Transporte', 'Alojamiento'].includes(e.category))
        || events.find((e) => e.category === 'Alojamiento') || events[events.length - 1];
      areas[n] = best ? { query: area(best.place), own: true } : previous && { query: previous, own: false };
      previous = areas[n]?.query || null;
    }
    return areas;
  }

  // Nombre de la zona de un día, si ya se conoce
  function cityOf(trip, day) {
    const zone = dayAreas(trip)[day];
    return zone?.own && Object.hasOwn(places, zone.query) ? places[zone.query].city : '';
  }

  /* ---------- Pronóstico ---------- */

  let forecast = readCache(FORECAST_KEY);
  const signature = (trip) => JSON.stringify([trip.days, dayAreas(trip)]);
  const inRange = (date) => {
    const today = X.toLocalISO(new Date());
    return Boolean(date) && date >= today && date <= X.addDays(today, FORECAST_DAYS - 1);
  };

  const forecastOf = (trip, day) => (forecast.sig === signature(trip) ? forecast.days?.[day] || null : null);
  const needsForecast = (trip) => trip.days.some((d) => inRange(d.date))
    && !(forecast.sig === signature(trip) && Date.now() - forecast.at < FRESH_MS);

  async function loadForecast(trip) {
    const sig = signature(trip);
    const areas = dayAreas(trip);
    const spots = new Map();
    for (const d of trip.days) {
      const query = areas[d.n]?.query;
      // También se ubican los días sin pronóstico, para saber en qué ciudad se está
      const spot = query && await locate(query);
      if (!spot || !inRange(d.date)) continue;
      const key = `${spot.lat.toFixed(2)},${spot.lon.toFixed(2)}`;
      if (!spots.has(key)) spots.set(key, { spot, days: [] });
      spots.get(key).days.push(d);
    }
    const days = {};
    if (spots.size) {
      const list = [...spots.keys()].map((k) => k.split(','));
      const data = await fetchJSON(`https://api.open-meteo.com/v1/forecast?${new URLSearchParams({
        latitude: list.map(([lat]) => lat).join(','),
        longitude: list.map(([, lon]) => lon).join(','),
        daily: 'weather_code,temperature_2m_max,temperature_2m_min,precipitation_probability_max,uv_index_max,wind_speed_10m_max',
        forecast_days: FORECAST_DAYS,
        timezone: 'auto',
      })}`);
      const results = [data].flat();
      [...spots.values()].forEach(({ spot, days: list2 }, i) => {
        const daily = results[i]?.daily;
        for (const d of list2) {
          const at = daily?.time?.indexOf(d.date) ?? -1;
          if (at < 0 || typeof daily.temperature_2m_max[at] !== 'number' || typeof daily.temperature_2m_min[at] !== 'number') continue;
          days[d.n] = {
            city: spot.city, code: daily.weather_code[at],
            max: Math.round(daily.temperature_2m_max[at]), min: Math.round(daily.temperature_2m_min[at]),
            rain: daily.precipitation_probability_max[at], uv: daily.uv_index_max[at], wind: daily.wind_speed_10m_max[at],
          };
        }
      });
    }
    forecast = { sig, at: Date.now(), days };
    writeCache(FORECAST_KEY, forecast);
  }

  /* ---------- Restaurantes y lugares cercanos ---------- */

  const KINDS = { restaurant: 'Restaurante', cafe: 'Café', museum: 'Museo', gallery: 'Galería', viewpoint: 'Mirador', attraction: 'Atracción' };

  function metersBetween(a, b) {
    const rad = Math.PI / 180;
    const x = (b.lon - a.lon) * rad * Math.cos(((a.lat + b.lat) / 2) * rad);
    const y = (b.lat - a.lat) * rad;
    return Math.round(Math.hypot(x, y) * 6371000);
  }

  async function around(center, q, kind, radius) {
    const dLat = radius / 111000;
    const dLon = dLat / Math.max(0.1, Math.cos(center.lat * Math.PI / 180));
    const viewbox = [center.lon - dLon, center.lat + dLat, center.lon + dLon, center.lat - dLat].join(',');
    const hits = await nominatim({ q, viewbox, bounded: 1, limit: 40 });
    return hits.filter((h) => h.name).map((h) => ({
      kind,
      name: String(h.name).slice(0, 120),
      place: String(h.display_name).slice(0, 240),
      detail: KINDS[h.type] || 'Lugar',
      meters: metersBetween(center, { lat: Number(h.lat), lon: Number(h.lon) }),
    }));
  }

  async function nearby(address) {
    const center = await locate(address);
    if (!center) throw new Error('not-found');
    const seen = new Set();
    const nearest = (list) => list.sort((a, b) => a.meters - b.meters)
      .filter((p) => !seen.has(p.name) && seen.add(p.name)).slice(0, 6);
    // En zonas de casas o parques hay poco a pie: si no aparece nada, se amplía el radio
    let food = await around(center, 'restaurant', 'food', 900);
    if (!food.length) food = await around(center, 'restaurant', 'food', 5000);
    let sights = await around(center, 'attraction', 'place', 2000);
    if (!sights.length) sights = await around(center, 'attraction', 'place', 8000);
    const items = [...nearest(food), ...nearest([...sights, ...await around(center, 'museum', 'place', 4000)])];
    if (!items.length) throw new Error('empty');
    return items;
  }

  /* ---------- Mapa ---------- */

  const mapBox = document.createElement('div');
  mapBox.className = 'map-canvas';
  let map;
  let markers;

  // El mismo mapa se reutiliza: solo cambia de sitio y de marcadores
  function showMap(slot, stops) {
    if (!window.L) return false;
    slot.append(mapBox);
    if (!map) {
      map = L.map(mapBox, { scrollWheelZoom: false });
      map.attributionControl.setPrefix(false);
      L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png', {
        maxZoom: 19,
        attribution: '© <a href="https://www.openstreetmap.org/copyright" target="_blank" rel="noopener noreferrer">OpenStreetMap</a>',
      }).addTo(map);
      markers = L.layerGroup().addTo(map);
    }
    map.invalidateSize();
    markers.clearLayers();
    for (const stop of stops) {
      const label = document.createElement('span'); // como nodo: el texto nunca se interpreta como HTML
      label.textContent = stop.title;
      L.marker([stop.lat, stop.lon], {
        title: stop.title, alt: stop.title,
        icon: L.divIcon({ className: 'map-pin', html: String(stop.number), iconSize: [30, 30] }),
      }).bindPopup(label).addTo(markers);
    }
    map.fitBounds(L.latLngBounds(stops.map((s) => [s.lat, s.lon])), { padding: [40, 40], maxZoom: 14, animate: false });
    return true;
  }

  function clearCache() {
    for (const key of Object.keys(places)) delete places[key];
    forecast = {};
    try { localStorage.removeItem(PLACES_KEY); localStorage.removeItem(FORECAST_KEY); } catch { /* bloqueado */ }
  }

  window.TripTaleLugares = { locate, cityOf, forecastOf, needsForecast, loadForecast, inRange, nearby, showMap, clearCache };
})();
