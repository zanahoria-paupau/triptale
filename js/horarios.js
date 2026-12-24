/* TripTale: horarios de apertura por fecha. Parques temáticos: ThemeParks.wiki. Resto: OpenStreetMap.
   Si el dato no existe o no se entiende, devuelve null: nunca se inventa un horario.
   Expone window.TripTaleHorarios. */
(function () {
  'use strict';

  const X = window.TripTaleExcel;
  const API = 'https://api.themeparks.wiki/v1';
  const CACHE_KEY = 'triptale:parques';
  const DAY = 86400000;
  const DAYS = ['Su', 'Mo', 'Tu', 'We', 'Th', 'Fr', 'Sa'];

  /* ---------- Formato opening_hours de OpenStreetMap (los casos habituales) ---------- */

  function dayMatches(spec, weekday) {
    return spec.split(',').some((part) => {
      const [from, to = from] = part.split('-').map((d) => DAYS.indexOf(d));
      return from <= to ? weekday >= from && weekday <= to : weekday >= from || weekday <= to;
    });
  }

  const clock = (t) => {
    const [h, m] = t.split(':').map(Number);
    return `${String(h % 24).padStart(2, '0')}:${String(m).padStart(2, '0')}`;
  };

  // Devuelve { closed } o { open, close, all }, o null si hay algo que no se reconoce
  function parseOSM(text, date) {
    if (!text) return null;
    const weekday = new Date(`${date}T00:00:00Z`).getUTCDay();
    const dayName = '(?:Mo|Tu|We|Th|Fr|Sa|Su)';
    const daySpec = `${dayName}(?:-${dayName})?(?:,\\s*${dayName}(?:-${dayName})?)*`;
    const times = '\\d{1,2}:\\d{2}\\s*-\\s*\\d{1,2}:\\d{2}(?:\\s*,\\s*\\d{1,2}:\\d{2}\\s*-\\s*\\d{1,2}:\\d{2})*';
    const rule = new RegExp(`^(?:(${daySpec})(?:,\\s*PH)?\\s*:?\\s+)?(${times}|24/7|off|closed)$`);
    // "Mo-Th 11:00-22:00, Fr 11:00-23:00" separa reglas con coma
    const rules = text.replace(new RegExp(`(\\d)\\s*,\\s*(?=${dayName}|PH)`, 'g'), '$1;').split(';').map((r) => r.trim()).filter(Boolean);
    let result = null;
    for (const r of rules) {
      if (/^(PH|SH)\b/.test(r)) continue; // festivos: se avisa aparte
      const m = r.match(rule);
      if (!m) return null;
      if (m[1] && !dayMatches(m[1].replace(/\s/g, ''), weekday)) continue;
      if (/off|closed/.test(m[2])) result = { closed: true };
      else if (m[2] === '24/7') result = { all: true };
      else {
        const spans = m[2].split(',').map((s) => s.trim().split(/\s*-\s*/).map(clock));
        result = { open: spans[0][0], close: spans[spans.length - 1][1], all: spans.length === 1 && spans[0][0] === '00:00' && spans[0][1] === '00:00' };
      }
    }
    return result || { closed: true };
  }

  /* ---------- Parques temáticos ---------- */

  function readCache() {
    try { return JSON.parse(localStorage.getItem(CACHE_KEY)) || {}; } catch { return {}; }
  }
  let cache = readCache();
  const store = () => { try { localStorage.setItem(CACHE_KEY, JSON.stringify(cache)); } catch { /* sin espacio */ } };

  async function get(path) {
    const response = await fetch(API + path, { signal: AbortSignal.timeout(15000) });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    return response.json();
  }

  const running = new Map();
  function once(key, work) {
    if (!running.has(key)) running.set(key, work().finally(() => running.delete(key)));
    return running.get(key);
  }

  const simple = (name) => X.normalize(name).replace(/\b(theme|water|park|parks|disney s|disneys|disney|at walt world resort)\b/g, ' ').replace(/\s+/g, ' ').trim();

  async function parkList() {
    if (cache.parks && Date.now() - cache.parksAt < 14 * DAY) return cache.parks;
    return once('parks', async () => {
      const data = await get('/destinations');
      cache.parks = (data.destinations || []).flatMap((d) => (d.parks || []).map((p) => [String(p.id), String(p.name), String(d.name)]));
      cache.parksAt = Date.now();
      store();
      return cache.parks;
    });
  }

  // Solo se pregunta por actividades que parecen un parque
  const LOOKS_LIKE_PARK = /disney|kingdom|epcot|universal|seaworld|legoland|six flags|busch gardens|port ?aventura|europa park|\bpark\b|parque de atracciones|parque tematico|animal kingdom|epic universe|islands of adventure|volcano bay/;

  function matchPark(parks, about) {
    const words = ` ${simple(about)} `;
    const found = parks.map(([id, name, group]) => ({ id, name, key: simple(name), group: X.normalize(group) }))
      .filter((p) => p.key.length >= 4 && words.includes(` ${p.key} `))
      .sort((a, b) => b.key.length - a.key.length);
    const best = found.filter((p) => p.key === found[0].key);
    if (best.length < 2) return best[0] || null;
    // Mismo nombre en varios países (Disneyland): solo vale si el texto aclara cuál es
    const text = X.normalize(about);
    const clear = best.filter((p) => p.group.split(' ').some((w) => w.length > 4 && !/disney|resort|universal/.test(w) && text.includes(w)));
    return clear.length === 1 ? clear[0] : null;
  }

  async function parkHours(about, date) {
    if (!LOOKS_LIKE_PARK.test(X.normalize(about))) return null;
    const park = matchPark(await parkList(), about);
    if (!park) return null;
    const key = `${park.id}:${date.slice(0, 7)}`;
    cache.months ||= {};
    if (!cache.months[key] || Date.now() - cache.months[key].at > DAY) {
      await once(key, async () => {
        const data = await get(`/entity/${encodeURIComponent(park.id)}/schedule/${date.slice(0, 4)}/${date.slice(5, 7)}`);
        const days = {};
        for (const s of data.schedule || []) {
          // Las horas llegan con la zona del parque: se leen tal cual, sin convertirlas
          const [open, close] = [s.openingTime, s.closingTime].map((t) => String(t || '').match(/T(\d{2}:\d{2})/)?.[1]);
          if (s.type === 'OPERATING' && open && close) days[s.date] = [open, close];
        }
        cache.months[key] = { at: Date.now(), days };
        store();
      });
    }
    const found = cache.months[key].days[date];
    const from = { name: park.name, source: 'ThemeParks.wiki', url: 'https://themeparks.wiki/' };
    return found ? { open: found[0], close: found[1], ...from } : { unpublished: true, ...from };
  }

  // Resultado: horario, { unpublished } si el parque aún no lo anuncia, o { unknown } con la web oficial si se conoce
  async function hoursFor(event, date, spot) {
    const park = await parkHours(`${event.title} ${event.place}`, date).catch(() => null);
    if (park?.unpublished) return { ...park, website: spot?.website || '' };
    if (park) return park;
    const osm = spot?.hours ? parseOSM(spot.hours, date) : null;
    if (osm) return { ...osm, name: spot.name, source: 'OpenStreetMap', url: 'https://www.openstreetmap.org/copyright', holiday: /-(12-(24|25|31)|01-01)$/.test(date) };
    return { unknown: true, website: spot?.website || '' };
  }

  function clearCache() {
    cache = {};
    try { localStorage.removeItem(CACHE_KEY); } catch { /* bloqueado */ }
  }

  window.TripTaleHorarios = { hoursFor, parseOSM, clearCache };
})();
