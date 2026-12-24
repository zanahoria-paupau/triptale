/* TripTale: cliente del servicio de salas (carpeta salas/). Expone window.TripTaleSalas.
   Es el único archivo que habla con ese servicio: para usar otro, basta con cambiar este. */
(function () {
  'use strict';

  const X = window.TripTaleExcel;
  const BASE = (document.querySelector('meta[name="triptale-salas"]')?.content || '').replace(/\/+$/, '');
  const configured = /^https?:\/\//.test(BASE) && !BASE.includes('TU-SUBDOMINIO');

  const MESSAGES = {
    config: 'Las salas aún no están activadas en esta copia de TripTale.',
    offline: 'No hay conexión con el servicio de salas. Revisa tu internet e inténtalo de nuevo.',
    'not-found': 'No hay ninguna sala con ese código. Revisa los números con quien te invitó.',
    closed: 'La sala está cerrada.',
    invalid: 'El viaje no se pudo compartir. Puede ser demasiado grande.',
  };

  function fail(kind, message) {
    return Object.assign(new Error(message || MESSAGES[kind] || MESSAGES.offline), { kind });
  }

  async function call(method, path, { body, token } = {}) {
    if (!configured) throw fail('config');
    let response;
    try {
      response = await fetch(BASE + path, {
        method,
        headers: { ...(body && { 'content-type': 'application/json' }), ...(token && { authorization: `Bearer ${token}` }) },
        body: body && JSON.stringify(body),
        signal: AbortSignal.timeout(15000),
      });
    } catch {
      throw fail('offline');
    }
    if (response.status === 204) return null;
    const data = await response.json().catch(() => ({}));
    if (response.ok) return data;
    if (response.status === 429) {
      const minutes = Math.max(1, Math.ceil((data.retry || 60) / 60));
      throw fail('limit', `Demasiados intentos. Espera ${minutes} ${minutes === 1 ? 'minuto' : 'minutos'} y vuelve a probar.`);
    }
    throw fail({ 400: 'invalid', 401: 'closed', 404: 'not-found' }[response.status] || 'offline');
  }

  // Lo que llega de otra persona no es de fiar: se rehace campo a campo con tipos conocidos
  function cleanTrip(t) {
    const str = (v, max) => (typeof v === 'string' ? v.slice(0, max) : '');
    const num = (v, min, max) => (typeof v === 'number' && v >= min && v <= max ? v : null);
    const id = (v, prefix) => (/^[\w-]{1,40}$/.test(v) ? String(v) : X.uid(prefix));
    const list = (v, max) => (Array.isArray(v) ? v.slice(0, max).filter((x) => x && typeof x === 'object') : []);
    const isDate = (v) => typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v) && !Number.isNaN(Date.parse(v));

    const days = new Map();
    for (const d of list(t?.days, 400)) {
      if (Number.isInteger(d.n) && d.n > 0) days.set(d.n, { n: d.n, date: isDate(d.date) ? d.date : null });
    }
    if (!days.size) throw fail('invalid', 'El viaje recibido no tiene un formato válido.');
    return {
      id: id(t.id, 't'), name: str(t.name, 80) || 'Viaje', example: t.example === true,
      days: [...days.values()].sort((a, b) => a.n - b.n),
      events: list(t.events, 2000).filter((e) => days.has(e.day)).map((e) => ({
        id: id(e.id, 'e'), day: e.day, time: /^([01]\d|2[0-3]):[0-5]\d$/.test(e.time) ? e.time : null,
        title: str(e.title, 140) || 'Actividad', place: str(e.place, 240), category: str(e.category, 30) || 'Otro',
        temp: num(e.temp, -60, 60), notes: str(e.notes, 600),
      })),
      travelers: list(t.travelers, 50).map((p) => ({
        id: id(p.id, 'p'), name: str(p.name, 60) || 'Sin nombre', mode: p.mode === 'accesible' ? 'accesible' : 'estandar',
      })),
    };
  }

  window.TripTaleSalas = {
    create: (trip) => call('POST', '/salas', { body: { trip } }),
    async join(code) {
      const room = await call('POST', '/salas/unirse', { body: { code } });
      return { ...room, trip: cleanTrip(room.trip) };
    },
    // null si no hay cambios
    async pull(room) {
      const data = await call('GET', `/salas?v=${room.version}`, { token: room.token });
      return data && { version: data.version, trip: cleanTrip(data.trip) };
    },
    push: (room, trip) => call('PUT', '/salas', { token: room.token, body: { trip } }),
    close: (room) => call('DELETE', '/salas', { token: room.token }),
  };
})();
