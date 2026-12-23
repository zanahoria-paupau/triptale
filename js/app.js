/* TripTale: estado, perfiles, modos de interfaz y pantallas del viaje. */
(function () {
  'use strict';

  const X = window.TripTaleExcel;
  const Salas = window.TripTaleSalas;
  const POLL_MS = 30000;
  const STORAGE_KEY = 'triptale:v1';
  const SENIOR_AGE = 60;
  const $ = (sel, root = document) => root.querySelector(sel);

  /* ---------- Plantillas HTML seguras: todo valor se escapa salvo lo creado con html`` ---------- */

  class Markup { constructor(s) { this.s = s; } toString() { return this.s; } }
  const ENTITIES = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };
  const escape = (v) => {
    if (v == null || v === false) return '';
    if (Array.isArray(v)) return v.map(escape).join('');
    return v instanceof Markup ? v.s : String(v).replace(/[&<>"']/g, (c) => ENTITIES[c]);
  };
  const html = (parts, ...values) => new Markup(parts.reduce((out, p, i) => out + escape(values[i - 1]) + p));
  const icon = (name) => html`<i data-lucide="${name}" aria-hidden="true"></i>`;

  /* ---------- Estado ---------- */

  const emptyState = () => ({ trip: null, profileId: null, day: 1, panel: 'hoy', modes: {}, done: {}, nearby: null, room: null });
  let state = load();
  let search = { status: 'idle', message: '' }; // búsqueda de lugares, no se guarda
  let undo = null;
  let editingId = null;
  let screen = 'home'; // 'home' o 'create', solo sin viaje abierto
  let roomBusy = false;
  let onConfirm = null;

  function load() {
    try {
      const saved = JSON.parse(localStorage.getItem(STORAGE_KEY));
      const t = saved?.trip;
      if (t && [t.days, t.events, t.travelers].every(Array.isArray) && t.days.length) return { ...emptyState(), ...saved };
    } catch { /* datos dañados o almacenamiento bloqueado: se empieza de cero */ }
    return emptyState();
  }

  function save() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch {
      toast('No se pudo guardar en este navegador. Los cambios se perderán al cerrar.');
    }
  }

  function commit() {
    save();
    render();
  }

  // Cambios en el viaje mismo: además se envían a la sala
  function commitTrip() {
    if (state.room?.role === 'host') {
      state.room.pending = true;
      schedulePush();
    }
    commit();
  }

  /* ---------- Consultas ---------- */

  const canEdit = () => state.room?.role !== 'guest'; // quien se une con código solo consulta
  const today = () => X.toLocalISO(new Date());
  const profile = () => state.trip.travelers.find((p) => p.id === state.profileId) || null;
  const autoMode = (p) => (p && p.age !== null && p.age >= SENIOR_AGE ? 'accesible' : 'estandar');
  const modeKey = () => state.profileId || 'grupo';
  const mode = () => (state.trip ? state.modes[modeKey()] || autoMode(profile()) : 'estandar');
  const doneMap = () => state.done[modeKey()] || {};
  const dayInfo = (n) => state.trip.days.find((d) => d.n === n);

  const eventsOf = (day) => state.trip.events.filter((e) => e.day === day)
    .sort((a, b) => (a.time || '99').localeCompare(b.time || '99'));

  // Último alojamiento registrado hasta ese día (ignora las salidas)
  function lodgingFor(day) {
    const stays = state.trip.events
      .filter((e) => e.category === 'Alojamiento' && !/check ?out|salida/.test(X.normalize(e.title)))
      .sort((a, b) => a.day - b.day || (a.time || '').localeCompare(b.time || ''));
    return stays.filter((e) => e.day <= day).pop() || stays[0] || null;
  }

  function weatherFor(day) {
    const events = eventsOf(day);
    const temps = events.map((e) => e.temp).filter((t) => t !== null);
    const rain = events.some((e) => /lluvi|llov|chubasc|tormenta/.test(X.normalize(e.notes)));
    if (!temps.length) return { rain, min: null, max: null };
    const min = Math.min(...temps);
    const max = Math.max(...temps);
    const label = max >= 28 ? 'Caluroso' : max >= 20 ? 'Templado' : max >= 12 ? 'Fresco' : 'Frío';
    return { min, max, rain, label, icon: rain ? 'cloud-rain' : max >= 20 ? 'sun' : max >= 12 ? 'cloud-sun' : 'snowflake' };
  }

  function clothesFor(day) {
    const { min, max, rain } = weatherFor(day);
    const tips = [];
    if (max !== null) {
      if (max >= 28) tips.push(['shirt', 'Ropa ligera y transpirable'], ['sun', 'Gorra, protector solar y agua']);
      else if (max >= 20) tips.push(['shirt', 'Manga corta o camisa ligera']);
      else if (max >= 12) tips.push(['shirt', 'Manga larga y pantalón largo']);
      else tips.push(['snowflake', 'Abrigo, bufanda y calzado cerrado']);
      if (min < 12 && max >= 12) tips.push(['layers', 'Chaqueta para las horas frías']);
      else if (max >= 12 && (max - min >= 7 || max < 20)) tips.push(['layers', 'Suéter o chaqueta ligera']);
    }
    if (rain) tips.push(['umbrella', 'Paraguas o impermeable']);
    if (eventsOf(day).some((e) => ['Turismo', 'Naturaleza'].includes(e.category))) tips.push(['footprints', 'Zapatos cómodos para caminar']);
    return tips;
  }

  function initialDay(trip) {
    return (trip.days.find((d) => d.date === today()) || trip.days[0]).n;
  }

  // Próxima actividad con hora, solo si el día mostrado es hoy
  function nextEventId(day) {
    if (dayInfo(day)?.date !== today()) return null;
    const now = new Date().toTimeString().slice(0, 5);
    return eventsOf(day).find((e) => e.time && e.time >= now && !doneMap()[e.id])?.id || null;
  }

  /* ---------- Formato ---------- */

  const formatDate = (iso, options) => new Intl.DateTimeFormat('es', { timeZone: 'UTC', ...options }).format(new Date(`${iso}T00:00:00Z`));
  const shortDate = (iso) => (iso ? formatDate(iso, { weekday: 'short', day: 'numeric', month: 'short' }) : 'Sin fecha');
  const longDate = (iso) => (iso ? formatDate(iso, { weekday: 'long', day: 'numeric', month: 'long' }) : '');
  const tempRange = (w) => (w.min === w.max ? `${w.max}°C` : `${w.min}° a ${w.max}°C`);
  const mapsURL = (q) => `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(q)}`;
  const CATEGORY_ICONS = {
    Turismo: 'landmark', Comida: 'utensils', Transporte: 'bus', Alojamiento: 'bed-double',
    Naturaleza: 'trees', Ocio: 'ticket', Compras: 'shopping-bag',
  };
  const categoryIcon = (c) => CATEGORY_ICONS[c] || 'map-pin';

  const mapsLink = (query, label, cls = 'btn btn-outline') =>
    html`<a class="${cls}" href="${mapsURL(query)}" target="_blank" rel="noopener noreferrer">${icon('map')} ${label}</a>`;

  /* ---------- Pantallas ---------- */

  function render() {
    // Conserva el foco del teclado al repintar
    const focusKey = document.activeElement?.dataset?.key;
    const hasTrip = Boolean(state.trip);
    if (hasTrip && state.day !== 'all' && !dayInfo(state.day)) state.day = initialDay(state.trip);
    const current = mode();
    if (current === 'accesible' && state.day === 'all') state.day = initialDay(state.trip);

    document.documentElement.dataset.mode = current;
    $('#home').hidden = hasTrip || screen !== 'home';
    $('#landing').hidden = hasTrip || screen !== 'create';
    $('#dashboard').hidden = !hasTrip;
    $('#header-controls').hidden = !hasTrip;
    if (hasTrip) {
      $('#header-controls').innerHTML = headerView(current);
      $('#dashboard').innerHTML = current === 'accesible' ? accessibleView() : standardView();
    }
    drawIcons();
    if (focusKey) document.querySelector(`[data-key="${CSS.escape(focusKey)}"]`)?.focus({ preventScroll: true });
  }

  const drawIcons = () => window.lucide?.createIcons();

  function headerView(current) {
    const overridden = Boolean(state.modes[modeKey()]);
    const option = (id, label) => html`<option value="${id}" ${id === (state.profileId || '') ? new Markup('selected') : ''}>${label}</option>`;
    const toggle = (id, label) => html`<button type="button" data-action="set-mode" data-value="${id}" data-key="mode-${id}" aria-pressed="${String(current === id)}">${label}</button>`;
    return html`
      <label class="profile-select"><span>Viendo como:</span>
        <select data-change="profile" data-key="profile">
          ${option('', 'Todo el grupo')}
          ${state.trip.travelers.map((p) => option(p.id, p.age === null ? p.name : `${p.name}, ${p.age} años`))}
          ${canEdit() && html`<option value="+">Añadir persona…</option>`}
        </select>
      </label>
      <div class="mode-toggle" role="group" aria-label="Modo de la interfaz">
        ${toggle('estandar', 'Estándar')}${toggle('accesible', 'Accesible')}
      </div>
      ${overridden && html`<button type="button" class="auto-link" data-action="auto-mode" data-key="auto-mode">Volver a automático</button>`}`;
  }

  const tripFooter = () => html`
    <footer class="trip-footer">
      <button type="button" class="link-btn" data-action="reset">${icon('rotate-ccw')} ${canEdit() ? 'Subir otro viaje / Reiniciar' : 'Salir de este viaje'}</button>
    </footer>`;

  /* --- Modo Estándar --- */

  function standardView() {
    const all = state.day === 'all';
    const { trip } = state;
    const dates = trip.days.map((d) => d.date).filter(Boolean);
    const sideDay = all ? initialDay(trip) : state.day;
    return html`
      <div class="shell pt-6 pb-4 flex flex-wrap items-end justify-between gap-x-6 gap-y-3">
        <div class="min-w-0">
          <h1 class="trip-title">${trip.name}</h1>
          ${dates.length > 0 && html`<p class="data trip-dates">${shortDate(dates[0])} – ${shortDate(dates[dates.length - 1])}</p>`}
        </div>
        ${canEdit() && html`<button type="button" class="btn btn-navy" data-action="add-event" data-key="add-event">${icon('plus')} Añadir evento</button>`}
      </div>
      <div class="shell pb-4">${roomStrip()}</div>
      <nav class="day-nav" aria-label="Días del viaje"><div class="shell day-strip">
        ${trip.days.map((d) => dayChip(d))}
        <button type="button" class="day-chip" data-action="set-day" data-value="all" data-key="day-all" aria-pressed="${String(all)}">
          <strong>Todo</strong><span>${trip.events.length} planes</span></button>
      </div></nav>
      <div class="shell dash-grid">
        <div class="min-w-0">
          ${all ? trip.days.map((d) => dayBlock(d)) : dayBlock(dayInfo(state.day))}
          ${!all && nearbyView(state.day)}
        </div>
        <aside class="side" aria-label="Alojamiento y clima">
          ${lodgingCard(sideDay)}
          ${weatherCard(sideDay)}
        </aside>
      </div>
      ${tripFooter()}
      ${lodgingBar(sideDay)}`;
  }

  function dayChip(d) {
    const w = weatherFor(d.n);
    return html`<button type="button" class="day-chip" data-action="set-day" data-value="${d.n}" data-key="day-${d.n}" aria-pressed="${String(state.day === d.n)}">
      <strong>${d.date === today() ? 'Hoy' : `Día ${d.n}`}</strong>
      <span class="data">${d.date ? shortDate(d.date) : ''}${w.max !== null ? html` <b>${w.max}°</b>` : ''}</span></button>`;
  }

  function dayBlock(d) {
    const events = eventsOf(d.n);
    const done = events.filter((e) => doneMap()[e.id]).length;
    return html`
      <section class="mb-8">
        <div class="section-head">
          <h2>Día ${d.n}${d.date && html`<span class="day-date">${longDate(d.date)}</span>`}</h2>
          ${events.length > 0 && html`<span class="data count">${done}/${events.length} hechos</span>`}
        </div>
        ${events.length ? html`<ol class="route">${events.map((e) => eventRow(e, nextEventId(d.n)))}</ol>` : emptyDay(d.n)}
      </section>`;
  }

  const emptyDay = (day) => html`
    <div class="empty"><p>Este día no tiene planes todavía.</p>
      ${canEdit() && html`<button type="button" class="btn btn-outline" data-action="add-event" data-day="${day}">${icon('plus')} Añadir evento</button>`}</div>`;

  function eventRow(e, nextId) {
    const isDone = Boolean(doneMap()[e.id]);
    return html`
      <li class="stop ${isDone ? 'is-done' : ''} ${e.id === nextId ? 'is-next' : ''}">
        <time class="data stop-time">${e.time || '--:--'}</time>
        <span class="stop-dot" data-cat="${e.category}">${icon(categoryIcon(e.category))}</span>
        <article class="stop-card">
          <div class="min-w-0">
            <h3>${e.title}</h3>
            ${e.place && html`<p class="stop-place">${e.place}</p>`}
            ${e.notes && html`<p class="stop-notes">${e.notes}</p>`}
            <p class="badges">
              ${e.id === nextId && html`<span class="badge badge-next">Sigue</span>`}
              <span class="badge">${e.category}</span>
              ${e.temp !== null && html`<span class="badge data">${e.temp}°C</span>`}
            </p>
          </div>
          <div class="stop-actions">
            <button type="button" class="icon-btn" data-action="toggle-done" data-id="${e.id}" data-key="done-${e.id}" aria-pressed="${String(isDone)}" aria-label="Marcar como hecho: ${e.title}" title="Hecho">${icon('check')}</button>
            ${e.place && html`<a class="icon-btn" href="${mapsURL(e.place)}" target="_blank" rel="noopener noreferrer" aria-label="Abrir en Google Maps: ${e.title}" title="Abrir en Google Maps">${icon('map')}</a>`}
            ${canEdit() && html`<button type="button" class="icon-btn" data-action="edit-event" data-id="${e.id}" data-key="edit-${e.id}" aria-label="Editar: ${e.title}" title="Editar">${icon('pencil')}</button>
            <button type="button" class="icon-btn" data-action="delete-event" data-id="${e.id}" aria-label="Eliminar: ${e.title}" title="Eliminar">${icon('trash-2')}</button>`}
          </div>
        </article>
      </li>`;
  }

  function lodgingCard(day) {
    const stay = lodgingFor(day);
    if (!stay) return html`
      <section class="card card-navy"><h2>Dónde nos quedamos</h2>
        <p class="my-3">Tu viaje no tiene alojamiento registrado.</p>
        ${canEdit() && html`<button type="button" class="btn btn-cream" data-action="add-lodging">${icon('plus')} Añadir alojamiento</button>`}</section>`;
    return html`
      <section class="card card-navy">
        <h2>Dónde nos quedamos</h2>
        <p class="stay-name">${stay.title}</p>
        <p class="stay-place">${stay.place || 'Sin dirección'}</p>
        ${stay.time && html`<p class="stay-time">Llegada: <span class="data">día ${stay.day}, ${stay.time}</span></p>`}
        <div class="card-actions">
          ${stay.place
            ? html`<button type="button" class="btn btn-cream" data-action="copy" data-text="${stay.place}" data-key="copy-stay">${icon('copy')} Copiar dirección</button>
                ${mapsLink(stay.place, 'Abrir en Google Maps', 'btn btn-ghost')}`
            : canEdit() && html`<button type="button" class="btn btn-cream" data-action="edit-event" data-id="${stay.id}">${icon('pencil')} Añadir dirección</button>`}
        </div>
      </section>`;
  }

  // En móvil, el alojamiento queda fijo abajo
  function lodgingBar(day) {
    const stay = lodgingFor(day);
    if (!stay?.place) return '';
    return html`
      <div class="stay-bar" role="region" aria-label="Alojamiento">
        ${icon('bed-double')}<span>${stay.title}</span>
        <button type="button" class="icon-btn" data-action="copy" data-text="${stay.place}" aria-label="Copiar dirección del alojamiento">${icon('copy')}</button>
        <a class="icon-btn" href="${mapsURL(stay.place)}" target="_blank" rel="noopener noreferrer" aria-label="Abrir alojamiento en Google Maps">${icon('map')}</a>
      </div>`;
  }

  const clothesList = (day) => html`<ul class="clothes">${clothesFor(day).map(([i, t]) => html`<li>${icon(i)} ${t}</li>`)}</ul>`;

  function weatherCard(day) {
    const w = weatherFor(day);
    return html`
      <section class="card">
        <h2>Clima del día ${day}</h2>
        ${w.max === null
          ? html`<p class="mt-2">Tu Excel no indica temperatura para este día.</p>`
          : html`<div class="weather-now">${icon(w.icon)}<div><p class="data weather-temp">${tempRange(w)}</p><p>${w.label}${w.rain && ', posible lluvia'}</p></div></div>`}
        ${clothesFor(day).length > 0 && html`<h3 class="card-sub">Qué ropa llevar</h3>${clothesList(day)}`}
      </section>`;
  }

  /* --- Modo Accesible --- */

  const PANELS = [
    ['hoy', 'calendar-days', '¿Qué toca hoy?'],
    ['alojamiento', 'bed-double', '¿Dónde nos quedamos?'],
    ['clima', 'cloud-sun', '¿Cómo estará el clima?'],
  ];

  function accessibleView() {
    const panel = PANELS.some(([id]) => id === state.panel) ? state.panel : 'hoy';
    const name = profile()?.name;
    const body = { hoy: planPanel, alojamiento: stayPanel, clima: weatherPanel }[panel];
    return html`
      <div class="shell a-shell">
        <h1 class="trip-title">${name ? `Hola, ${name}` : state.trip.name}</h1>
        <nav class="a-nav" aria-label="Secciones">
          ${PANELS.map(([id, i, label]) => html`<button type="button" class="a-tab" data-action="set-panel" data-value="${id}" data-key="panel-${id}" aria-pressed="${String(panel === id)}">${icon(i)}<span>${label}</span></button>`)}
        </nav>
        ${body()}
        ${roomStrip()}
        ${tripFooter()}
      </div>`;
  }

  function dayStepper() {
    const { days } = state.trip;
    const i = days.findIndex((d) => d.n === state.day);
    const d = days[i];
    const step = (target, label, before, after) => html`
      <button type="button" class="btn btn-outline" data-action="set-day" data-value="${target?.n}" data-key="step-${label}" ${target ? '' : new Markup('disabled')}>${before && icon(before)} ${label} ${after && icon(after)}</button>`;
    return html`
      <div class="a-stepper">
        ${step(days[i - 1], 'Día anterior', 'chevron-left')}
        <h2 aria-live="polite">${d.date === today() ? 'Hoy, día' : 'Día'} ${d.n} de ${days.length}
          ${d.date && html`<span>${longDate(d.date)}</span>`}</h2>
        ${step(days[i + 1], 'Día siguiente', '', 'chevron-right')}
      </div>`;
  }

  function planPanel() {
    const events = eventsOf(state.day);
    const nextId = nextEventId(state.day);
    return html`
      ${dayStepper()}
      ${events.length ? html`<ol class="a-list">${events.map((e) => {
        const isDone = Boolean(doneMap()[e.id]);
        return html`
          <li class="a-event ${isDone ? 'is-done' : ''} ${e.id === nextId ? 'is-next' : ''}">
            ${e.id === nextId && html`<p class="a-next">Lo que sigue</p>`}
            <p class="data a-time">${e.time || 'Sin hora fija'}</p>
            <h3>${e.title}</h3>
            ${e.place && html`<p class="a-line">${icon('map-pin')} ${e.place}</p>`}
            ${e.notes && html`<p class="a-line">${icon('info')} ${e.notes}</p>`}
            <div class="a-actions">
              ${e.place && mapsLink(e.place, 'Cómo llegar', 'btn btn-navy')}
              <button type="button" class="btn btn-outline" data-action="toggle-done" data-id="${e.id}" data-key="done-${e.id}" aria-pressed="${String(isDone)}">${icon(isDone ? 'rotate-ccw' : 'check')} ${isDone ? 'Marcar pendiente' : 'Ya lo hicimos'}</button>
              ${canEdit() && html`<button type="button" class="btn btn-outline" data-action="edit-event" data-id="${e.id}" data-key="edit-${e.id}">${icon('pencil')} Cambiar</button>`}
            </div>
          </li>`;
      })}</ol>
      ${canEdit() && html`<button type="button" class="btn btn-navy a-wide" data-action="add-event" data-key="add-event">${icon('plus')} Añadir evento</button>`}` : emptyDay(state.day)}
      ${nearbyView(state.day)}`;
  }

  function stayPanel() {
    return html`${dayStepper()}${lodgingCard(state.day)}`;
  }

  function weatherPanel() {
    return html`${dayStepper()}${weatherCard(state.day)}`;
  }

  /* --- Sala del grupo --- */

  const formatCode = (code) => `${code.slice(0, 4)} ${code.slice(4)}`;

  function roomStrip() {
    const { room } = state;
    if (!room) return html`
      <section class="room" aria-label="Compartir el viaje">
        <p><strong>¿Viajas en grupo?</strong> Crea un código para que los demás vean este viaje. Se guardará en el servicio de salas hasta 30 días después del viaje.</p>
        <button type="button" class="btn btn-outline" data-action="create-room" data-key="create-room" ${roomBusy ? new Markup('disabled') : ''}>${icon('users')} ${roomBusy ? 'Creando…' : 'Crear código'}</button>
      </section>`;
    if (room.role === 'guest') return html`
      <section class="room" aria-label="Sala del viaje">
        <p>${room.closed ? 'La sala se cerró. Ves la última copia guardada en este dispositivo.' : html`Estás en la sala <strong class="data">${formatCode(room.code)}</strong>. Los cambios de quien organiza aparecen aquí solos.`}</p>
      </section>`;
    return html`
      <section class="room room-host" aria-label="Sala del viaje">
        <p>Código para unirse <strong class="data room-code">${formatCode(room.code)}</strong>
          ${room.pending && html`<span>Hay cambios por enviar.</span>`}</p>
        <div class="room-actions">
          <button type="button" class="btn btn-navy" data-action="copy-invite" data-key="copy-invite">${icon('copy')} Copiar invitación</button>
          <button type="button" class="btn btn-outline" data-action="close-room" data-key="close-room">${icon('lock')} Cerrar sala</button>
        </div>
      </section>`;
  }

  async function createRoom() {
    if (roomBusy) return;
    const tripId = state.trip.id;
    roomBusy = true;
    render();
    try {
      const sent = JSON.stringify(state.trip);
      const { code, token, version } = await Salas.create(state.trip);
      if (state.trip?.id !== tripId) return Salas.close({ token }).catch(() => {});
      state.room = { role: 'host', code, token, version, pending: JSON.stringify(state.trip) !== sent };
      if (state.room.pending) schedulePush();
      toast('Sala creada. Comparte el código con tu grupo.');
    } catch (error) {
      toast(error.message);
    } finally {
      roomBusy = false;
      if (state.trip) commit();
    }
  }

  let pushTimer;
  let pushing = false;
  function schedulePush() {
    clearTimeout(pushTimer);
    pushTimer = setTimeout(push, 800);
  }

  async function push() {
    const { room } = state;
    if (room?.role !== 'host' || !room.pending || pushing) return;
    pushing = true;
    room.pending = false;
    try {
      room.version = (await Salas.push(room, state.trip)).version;
    } catch (error) {
      room.pending = true;
      if (error.kind === 'closed' && state.room === room) {
        state.room = null;
        toast('La sala caducó o se cerró. Puedes crear un código nuevo.');
      }
    }
    pushing = false;
    if (state.room === room && room.pending) setTimeout(push, POLL_MS);
    if (state.trip) commit();
  }

  async function pull() {
    const { room } = state;
    if (document.hidden || room?.role !== 'guest' || room.closed) return;
    try {
      const update = await Salas.pull(room);
      if (!update || state.room !== room) return;
      room.version = update.version;
      state.trip = update.trip;
      if (!update.trip.travelers.some((p) => p.id === state.profileId)) state.profileId = null;
      commit();
      toast('Quien organiza actualizó el viaje.');
    } catch (error) {
      if (error.kind !== 'closed' || state.room !== room) return; // sin conexión se sigue con la copia local
      room.closed = true;
      commit();
    }
  }

  const syncRoom = () => (state.room?.role === 'host' ? push() : pull());

  const codeDigits = (value) => value.replace(/\D/g, '').slice(0, 8);

  async function joinRoom(ev) {
    ev.preventDefault();
    const input = $('#join-code');
    const button = $('#join-submit');
    const code = codeDigits(input.value);
    if (code.length < 8) return setError(input, $('#join-error'), 'El código tiene 8 números.');
    if (button.disabled) return;
    setError(input, $('#join-error'), '');
    button.disabled = true;
    try {
      const { trip, token, version } = await Salas.join(code);
      openTrip(trip, { role: 'guest', code, token, version });
      input.value = '';
      if (trip.travelers.length) {
        $('#who-list').innerHTML = html`
          ${trip.travelers.map((p) => html`<button type="button" class="btn btn-outline" data-action="choose-profile" data-id="${p.id}">${icon('user')} ${p.name}</button>`)}
          <button type="button" class="btn btn-soft" data-action="close-dialog">${icon('users')} No estoy en la lista</button>`;
        drawIcons();
        $('#who-dialog').showModal();
      }
    } catch (error) {
      setError(input, $('#join-error'), error.message);
    } finally {
      button.disabled = false;
    }
  }

  // Enlace de invitación: el código va tras la almohadilla, que no se envía al servidor web
  function readInviteLink() {
    const code = location.hash.match(/^#sala=(\d{8})$/)?.[1];
    if (!code) return;
    history.replaceState(null, '', location.pathname + location.search);
    if (state.trip) {
      if (state.room?.code !== code) toast('Ya tienes un viaje abierto. Sal de él para unirte a otro.');
      return;
    }
    screen = 'home';
    render();
    $('#join-code').value = formatCode(code);
    $('#join-submit').focus();
  }

  function confirmDialog(title, message, label, action) {
    $('#confirm-title').textContent = title;
    $('#confirm-text').textContent = message;
    $('#confirm-ok').textContent = label;
    onConfirm = action;
    $('#confirm-dialog').showModal();
  }

  function leaveTrip() {
    if (state.room?.role === 'host') Salas.close(state.room).catch(() => {}); // si falla, la sala caduca sola
    state = emptyState();
    screen = 'home';
    hideToast();
    try { localStorage.removeItem(STORAGE_KEY); } catch { /* almacenamiento bloqueado */ }
    showImportError('');
    render();
    window.scrollTo(0, 0);
  }

  /* --- Lugares cercanos --- */

  // Punto de partida de la búsqueda: el alojamiento o el primer lugar del día
  const searchOrigin = (day) => lodgingFor(day)?.place || eventsOf(day).find((e) => e.place)?.place || '';

  function nearbyItems(day) {
    if (state.nearby?.origin && state.nearby.origin === searchOrigin(day)) return state.nearby.items;
    return state.trip.example ? X.examplePlaces(day) : [];
  }

  function nearbyView(day) {
    const origin = searchOrigin(day);
    const items = nearbyItems(day);
    const fromOSM = Boolean(origin && state.nearby?.origin === origin);
    const busy = search.status === 'loading';
    const group = (kind, title) => {
      const list = items.map((item, i) => ({ ...item, i })).filter((item) => item.kind === kind);
      return list.length > 0 && html`<h3 class="near-title">${title}</h3><ul class="near-grid">${list.map((item) => nearbyCard(item, day))}</ul>`;
    };
    return html`
      <section class="nearby" aria-busy="${String(busy)}">
        <div class="section-head"><h2>${state.trip.example && !fromOSM ? 'Cerca del plan de este día' : 'Cerca del alojamiento'}</h2></div>
        ${group('food', 'Restaurantes')}
        ${group('place', 'Lugares para visitar')}
        ${search.message && html`<p class="alert" role="alert">${search.message}</p>`}
        ${!origin
          ? html`<p class="hint">Añade el alojamiento o la dirección de una actividad para buscar lugares cercanos.</p>`
          : html`
            <div class="near-actions">
              ${!fromOSM && html`<button type="button" class="btn btn-outline" data-action="search-nearby" data-key="search-nearby" ${busy ? new Markup('disabled') : ''}>${icon('search')} ${busy ? 'Buscando…' : 'Buscar cerca del alojamiento'}</button>`}
              ${mapsLink(`restaurantes cerca de ${origin}`, 'Restaurantes en Google Maps')}
            </div>
            <p class="hint">${fromOSM
              ? html`Datos de <a href="https://www.openstreetmap.org/copyright" target="_blank" rel="noopener noreferrer">colaboradores de OpenStreetMap</a>. Confirma horarios antes de ir.`
              : 'Al buscar, solo se envía a OpenStreetMap la dirección de partida.'}</p>`}
      </section>`;
  }

  function nearbyCard(item, day) {
    const added = eventsOf(day).some((e) => X.normalize(e.title) === X.normalize(item.name));
    return html`
      <li class="near-card">
        <div class="min-w-0"><h4>${item.name}</h4>
          <p>${item.detail}${item.meters != null && html` <span class="data">${item.meters} m</span>`}</p></div>
        ${!canEdit() ? mapsLink(item.place, 'Ver en el mapa', 'btn btn-soft') : html`<button type="button" class="btn btn-soft" data-action="add-nearby" data-index="${item.i}" data-key="near-${item.i}" ${added ? new Markup('disabled') : ''}>
          ${icon(added ? 'check' : 'calendar-plus')} ${added ? 'En el itinerario' : 'Agregar al itinerario'}</button>`}
      </li>`;
  }

  const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

  async function fetchJSON(url) {
    const response = await fetch(url, { signal: AbortSignal.timeout(20000) });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    return response.json();
  }

  // Nominatim (OpenStreetMap) permite una petición por segundo
  let lastRequest = 0;
  async function nominatim(params) {
    await wait(Math.max(0, lastRequest + 1100 - Date.now()));
    lastRequest = Date.now();
    return fetchJSON(`https://nominatim.openstreetmap.org/search?${new URLSearchParams({ format: 'jsonv2', 'accept-language': 'es', ...params })}`);
  }

  // Prueba la dirección completa, luego calle y ciudad sin el barrio, y al final sin la primera parte
  async function geocode(address) {
    const parts = address.split(',').map((s) => s.trim()).filter(Boolean);
    const attempts = [parts, [parts[0], parts[parts.length - 1]], parts.slice(1)].map((p) => p.join(', '));
    for (const q of new Set(attempts.filter(Boolean))) {
      const [hit] = await nominatim({ q, limit: 1 });
      if (hit) return { lat: Number(hit.lat), lon: Number(hit.lon) };
    }
    return null;
  }

  // Busca un tipo de lugar dentro de un cuadro alrededor del punto
  async function placesAround(center, q, kind, radius) {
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

  function metersBetween(a, b) {
    const rad = Math.PI / 180;
    const x = (b.lon - a.lon) * rad * Math.cos(((a.lat + b.lat) / 2) * rad);
    const y = (b.lat - a.lat) * rad;
    return Math.round(Math.hypot(x, y) * 6371000);
  }

  const KINDS = { restaurant: 'Restaurante', cafe: 'Café', museum: 'Museo', gallery: 'Galería', viewpoint: 'Mirador', attraction: 'Atracción' };

  async function searchNearby() {
    const tripId = state.trip.id;
    const origin = searchOrigin(state.day);
    if (!origin || search.status === 'loading') return;
    search = { status: 'loading', message: '' };
    render();
    let message = '';
    try {
      const center = await geocode(origin);
      if (!center) throw new Error('not-found');
      const seen = new Set();
      const nearest = (list) => list.sort((a, b) => a.meters - b.meters)
        .filter((p) => !seen.has(p.name) && seen.add(p.name)).slice(0, 6);
      const food = await placesAround(center, 'restaurant', 'food', 700);
      const sights = [...await placesAround(center, 'museum', 'place', 1500), ...await placesAround(center, 'attraction', 'place', 1500)];
      const items = [...nearest(food), ...nearest(sights)];
      if (!items.length) throw new Error('empty');
      if (state.trip?.id === tripId) state.nearby = { origin, items };
    } catch (error) {
      message = {
        'not-found': 'No encontramos esa dirección en el mapa. Revisa el alojamiento o usa Google Maps.',
        empty: 'No hay lugares registrados cerca de esa dirección. Prueba en Google Maps.',
      }[error.message] || 'La búsqueda no respondió. Inténtalo en unos minutos o usa Google Maps.';
    }
    search = { status: 'idle', message: state.trip?.id === tripId ? message : '' };
    if (state.trip) commit();
  }

  /* ---------- Diálogos ---------- */

  function setError(field, box, message) {
    box.textContent = message;
    box.hidden = !message;
    field.toggleAttribute('aria-invalid', Boolean(message));
    if (message) field.focus();
  }

  function openEventDialog(values = {}, id = null) {
    const form = $('#event-form');
    const { days } = state.trip;
    editingId = id;
    form.reset();
    const nextDay = days[days.length - 1].n + 1;
    const day = values.day || (state.day === 'all' ? initialDay(state.trip) : state.day);
    const categories = [...new Set([...X.CATEGORIES, values.category].filter(Boolean))];
    form.elements.day.innerHTML = html`${days.map((d) => html`<option value="${d.n}">Día ${d.n}${d.date && `, ${shortDate(d.date)}`}</option>`)}<option value="${nextDay}">Día ${nextDay} (nuevo)</option>`;
    form.elements.category.innerHTML = html`${categories.map((c) => html`<option>${c}</option>`)}`;
    form.elements.day.value = day;
    form.elements.category.value = values.category || 'Turismo';
    for (const f of ['title', 'time', 'place', 'notes', 'temp']) form.elements[f].value = values[f] ?? '';
    $('#event-title').textContent = id ? 'Editar evento' : 'Añadir evento';
    $('#event-submit').textContent = id ? 'Guardar cambios' : 'Añadir evento';
    setError(form.elements.title, $('#event-error'), '');
    $('#event-dialog').showModal();
    form.elements[values.title ? 'time' : 'title'].focus();
  }

  function submitEvent(ev) {
    ev.preventDefault();
    const f = ev.target.elements;
    const title = f.title.value.trim();
    if (!title) return setError(f.title, $('#event-error'), 'Escribe qué van a hacer.');
    if (!f.temp.checkValidity()) return f.temp.reportValidity();
    const day = Number(f.day.value);
    const data = {
      day, title, time: f.time.value || null, category: f.category.value, place: f.place.value.trim(),
      temp: f.temp.value === '' ? null : Number(f.temp.value), notes: f.notes.value.trim(),
    };
    const { trip } = state;
    if (!dayInfo(day)) {
      const last = trip.days[trip.days.length - 1];
      trip.days.push({ n: day, date: last.date ? X.addDays(last.date, day - last.n) : null });
    }
    const existing = editingId && trip.events.find((e) => e.id === editingId);
    if (existing) Object.assign(existing, data);
    else trip.events.push({ id: X.uid('e'), ...data });
    if (state.day !== 'all') state.day = day;
    $('#event-dialog').close();
    commitTrip();
    toast(existing ? 'Cambios guardados.' : `"${title}" está en el día ${day}.`);
  }

  function submitPerson(ev) {
    ev.preventDefault();
    const f = ev.target.elements;
    const name = f.name.value.trim();
    if (!name) return setError(f.name, $('#person-error'), 'Escribe el nombre.');
    if (!f.age.checkValidity()) return f.age.reportValidity();
    const person = { id: X.uid('p'), name, age: f.age.value === '' ? null : Number(f.age.value), gender: f.gender.value };
    state.trip.travelers.push(person);
    state.profileId = person.id;
    $('#person-dialog').close();
    commitTrip();
  }

  /* ---------- Avisos y portapapeles ---------- */

  let toastTimer;
  function toast(message, withUndo = false) {
    const box = $('#toast');
    if (!withUndo) undo = null;
    box.innerHTML = html`<span>${message}</span>${withUndo && html`<button type="button" data-action="undo">Deshacer</button>`}`;
    box.classList.add('is-visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { box.classList.remove('is-visible'); box.textContent = ''; }, withUndo ? 9000 : 5000);
  }

  function hideToast() {
    clearTimeout(toastTimer);
    undo = null;
    $('#toast').classList.remove('is-visible');
    $('#toast').textContent = '';
  }

  async function copyText(value, done) {
    try {
      await navigator.clipboard.writeText(value);
      toast(done);
    } catch {
      toast(`No se pudo copiar. Cópialo a mano: ${value}`);
    }
  }

  /* ---------- Importar ---------- */

  function openTrip(trip, room = null) {
    // Quien crea empieza como la primera persona de la lista; quien se une elige quién es
    state = { ...emptyState(), trip, room, profileId: room ? null : trip.travelers[0]?.id || null, day: initialDay(trip) };
    search = { status: 'idle', message: '' };
    hideToast();
    commit();
    window.scrollTo(0, 0);
    $('#main').focus({ preventScroll: true });
  }

  function showImportError(message) {
    const box = $('#import-error');
    box.textContent = message;
    box.hidden = !message;
  }

  async function importFiles(files) {
    if (!files.length) return;
    showImportError('');
    $('#dropzone').classList.add('is-busy');
    try {
      const { trip, warnings } = await X.parseFiles(files);
      openTrip(trip);
      const people = trip.travelers.length;
      const summary = `Importamos ${trip.events.length} actividades y ${people} ${people === 1 ? 'persona' : 'personas'}.`;
      const extra = warnings.length > 2 ? ` Y ${warnings.length - 2} avisos más.` : '';
      toast(`${summary} ${warnings.slice(0, 2).join(' ')}${extra}`);
    } catch (error) {
      showImportError(error.message);
    } finally {
      $('#dropzone').classList.remove('is-busy');
      $('#file-input').value = '';
    }
  }

  /* ---------- Acciones ---------- */

  const actions = {
    'pick-file': () => $('#file-input').click(),
    'load-example': () => openTrip(X.exampleTrip()),
    'download-template': () => {
      try { X.downloadTemplate(); } catch (error) { showImportError(error.message); }
    },
    'set-day': (el) => { state.day = el.dataset.value === 'all' ? 'all' : Number(el.dataset.value); search.message = ''; commit(); },
    'set-panel': (el) => { state.panel = el.dataset.value; commit(); },
    'set-mode': (el) => { state.modes[modeKey()] = el.dataset.value; commit(); },
    'auto-mode': () => { delete state.modes[modeKey()]; commit(); $('[data-key="profile"]').focus(); },
    'toggle-done': (el) => {
      const key = modeKey();
      const map = (state.done[key] ||= {});
      if (map[el.dataset.id]) delete map[el.dataset.id];
      else map[el.dataset.id] = true;
      commit();
    },
    'add-event': (el) => openEventDialog({ day: Number(el.dataset.day) || undefined }),
    'add-lodging': () => openEventDialog({ category: 'Alojamiento', day: state.trip.days[0].n }),
    'edit-event': (el) => {
      const e = state.trip.events.find((item) => item.id === el.dataset.id);
      if (e) openEventDialog(e, e.id);
    },
    'delete-event': (el) => {
      const i = state.trip.events.findIndex((e) => e.id === el.dataset.id);
      if (i < 0) return;
      const [removed] = state.trip.events.splice(i, 1);
      undo = { tripId: state.trip.id, event: removed };
      commitTrip();
      toast(`Eliminaste "${removed.title}".`, true);
    },
    undo: () => {
      if (!undo || undo.tripId !== state.trip?.id) return;
      state.trip.events.push(undo.event);
      commitTrip();
      toast('Evento recuperado.');
    },
    'search-nearby': searchNearby,
    'add-nearby': (el) => {
      const item = nearbyItems(state.day)[Number(el.dataset.index)];
      if (!item) return;
      const food = item.kind === 'food';
      const taken = eventsOf(state.day).map((e) => (e.time || '').slice(0, 2));
      const time = (food ? ['13:00', '14:00', '20:00', '21:00'] : ['11:00', '16:00', '17:00', '18:00', '12:00'])
        .find((t) => !taken.includes(t.slice(0, 2))) || '';
      openEventDialog({ title: item.name, place: item.place, category: food ? 'Comida' : 'Turismo', notes: item.detail, time });
    },
    copy: (el) => copyText(el.dataset.text, 'Dirección copiada.'),
    'close-dialog': (el) => el.closest('dialog').close(),
    'go-create': () => { screen = 'create'; render(); window.scrollTo(0, 0); $('#main').focus({ preventScroll: true }); },
    'go-home': () => { screen = 'home'; showImportError(''); render(); window.scrollTo(0, 0); $('#main').focus({ preventScroll: true }); },
    'create-room': createRoom,
    'copy-invite': () => {
      const link = location.protocol === 'file:' ? '' : ` ${location.origin}${location.pathname}#sala=${state.room.code}`;
      copyText(`Únete a nuestro viaje en TripTale con el código ${formatCode(state.room.code)}.${link}`, 'Invitación copiada.');
    },
    'close-room': () => confirmDialog('¿Cerrar la sala?', 'El código dejará de funcionar y el grupo no recibirá más cambios. Tu viaje se conserva en este navegador.', 'Cerrar sala', async () => {
      const { room } = state;
      try {
        await Salas.close(room);
      } catch (error) {
        if (error.kind !== 'closed') return toast(error.message);
      }
      if (state.room === room) state.room = null;
      commit();
      toast('Sala cerrada.');
    }),
    'choose-profile': (el) => { state.profileId = el.dataset.id; $('#who-dialog').close(); commit(); },
    'confirm-ok': () => { $('#confirm-dialog').close(); onConfirm?.(); onConfirm = null; },
    reset: () => (canEdit()
      ? confirmDialog('¿Empezar con otro viaje?', `Se borrará de este navegador el viaje actual, con los eventos y personas que hayas añadido.${state.room ? ' También se cerrará la sala del grupo.' : ''} Tu archivo Excel no cambia.`, 'Borrar viaje', leaveTrip)
      : confirmDialog('¿Salir de este viaje?', 'Se quitará de este dispositivo. Para volver necesitarás el código.', 'Salir', leaveTrip)),
  };

  document.addEventListener('click', (ev) => {
    const el = ev.target.closest('[data-action]');
    if (el) actions[el.dataset.action]?.(el);
  });

  document.addEventListener('change', (ev) => {
    if (ev.target.id === 'file-input') return importFiles([...ev.target.files]);
    if (ev.target.dataset.change !== 'profile') return;
    if (ev.target.value === '+') {
      ev.target.value = state.profileId || '';
      $('#person-form').reset();
      setError($('#person-form').elements.name, $('#person-error'), '');
      $('#person-dialog').showModal();
      return;
    }
    state.profileId = ev.target.value || null;
    commit();
  });

  $('#event-form').addEventListener('submit', submitEvent);
  $('#person-form').addEventListener('submit', submitPerson);
  $('#join-form').addEventListener('submit', joinRoom);
  $('#join-code').addEventListener('input', (ev) => {
    const digits = codeDigits(ev.target.value);
    ev.target.value = digits.length > 4 ? formatCode(digits) : digits;
  });

  // Se puede soltar el archivo en cualquier parte de la pantalla de crear viaje
  const dragging = (on) => $('#dropzone').classList.toggle('is-over', on);
  document.addEventListener('dragover', (ev) => { ev.preventDefault(); if (!state.trip && screen === 'create') dragging(true); });
  document.addEventListener('dragleave', (ev) => { if (!ev.relatedTarget) dragging(false); });
  document.addEventListener('drop', (ev) => {
    ev.preventDefault();
    dragging(false);
    if (!state.trip && screen === 'create') importFiles([...ev.dataTransfer.files]);
  });

  render();
  readInviteLink();
  syncRoom();
  setInterval(syncRoom, POLL_MS);
  document.addEventListener('visibilitychange', syncRoom);
  window.addEventListener('online', syncRoom);
  window.addEventListener('hashchange', readInviteLink);
})();
