/* TripTale: estado, perfiles, modos de interfaz y pantallas del viaje. */
(function () {
  'use strict';

  const X = window.TripTaleExcel;
  const Salas = window.TripTaleSalas;
  const Lugares = window.TripTaleLugares;
  const Maleta = window.TripTaleMaleta;
  const Diario = window.TripTaleDiario;
  const Horarios = window.TripTaleHorarios;
  const Iconos = window.TripTaleIconos;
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
  const art = (name, cls) => new Markup(Iconos.svg(name, cls)); // iconos de la marca
  const icon = (name) => html`<i data-lucide="${name}" aria-hidden="true"></i>`;

  /* ---------- Estado ---------- */

  const emptyState = () => ({ trip: null, profileId: null, day: 1, panel: 'hoy', modes: {}, done: {}, packed: {}, nearby: null, room: null });
  let state = load();
  let search = { status: 'idle', message: '' }; // búsqueda de lugares, no se guarda
  let undo = null;
  let editingId = null;
  let screen = 'home'; // 'home' o 'create', solo sin viaje abierto
  let roomBusy = false;
  let onConfirm = null;
  let mapDay = null; // día cuyo mapa está abierto
  let forecastStatus = 'idle';
  const hours = new Map(); // 'fecha|título|lugar' -> horario de apertura
  const photos = new Map(); // id de actividad -> { url, blob, caption }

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
  // La edad nunca se muestra ni se comparte: a los invitados solo les llega el modo resultante
  const autoMode = (p) => p?.mode || (p && p.age !== null && p.age >= SENIOR_AGE ? 'accesible' : 'estandar');
  const modeKey = () => state.profileId || 'grupo';
  const mode = () => (state.trip ? state.modes[modeKey()] || autoMode(profile()) : 'estandar');
  const doneMap = () => state.done[modeKey()] || {};
  const packedMap = () => state.packed[modeKey()] || {};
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

  const weatherFor = (day) => Maleta.weather(eventsOf(day), Lugares.forecastOf(state.trip, day));
  const packFor = (day) => Maleta.pack(eventsOf(day), weatherFor(day));

  // Consulta el pronóstico en segundo plano y repinta al terminar
  async function updateForecast() {
    const { trip } = state;
    if (forecastStatus !== 'idle' || !Lugares.needsForecast(trip)) return;
    forecastStatus = 'loading';
    try {
      await Lugares.loadForecast(trip);
      forecastStatus = 'idle';
    } catch {
      forecastStatus = 'error';
    }
    if (state.trip) render();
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
  const mapsURL = (q) => `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(q)}`;

  const mapsLink = (query, label, cls = 'btn btn-outline') =>
    html`<a class="${cls}" href="${mapsURL(query)}" target="_blank" rel="noopener noreferrer">${icon('map')} ${label}</a>`;

  /* ---------- Pantallas ---------- */

  function render() {
    // Conserva el foco del teclado y el desplazamiento de los días al repintar
    const focusKey = document.activeElement?.dataset?.key;
    const stripLeft = $('.day-strip')?.scrollLeft;
    const hasTrip = Boolean(state.trip);
    if (hasTrip && state.day !== 'all' && !dayInfo(state.day)) state.day = initialDay(state.trip);
    const current = mode();
    if (state.day === 'all' && (current === 'accesible' || state.panel !== 'hoy')) state.day = initialDay(state.trip);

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

    const strip = $('.day-strip');
    if (strip) {
      strip.scrollLeft = stripLeft ?? 0;
      const chip = $('[aria-pressed="true"]', strip);
      if (chip && (chip.offsetLeft < strip.scrollLeft || chip.offsetLeft + chip.offsetWidth > strip.scrollLeft + strip.clientWidth)) {
        strip.scrollLeft = chip.offsetLeft - 16;
      }
    }
    if (hasTrip) {
      drawMap();
      updateForecast();
      updateHours();
    }
  }

  const drawIcons = () => window.lucide?.createIcons();

  /* --- Navegación: el botón Volver y el Atrás del teléfono hacen lo mismo --- */

  const calm = window.matchMedia('(prefers-reduced-motion: reduce)');
  let place = { depth: 0, from: '' }; // cuántas pantallas se puede volver y cómo se llama la anterior

  const PANEL_NAMES = {
    hoy: 'al itinerario', maleta: 'a qué llevar', diario: 'al diario', alojamiento: 'a dónde nos quedamos', clima: 'al clima',
  };
  const snapshot = () => ({ ...place, screen, panel: state.panel, day: state.day });

  // Repinta con una transición corta. dir: 'adelante', 'atras' o 'funde'
  function transition(update, dir = 'funde') {
    if (!document.startViewTransition || calm.matches || document.hidden) return update();
    document.documentElement.dataset.dir = dir;
    const change = document.startViewTransition(update);
    change.ready.catch(() => {}); // si otra transición la interrumpe, el cambio se aplica igual
    change.finished.catch(() => {});
  }

  // Cambia de pantalla y la añade al historial
  function go(change) {
    history.replaceState(snapshot(), '');
    place = { depth: place.depth + 1, from: state.trip ? PANEL_NAMES[state.panel] : 'al inicio' };
    change();
    history.pushState(snapshot(), '');
    if (state.trip) save();
    transition(() => { render(); window.scrollTo(0, 0); }, 'adelante');
  }

  function goBack() {
    if (place.depth > 0) return history.back();
    // Sin historial (por ejemplo, al recargar) se vuelve a la pantalla principal
    if (state.trip) state.panel = 'hoy';
    else screen = 'home';
    if (state.trip) save();
    transition(() => { render(); window.scrollTo(0, 0); }, 'atras');
  }

  // Al abrir o cerrar un viaje ya no tiene sentido volver a lo anterior
  function resetHistory() {
    place = { depth: 0, from: '' };
    history.replaceState(snapshot(), '');
  }

  window.addEventListener('popstate', (ev) => {
    const dialog = $('dialog[open]');
    if (dialog) { // con una ventana abierta, Atrás solo la cierra
      dialog.close();
      history.pushState(snapshot(), '');
      return;
    }
    const to = ev.state;
    if (!to || typeof to.depth !== 'number') return;
    const dir = to.depth < place.depth ? 'atras' : 'adelante';
    place = { depth: to.depth, from: to.from };
    if (state.trip) {
      state.panel = to.panel in PANEL_NAMES ? to.panel : 'hoy';
      if (to.day === 'all' || dayInfo(to.day)) state.day = to.day;
      save();
    } else {
      screen = to.screen === 'create' ? 'create' : 'home';
      showImportError('');
    }
    transition(() => { render(); window.scrollTo(0, 0); }, dir);
  });

  const backButton = () => (place.depth > 0 || state.panel !== 'hoy') && html`
    <button type="button" class="back-btn" data-action="go-back" data-key="back">${icon('arrow-left')} Volver ${place.depth > 0 && place.from ? place.from : 'al itinerario'}</button>`;

  /* --- Cambio de modo: una espera breve para que no sea repentino --- */

  let waiting = false;
  async function switchMode(update) {
    const before = mode();
    update();
    const after = mode();
    if (before === after) return commit();
    if (waiting) return commit();
    waiting = true;
    const box = $('#mode-wait');
    $('#mode-wait-text').textContent = after === 'accesible'
      ? 'Estamos poniendo las letras y los botones más grandes.'
      : 'Estamos volviendo a la vista compacta.';
    box.hidden = false;
    box.getBoundingClientRect(); // aplica el estado inicial antes de animar
    box.classList.add('is-visible');
    const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
    await pause(300);
    if (state.trip) commit();
    window.scrollTo(0, 0);
    await pause(1300);
    box.classList.remove('is-visible');
    await pause(300);
    box.hidden = true;
    waiting = false;
  }

  /* --- Horarios de apertura --- */

  const hoursKey = (e, date) => `${date}|${e.title}|${e.place}`;

  // Sitios que abren y cierran. Las casas, hoteles y traslados no se consultan
  function hasHours(e) {
    const home = state.trip.events.some((s) => s.category === 'Alojamiento' && s.place === e.place);
    return Boolean(e.place) && !home && ['Compras', 'Comida', 'Turismo', 'Ocio', 'Naturaleza'].includes(e.category)
      && !['playa', 'barco'].includes(Iconos.forEvent(e));
  }

  let hoursRunning = false;
  async function updateHours() {
    if (hoursRunning || state.day === 'all' || state.panel !== 'hoy') return;
    const { trip, day } = state;
    const date = dayInfo(day)?.date;
    const pending = date ? eventsOf(day).filter((e) => hasHours(e) && !hours.has(hoursKey(e, date))) : [];
    if (!pending.length) return;
    hoursRunning = true;
    for (const e of pending) {
      const spot = await Lugares.locate(e.place).catch(() => null);
      hours.set(hoursKey(e, date), await Horarios.hoursFor(e, date, spot));
    }
    hoursRunning = false;
    if (state.trip === trip || state.trip?.id === trip.id) render();
  }

  // Aviso si la hora planeada cae fuera del horario
  function hoursWarning(h, time) {
    if (h.closed) return 'Cerrado ese día';
    if (!time || h.all || !h.open) return '';
    if (time < h.open && !(h.close <= h.open && time < h.close)) return 'Tu hora es antes de que abra';
    if (h.close > h.open && time >= h.close) return 'Tu hora es después del cierre';
    return '';
  }

  function hoursLine(e) {
    const date = dayInfo(e.day)?.date;
    const h = date && hasHours(e) && hours.get(hoursKey(e, date));
    if (!h) return '';
    const site = h.website && html` <a href="${h.website}" target="_blank" rel="noopener noreferrer">Ver su web</a>`;
    if (h.unpublished) return html`<p class="hours">${icon('clock')}<span>${h.name} aún no publica el horario de este día.${site}</span></p>`;
    if (h.unknown) return html`<p class="hours hours-none">${icon('clock')}<span>Horario sin confirmar.${site}</span></p>`;
    const warning = hoursWarning(h, e.time);
    return html`
      <p class="hours ${warning ? 'hours-warn' : ''}">${icon('clock')}<span>
        ${h.closed ? '' : h.all ? 'Abierto las 24 horas.' : html`Abre <b class="data">${h.open}</b>, cierra <b class="data">${h.close}</b>.`}
        ${warning && html` <strong>${warning}.</strong>`}${h.holiday && ' Puede cambiar por ser festivo.'}
        ${canEdit() && !e.time && h.open && !h.all && html` <button type="button" class="inline-btn" data-action="use-opening" data-id="${e.id}" data-value="${h.open}">Poner ${h.open} como hora</button>`}</span></p>`;
  }

  const hoursCredit = (day) => {
    const date = dayInfo(day)?.date;
    const used = eventsOf(day).map((e) => hours.get(hoursKey(e, date))).filter((h) => h?.source);
    const sources = [...new Map(used.map((h) => [h.source, h.url]))];
    return sources.length > 0 && html`<p class="hint hours-credit">Horarios de ${sources.map(([name, url], i) => html`${i > 0 && ' y '}<a href="${url}" target="_blank" rel="noopener noreferrer">${name}</a>`)}. Confírmalos antes de ir.</p>`;
  };

  function headerView(current) {
    const overridden = Boolean(state.modes[modeKey()]);
    const option = (id, label) => html`<option value="${id}" ${id === (state.profileId || '') ? new Markup('selected') : ''}>${label}</option>`;
    const toggle = (id, label) => html`<button type="button" data-action="set-mode" data-value="${id}" data-key="mode-${id}" aria-pressed="${String(current === id)}">${label}</button>`;
    return html`
      <label class="profile-select"><span>Viendo como:</span>
        <select data-change="profile" data-key="profile">
          ${option('', 'Todo el grupo')}
          ${state.trip.travelers.map((p) => option(p.id, p.name))}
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

  const VIEWS = [['hoy', 'Itinerario'], ['maleta', 'Qué llevar'], ['diario', 'Diario']];
  const currentView = () => (VIEWS.some(([id]) => id === state.panel) ? state.panel : 'hoy');

  function standardView() {
    const { trip } = state;
    const view = currentView();
    const dates = trip.days.map((d) => d.date).filter(Boolean);
    const body = { hoy: planView, maleta: packView, diario: diaryView }[view];
    return html`
      <div class="masthead"><div class="shell">
        ${backButton()}
        <svg class="masthead-art" viewBox="0 0 420 120" aria-hidden="true"><path d="M4 104C90 20 170 130 250 70S350 40 372 34" fill="none" stroke="var(--terracotta)" stroke-width="2.5" stroke-dasharray="7 9" stroke-linecap="round"/><g transform="translate(366 8) rotate(-8)"><path d="M0 17L46 0 15 24z" fill="var(--terracotta)"/><path d="M46 0L15 24v15l8-11z" fill="var(--cream)"/><path d="M46 0L23 28l14 8z" fill="var(--accent)"/></g></svg>
        <div class="masthead-row">
          <div class="min-w-0">
            <h1 class="trip-title">${trip.name}</h1>
            ${dates.length > 0 && html`<p class="data trip-dates">${shortDate(dates[0])} – ${shortDate(dates[dates.length - 1])}</p>`}
          </div>
          ${roomLine()}
        </div>
        <nav class="views" aria-label="Secciones del viaje">
          ${VIEWS.map(([id, label]) => html`<button type="button" data-action="set-panel" data-value="${id}" data-key="panel-${id}" aria-pressed="${String(view === id)}">${label}</button>`)}
        </nav>
      </div></div>
      ${view !== 'diario' && html`
        <nav class="day-nav" aria-label="Días del viaje"><div class="shell day-strip">
          ${trip.days.map((d) => dayChip(d))}
          ${view === 'hoy' && html`<button type="button" class="day-chip day-all" data-action="set-day" data-value="all" data-key="day-all" aria-pressed="${String(state.day === 'all')}">Todo</button>`}
        </div></nav>`}
      <div class="view-body">${body()}</div>
      ${tripFooter()}
      ${view === 'hoy' && lodgingBar(state.day === 'all' ? initialDay(trip) : state.day)}`;
  }

  function dayChip(d) {
    const w = weatherFor(d.n);
    const label = d.date ? `Día ${d.n}, ${longDate(d.date)}` : `Día ${d.n}`;
    return html`<button type="button" class="day-chip" data-action="set-day" data-value="${d.n}" data-key="day-${d.n}" aria-pressed="${String(state.day === d.n)}" aria-label="${label}">
      <span>${d.date === today() ? 'Hoy' : d.date ? formatDate(d.date, { weekday: 'short' }) : 'Día'}</span>
      <strong class="data">${d.date ? Number(d.date.slice(8)) : d.n}</strong>
      <span class="data">${w ? `${w.max}°` : '\u00a0'}</span></button>`;
  }

  function planView() {
    const all = state.day === 'all';
    const sideDay = all ? initialDay(state.trip) : state.day;
    return html`
      <div class="shell dash-grid">
        <div class="min-w-0">
          <div class="sheet-page">
            ${all ? state.trip.days.map((d) => dayBlock(d)) : dayBlock(dayInfo(state.day))}
          </div>
          ${!all && nearbyView(state.day)}
        </div>
        <aside class="side" aria-label="Alojamiento y clima">
          ${lodgingCard(sideDay)}
          ${weatherCard(sideDay)}
        </aside>
      </div>`;
  }

  // "Miami" si ya se conoce la ciudad del día; si no, "Día 2"
  function dayHeading(d) {
    const city = Lugares.cityOf(state.trip, d.n);
    const rest = [city && `Día ${d.n}`, longDate(d.date)].filter(Boolean).join(', ');
    return html`<h2>${city || `Día ${d.n}`}</h2>${rest && html`<p class="day-date">${rest}</p>`}`;
  }

  function dayBlock(d) {
    const events = eventsOf(d.n);
    const nextId = nextEventId(d.n);
    const single = state.day !== 'all';
    return html`
      <section class="day-block">
        <div class="day-head">
          <div class="min-w-0">${dayHeading(d)}</div>
          ${single && canEdit() && html`<button type="button" class="btn btn-navy" data-action="add-event" data-key="add-event">${icon('plus')} Añadir evento</button>`}
        </div>
        ${events.length ? html`<ol class="route ${events.some((e) => e.time) ? '' : 'route-untimed'}">${events.map((e) => eventRow(e, nextId))}</ol>` : emptyDay(d.n, single)}
        ${single && hoursCredit(d.n)}
        ${single && mapSection(d.n)}
      </section>`;
  }

  const emptyDay = (day, hideButton) => html`
    <div class="empty">${art('maleta', 'art-big')}<p>Este día no tiene planes todavía.</p>
      ${!hideButton && canEdit() && html`<button type="button" class="btn btn-outline" data-action="add-event" data-day="${day}">${icon('plus')} Añadir evento</button>`}</div>`;

  function eventRow(e, nextId) {
    const isDone = Boolean(doneMap()[e.id]);
    const photo = photos.get(e.id);
    return html`
      <li class="stop ${isDone ? 'is-done' : ''} ${e.id === nextId ? 'is-next' : ''}">
        <time class="data stop-time">${e.time || html`<span class="sr-only">Sin hora</span>`}</time>
        <button type="button" class="stop-check" data-action="toggle-done" data-id="${e.id}" data-key="done-${e.id}" aria-pressed="${String(isDone)}" aria-label="Marcar como hecho: ${e.title}" title="${isDone ? 'Hecho' : 'Marcar como hecho'}"><span>${icon('check')}</span></button>
        <div class="stop-body">
          <div class="stop-head">${art(Iconos.forEvent(e), 'stop-art')}<div class="min-w-0">
          <h3>${e.title}${e.id === nextId && html` <span class="next-tag">Sigue</span>`}</h3>
          ${e.place && html`<p class="stop-place">${e.place}</p>`}
          </div></div>
          ${e.notes && html`<p class="stop-notes">${e.notes}</p>`}
          ${hoursLine(e)}
          <p class="stop-meta">${e.category}${e.temp !== null && html`<span class="data">${e.temp}°C</span>`}</p>
          ${isDone && !photo && html`<button type="button" class="photo-add" data-action="pick-photo" data-id="${e.id}" data-key="photo-${e.id}">${icon('camera')} Guardar una foto de recuerdo</button>`}
        </div>
        <div class="stop-actions">
          ${photo && html`<button type="button" class="thumb" data-action="open-photo" data-id="${e.id}" data-key="photo-${e.id}" aria-label="Ver la foto de ${e.title}"><img src="${photo.url}" alt=""></button>`}
          ${e.place && html`<a class="icon-btn" href="${mapsURL(e.place)}" target="_blank" rel="noopener noreferrer" aria-label="Abrir en Google Maps: ${e.title}" title="Abrir en Google Maps">${icon('map-pin')}</a>`}
          ${canEdit() && html`<button type="button" class="icon-btn" data-action="edit-event" data-id="${e.id}" data-key="edit-${e.id}" aria-label="Editar: ${e.title}" title="Editar">${icon('pencil')}</button>`}
        </div>
      </li>`;
  }

  function lodgingCard(day) {
    const stay = lodgingFor(day);
    if (!stay) return html`
      <section class="stay"><h2>Dónde nos quedamos</h2>
        <p class="stay-place">Tu viaje no tiene alojamiento registrado.</p>
        ${canEdit() && html`<div class="card-actions"><button type="button" class="btn btn-cream" data-action="add-lodging">${icon('plus')} Añadir alojamiento</button></div>`}</section>`;
    return html`
      <section class="stay">
        <h2>Dónde nos quedamos</h2>
        <span class="stay-art">${art('hotel')}</span>
        <p class="stay-name">${stay.title}</p>
        <p class="stay-place">${stay.place || 'Falta la dirección.'}</p>
        <p class="stay-place">Desde el día <span class="data">${stay.day}${stay.time && `, ${stay.time}`}</span></p>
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
        <a class="icon-btn" href="${mapsURL(stay.place)}" target="_blank" rel="noopener noreferrer" aria-label="Abrir alojamiento en Google Maps">${icon('map-pin')}</a>
      </div>`;
  }

  /* --- Clima y qué llevar --- */

  function forecastNote(day) {
    const w = weatherFor(day);
    const date = dayInfo(day).date;
    if (forecastStatus === 'error' && Lugares.inRange(date) && w?.source !== 'forecast') {
      return html`<p class="hint">No pudimos consultar el pronóstico. <button type="button" class="inline-btn" data-action="retry-forecast">Reintentar</button></p>`;
    }
    if (w?.source === 'forecast') {
      return html`<p class="hint">Pronóstico para ${w.city || 'la zona'} de <a href="https://open-meteo.com/" target="_blank" rel="noopener noreferrer">Open-Meteo</a>.</p>`;
    }
    if (forecastStatus === 'loading' && Lugares.inRange(date)) return html`<p class="hint">Consultando el pronóstico…</p>`;
    const source = w ? 'Temperatura de tu Excel. ' : '';
    if (date && date > X.addDays(today(), 15)) return html`<p class="hint">${source}El pronóstico aparece aquí unos 15 días antes.</p>`;
    return source && html`<p class="hint">${source}</p>`;
  }

  function weatherSummary(day) {
    const w = weatherFor(day);
    if (!w) return html`<p class="weather-none">Todavía sin datos del clima.</p>`;
    const facts = [
      w.source === 'forecast' && w.rain !== null && `Lluvia ${w.rain} %`,
      w.uv !== null && `UV ${Math.round(w.uv)}`,
      w.wind !== null && `Viento ${Math.round(w.wind)} km/h`,
    ].filter(Boolean);
    return html`
      <div class="weather-now">${art(w.icon)}
        <p class="data weather-temp">${w.max}°<span>${w.min}°</span></p>
        <p>${w.label}</p></div>
      ${facts.length > 0 && html`<p class="data weather-facts">${facts.map((f) => html`<span>${f}</span>`)}</p>`}`;
  }

  function weatherCard(day) {
    const { wear } = packFor(day);
    return html`
      <section class="weather">
        <h2>Clima y ropa</h2>
        ${weatherSummary(day)}
        ${wear.length > 0 && html`<ul class="wear">${wear.slice(0, 4).map((i) => html`<li>${icon(i.icon)} ${i.text}</li>`)}</ul>`}
        ${forecastNote(day)}
        <button type="button" class="link-btn" data-action="open-pack" data-value="${day}">Ver todo lo que hay que llevar</button>
      </section>`;
  }

  function packList(title, items, day) {
    return items.length > 0 && html`
      <h3>${title}</h3>
      <ul class="pack-list">${items.map((i) => {
        const key = `${day}:${i.id}`;
        return html`<li><label>
          <input type="checkbox" data-change="packed" data-id="${key}" data-key="pack-${key}" ${packedMap()[key] ? new Markup('checked') : ''}>
          <span class="pack-text">${i.text}<small>${i.why}</small></span>${icon(i.icon)}</label></li>`;
      })}</ul>`;
  }

  function packBody(day) {
    const { wear, carry } = packFor(day);
    if (!wear.length && !carry.length) return html`<p>Cuando haya pronóstico o planes para este día, aquí verás qué llevar.</p>`;
    return html`${packList('Ropa', wear, day)}${packList('Para la mochila', carry, day)}`;
  }

  function packView() {
    const d = dayInfo(state.day);
    return html`
      <div class="shell dash-grid pack-grid">
        <div class="sheet-page">
          <div class="day-head"><div>${dayHeading(d)}</div></div>
          ${packBody(d.n)}
        </div>
        <aside class="side" aria-label="Clima del día">
          <section class="weather"><h2>Clima</h2>${weatherSummary(d.n)}${forecastNote(d.n)}</section>
        </aside>
      </div>`;
  }

  /* --- Mapa del día --- */

  // Paradas del día sin repetir el mismo sitio seguido
  const dayPlaces = (day) => eventsOf(day).filter((e) => e.place).filter((e, i, list) => e.place !== list[i - 1]?.place);

  function routeURL(day) {
    const stops = dayPlaces(day).map((e) => e.place);
    if (stops.length < 2) return '';
    const params = new URLSearchParams({ api: 1, origin: stops[0], destination: stops[stops.length - 1] });
    if (stops.length > 2) params.set('waypoints', stops.slice(1, -1).slice(0, 9).join('|'));
    return `https://www.google.com/maps/dir/?${params}`;
  }

  function mapSection(day) {
    if (!dayPlaces(day).length) return '';
    const route = routeURL(day);
    const open = mapDay === day;
    return html`
      <div class="day-map">
        <div class="day-map-actions">
          <button type="button" class="btn btn-outline" data-action="toggle-map" data-key="toggle-map" aria-expanded="${String(open)}">${icon('map')} ${open ? 'Ocultar mapa' : 'Ver mapa del día'}</button>
          ${route && html`<a class="btn btn-outline" href="${route}" target="_blank" rel="noopener noreferrer">${icon('route')} Ruta en Google Maps</a>`}
        </div>
        ${open && html`<div id="map-slot" class="map-slot"><p id="map-status" role="status">Buscando los lugares en el mapa…</p></div>`}
      </div>`;
  }

  async function drawMap() {
    const slot = $('#map-slot');
    if (!slot) return;
    const day = mapDay;
    const stops = [];
    for (const [i, e] of dayPlaces(day).entries()) {
      const spot = await Lugares.locate(e.place).catch(() => null);
      if (spot) stops.push({ ...spot, title: e.title, number: i + 1 });
    }
    if (!slot.isConnected || mapDay !== day) return; // se repintó mientras se buscaba
    const status = $('#map-status');
    if (!stops.length) status.textContent = 'No encontramos estos lugares en el mapa. Prueba con la ruta en Google Maps.';
    else if (Lugares.showMap(slot, stops)) status.remove();
    else status.textContent = 'No se cargó el mapa. Revisa tu conexión y recarga la página.';
  }

  /* --- Diario --- */

  // Matasellos redondo con la ciudad y la fecha
  function postmark(city, date, id) {
    const name = city.toUpperCase().slice(0, 22);
    const size = name.length > 14 ? 9.5 : 12;
    const [, month, day] = date ? date.split('-') : [];
    return html`
      <svg class="postmark" viewBox="0 0 170 100" aria-hidden="true">
        <defs><path id="arc-${id}" d="M16 50a34 34 0 0 1 68 0"/></defs>
        <g fill="none" stroke="currentColor" stroke-width="2.5"><circle cx="50" cy="50" r="46"/><circle cx="50" cy="50" r="28"/>
          <path d="M98 32q9-7 18 0t18 0 18 0 18 0M100 50q9-7 18 0t18 0 18 0 16 0M98 68q9-7 18 0t18 0 18 0 18 0"/></g>
        <text fill="currentColor" font-size="${size}" font-weight="700" text-anchor="middle"><textPath href="#arc-${id}" startOffset="50%">${name}</textPath></text>
        ${date && html`<text class="data" x="50" y="55" fill="currentColor" font-size="15" font-weight="700" text-anchor="middle">${day}.${month}</text>`}
        <text class="data" x="50" y="90" fill="currentColor" font-size="9" font-weight="700" text-anchor="middle">${date ? date.slice(0, 4) : ''}</text>
      </svg>`;
  }

  function postcard(e, d) {
    const photo = photos.get(e.id);
    const city = Lugares.cityOf(state.trip, d.n) || e.place.split(',')[0] || state.trip.name;
    return html`
      <button type="button" class="postcard" data-action="open-photo" data-id="${e.id}" data-key="memory-${e.id}" aria-label="Abrir la postal de ${e.title}">
        <span class="postcard-photo"><img src="${photo.url}" alt=""></span>
        <span class="postcard-back">
          <span class="postcard-text"><strong>${e.title}</strong><span>${photo.caption || 'Toca para escribir un recuerdo'}</span></span>
          <span class="stamp">${art(Iconos.forEvent(e))}<span>${city}</span></span>
          ${postmark(city, d.date, e.id)}
        </span>
      </button>`;
  }

  function diaryView() {
    return html`<div class="shell diary">${diaryBody()}</div>`;
  }

  function diaryBody() {
    const days = state.trip.days.map((d) => ({ d, events: eventsOf(d.n).filter((e) => photos.has(e.id)) })).filter((x) => x.events.length);
    const waiting = state.trip.days.flatMap((d) => eventsOf(d.n)).filter((e) => doneMap()[e.id] && !photos.has(e.id));
    return html`
      ${!days.length && html`
        <div class="diary-empty">
          ${art('camara', 'art-big')}
          <h2>Tu diario empieza con el primer lugar</h2>
          <p>Marca una actividad como hecha y guarda una foto. Es una por lugar, así que elige la mejor.</p>
        </div>`}
      ${days.map(({ d, events }) => html`
        <section class="diary-day">
          <div class="diary-date">${dayHeading(d)}</div>
          <div class="diary-photos">${events.map((e) => {
            return postcard(e, d);
          })}</div>
        </section>`)}
      ${waiting.length > 0 && html`
        <section class="diary-waiting"><h2>Lugares sin foto</h2>
          <ul>${waiting.map((e) => html`<li><span>${e.title}</span><button type="button" class="btn btn-outline" data-action="pick-photo" data-id="${e.id}" data-key="photo-${e.id}">${icon('camera')} Añadir foto</button></li>`)}</ul></section>`}
      <p class="hint">Las fotos se guardan solo en este dispositivo y sin su ubicación. No se envían a la sala.</p>`;
  }

  /* --- Modo Accesible --- */

  const PANELS = [
    ['hoy', 'maleta', '¿Qué toca hoy?'],
    ['alojamiento', 'hotel', '¿Dónde nos quedamos?'],
    ['clima', 'sol-nube', '¿Cómo estará el clima?'],
    ['diario', 'camara', 'Fotos del viaje'],
  ];

  function accessibleView() {
    const wanted = state.panel === 'maleta' ? 'clima' : state.panel;
    const panel = PANELS.some(([id]) => id === wanted) ? wanted : 'hoy';
    const name = profile()?.name;
    const body = { hoy: planPanel, alojamiento: stayPanel, clima: weatherPanel, diario: () => html`<div class="diary">${diaryBody()}</div>` }[panel];
    return html`
      <div class="shell a-shell">
        ${backButton()}
        <h1 class="trip-title">${name ? `Hola, ${name}` : state.trip.name}</h1>
        <nav class="a-nav" aria-label="Secciones">
          ${PANELS.map(([id, i, label]) => html`<button type="button" class="a-tab" data-action="set-panel" data-value="${id}" data-key="panel-${id}" aria-pressed="${String(panel === id)}">${art(i)}<span>${label}</span></button>`)}
        </nav>
        <div class="view-body">${body()}</div>
        ${roomStrip()}
        ${tripFooter()}
      </div>`;
  }

  function dayStepper() {
    const { days } = state.trip;
    const i = days.findIndex((d) => d.n === state.day);
    const d = days[i];
    const city = Lugares.cityOf(state.trip, d.n);
    const step = (target, label, before, after) => html`
      <button type="button" class="btn btn-outline" data-action="set-day" data-value="${target?.n}" data-key="step-${label}" ${target ? '' : new Markup('disabled')}>${before && icon(before)} ${label} ${after && icon(after)}</button>`;
    return html`
      <div class="a-stepper">
        ${step(days[i - 1], 'Día anterior', 'chevron-left')}
        <h2 aria-live="polite">${d.date === today() ? 'Hoy, día' : 'Día'} ${d.n} de ${days.length}${city && `, ${city}`}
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
            <div class="a-event-head">${art(Iconos.forEvent(e))}
              <p class="a-time ${e.time ? 'data' : 'a-notime'}">${e.time || 'Sin hora fija'}</p></div>
            <h3>${e.title}</h3>
            ${e.place && html`<p class="a-line">${icon('map-pin')}<span>${e.place}</span></p>`}
            ${e.notes && html`<p class="a-line">${icon('info')}<span>${e.notes}</span></p>`}
            ${hoursLine(e)}
            <div class="a-actions">
              ${e.place && mapsLink(e.place, 'Cómo llegar', 'btn btn-navy')}
              <button type="button" class="btn btn-outline" data-action="toggle-done" data-id="${e.id}" data-key="done-${e.id}" aria-pressed="${String(isDone)}">${icon(isDone ? 'rotate-ccw' : 'check')} ${isDone ? 'Marcar pendiente' : 'Ya lo hicimos'}</button>
              ${(isDone || photos.has(e.id)) && html`<button type="button" class="btn btn-outline" data-action="${photos.has(e.id) ? 'open-photo' : 'pick-photo'}" data-id="${e.id}" data-key="photo-${e.id}">${icon('camera')} ${photos.has(e.id) ? 'Ver foto' : 'Añadir foto'}</button>`}
              ${canEdit() && html`<button type="button" class="btn btn-outline" data-action="edit-event" data-id="${e.id}" data-key="edit-${e.id}">${icon('pencil')} Cambiar</button>`}
            </div>
          </li>`;
      })}</ol>
      ${canEdit() && html`<button type="button" class="btn btn-navy a-wide" data-action="add-event" data-key="add-event">${icon('plus')} Añadir evento</button>`}` : emptyDay(state.day)}
      ${hoursCredit(state.day)}
      ${mapSection(state.day)}
      ${nearbyView(state.day)}`;
  }

  const stayPanel = () => html`${dayStepper()}${lodgingCard(state.day)}`;

  const weatherPanel = () => html`
    ${dayStepper()}
    <section class="weather">${weatherSummary(state.day)}${forecastNote(state.day)}</section>
    <section class="sheet-page">${packBody(state.day)}</section>`;

  /* --- Sala del grupo --- */

  const formatCode = (code) => `${code.slice(0, 4)} ${code.slice(4)}`;

  // Versión corta para la cabecera del modo Estándar
  function roomLine() {
    const { room } = state;
    if (!room) return html`<button type="button" class="btn btn-ghost" data-action="invite" data-key="create-room" ${roomBusy ? new Markup('disabled') : ''}>${icon('users')} ${roomBusy ? 'Creando código…' : 'Invitar al grupo'}</button>`;
    if (room.closed) return html`<p class="room-line">La sala se cerró. Ves la última copia guardada.</p>`;
    return html`
      <div class="room-line">
        <p>Sala <strong class="data room-code">${formatCode(room.code)}</strong>${room.pending && html`<span>Hay cambios por enviar.</span>`}</p>
        ${room.role === 'host' && html`
          <button type="button" class="link-btn" data-action="copy-invite" data-key="copy-invite">${icon('copy')} Copiar invitación</button>
          <button type="button" class="link-btn" data-action="close-room" data-key="close-room">${icon('lock')} Cerrar sala</button>`}
      </div>`;
  }

  function roomStrip() {
    const { room } = state;
    if (!room) return html`
      <section class="room" aria-label="Compartir el viaje">
        <p><strong>¿Viajas en grupo?</strong> Crea un código para que los demás vean este viaje. Se guardará en el servicio de salas hasta 30 días después del viaje.</p>
        <button type="button" class="btn btn-outline" data-action="invite" data-key="create-room" ${roomBusy ? new Markup('disabled') : ''}>${icon('users')} ${roomBusy ? 'Creando…' : 'Crear código'}</button>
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

  // Lo que reciben los invitados: sin edad ni género, solo el modo que le toca a cada persona
  const shareable = (trip) => ({
    ...trip, travelers: trip.travelers.map((p) => ({ id: p.id, name: p.name, mode: autoMode(p) })),
  });

  async function createRoom() {
    if (roomBusy) return;
    const tripId = state.trip.id;
    roomBusy = true;
    render();
    try {
      const sent = JSON.stringify(state.trip);
      const { code, token, version } = await Salas.create(shareable(state.trip));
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
      room.version = (await Salas.push(room, shareable(state.trip))).version;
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
    history.replaceState(snapshot(), '', location.pathname + location.search);
    if (state.trip) {
      if (state.room?.code !== code) toast('Ya tienes un viaje abierto. Sal de él para unirte a otro.');
      return;
    }
    screen = 'home';
    render();
    $('#join-code').value = formatCode(code);
    $('#join-submit').focus();
  }

  function confirmDialog(title, message, label, action, danger = true) {
    $('#confirm-title').textContent = title;
    $('#confirm-text').textContent = message;
    $('#confirm-ok').textContent = label;
    $('#confirm-ok').className = `btn ${danger ? 'btn-primary' : 'btn-navy'}`;
    onConfirm = action;
    $('#confirm-dialog').showModal();
  }

  function leaveTrip() {
    if (state.room?.role === 'host') Salas.close(state.room).catch(() => {}); // si falla, la sala caduca sola
    Diario.clear(state.trip.id).catch(() => {});
    forgetPhotos();
    Lugares.clearCache();
    Horarios.clearCache();
    hours.clear();
    mapDay = null;
    state = emptyState();
    screen = 'home';
    hideToast();
    try { localStorage.removeItem(STORAGE_KEY); } catch { /* almacenamiento bloqueado */ }
    showImportError('');
    resetHistory();
    transition(() => { render(); window.scrollTo(0, 0); }, 'atras');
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

  async function searchNearby() {
    const tripId = state.trip.id;
    const origin = searchOrigin(state.day);
    if (!origin || search.status === 'loading') return;
    search = { status: 'loading', message: '' };
    render();
    let message = '';
    try {
      const items = await Lugares.nearby(origin);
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
    $('#event-delete').hidden = !id;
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

  /* ---------- Fotos ---------- */

  let photoFor = null;

  function forgetPhotos() {
    for (const { url } of photos.values()) URL.revokeObjectURL(url);
    photos.clear();
  }

  function setPhoto(eventId, blob, caption) {
    const old = photos.get(eventId);
    if (old) URL.revokeObjectURL(old.url);
    photos.set(eventId, { blob, caption, url: URL.createObjectURL(blob) });
  }

  async function loadPhotos() {
    const tripId = state.trip?.id;
    if (!tripId) return;
    try {
      const saved = await Diario.list(tripId);
      if (state.trip?.id !== tripId) return;
      forgetPhotos();
      saved.forEach((p) => setPhoto(p.event, p.blob, p.caption));
      if (saved.length) render();
    } catch { /* sin almacenamiento de fotos, el resto sigue funcionando */ }
  }

  async function addPhoto(file) {
    const tripId = state.trip?.id;
    const eventId = photoFor;
    if (!file || !eventId || !tripId) return;
    try {
      const blob = await Diario.shrink(file);
      const caption = photos.get(eventId)?.caption || '';
      await Diario.save(tripId, eventId, blob, caption);
      if (state.trip?.id !== tripId) return;
      setPhoto(eventId, blob, caption);
      render();
      openPhoto(eventId);
    } catch (error) {
      toast(error instanceof DOMException ? 'No se pudo guardar la foto en este navegador.' : error.message);
    }
  }

  function openPhoto(eventId) {
    const photo = photos.get(eventId);
    const event = state.trip.events.find((e) => e.id === eventId);
    if (!photo || !event) return;
    photoFor = eventId;
    $('#photo-title').textContent = event.title;
    $('#photo-img').src = photo.url;
    $('#photo-img').alt = `Foto de ${event.title}`;
    $('#photo-form').elements.caption.value = photo.caption;
    if (!$('#photo-dialog').open) $('#photo-dialog').showModal();
  }

  async function submitPhoto(ev) {
    ev.preventDefault();
    const photo = photos.get(photoFor);
    const caption = ev.target.elements.caption.value.trim();
    try {
      await Diario.save(state.trip.id, photoFor, photo.blob, caption);
      photo.caption = caption;
      $('#photo-dialog').close();
      render();
    } catch {
      toast('No se pudo guardar en este navegador.');
    }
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
    mapDay = null;
    forgetPhotos();
    hideToast();
    save();
    resetHistory();
    transition(() => { render(); window.scrollTo(0, 0); }, 'adelante');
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
    'set-day': (el) => {
      const next = el.dataset.value === 'all' ? 'all' : Number(el.dataset.value);
      if (next === state.day) return;
      const dir = next === 'all' || state.day === 'all' ? 'funde' : next > state.day ? 'adelante' : 'atras';
      state.day = next;
      search.message = '';
      if (mapDay !== null) mapDay = next === 'all' ? null : next;
      save();
      transition(render, dir);
    },
    'set-panel': (el) => { if (el.dataset.value !== state.panel) go(() => { state.panel = el.dataset.value; }); },
    'open-pack': (el) => go(() => { state.panel = mode() === 'accesible' ? 'clima' : 'maleta'; state.day = Number(el.dataset.value); }),
    'go-back': goBack,
    'use-opening': (el) => {
      const e = state.trip.events.find((item) => item.id === el.dataset.id);
      if (!e) return;
      e.time = el.dataset.value;
      commitTrip();
      toast(`"${e.title}" quedó a las ${e.time}.`);
    },
    'toggle-map': () => { mapDay = mapDay === state.day ? null : state.day; render(); },
    'retry-forecast': () => { forecastStatus = 'idle'; render(); },
    'pick-photo': (el) => { photoFor = el.dataset.id; $('#photo-input').click(); },
    'open-photo': (el) => openPhoto(el.dataset.id),
    'change-photo': () => $('#photo-input').click(),
    'delete-photo': async () => {
      try {
        await Diario.remove(state.trip.id, photoFor);
        URL.revokeObjectURL(photos.get(photoFor)?.url);
        photos.delete(photoFor);
        $('#photo-dialog').close();
        render();
        toast('Foto eliminada.');
      } catch {
        toast('No se pudo eliminar la foto.');
      }
    },
    invite: () => confirmDialog('Invitar al grupo', 'Crearemos un código de 8 números para que los demás vean este viaje. El itinerario se guardará en el servicio de salas hasta 30 días después del viaje. Las edades y las fotos no se comparten.', 'Crear código', createRoom, false),
    'set-mode': (el) => switchMode(() => { state.modes[modeKey()] = el.dataset.value; }),
    'auto-mode': () => { $('[data-key="profile"]').focus(); switchMode(() => { delete state.modes[modeKey()]; }); },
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
    'delete-event': () => {
      const i = state.trip.events.findIndex((e) => e.id === editingId);
      if (i < 0) return;
      $('#event-dialog').close();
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
    'go-create': () => go(() => { screen = 'create'; }),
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
    'choose-profile': (el) => { $('#who-dialog').close(); switchMode(() => { state.profileId = el.dataset.id; }); },
    'confirm-ok': () => { $('#confirm-dialog').close(); onConfirm?.(); onConfirm = null; },
    reset: () => (canEdit()
      ? confirmDialog('¿Empezar con otro viaje?', `Se borrará de este navegador el viaje actual, con los eventos, personas y fotos que hayas añadido.${state.room ? ' También se cerrará la sala del grupo.' : ''} Tu archivo Excel no cambia.`, 'Borrar viaje', leaveTrip)
      : confirmDialog('¿Salir de este viaje?', 'Se quitará de este dispositivo, junto con tus fotos. Para volver necesitarás el código.', 'Salir', leaveTrip)),
  };

  document.addEventListener('click', (ev) => {
    const el = ev.target.closest('[data-action]');
    if (el) actions[el.dataset.action]?.(el);
  });

  document.addEventListener('change', (ev) => {
    if (ev.target.id === 'file-input') return importFiles([...ev.target.files]);
    if (ev.target.id === 'photo-input') {
      addPhoto(ev.target.files[0]);
      ev.target.value = '';
      return;
    }
    if (ev.target.dataset.change === 'packed') {
      const map = (state.packed[modeKey()] ||= {});
      if (ev.target.checked) map[ev.target.dataset.id] = true;
      else delete map[ev.target.dataset.id];
      return save();
    }
    if (ev.target.dataset.change !== 'profile') return;
    if (ev.target.value === '+') {
      ev.target.value = state.profileId || '';
      $('#person-form').reset();
      setError($('#person-form').elements.name, $('#person-error'), '');
      $('#person-dialog').showModal();
      return;
    }
    const { value } = ev.target;
    switchMode(() => { state.profileId = value || null; });
  });

  $('#event-form').addEventListener('submit', submitEvent);
  $('#person-form').addEventListener('submit', submitPerson);
  $('#photo-form').addEventListener('submit', submitPhoto);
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

  document.querySelectorAll('[data-art]').forEach((el) => { el.innerHTML = Iconos.svg(el.dataset.art); });
  // Tras recargar se conserva el punto del historial en el que se estaba
  if (typeof history.state?.depth === 'number') {
    place = { depth: history.state.depth, from: history.state.from };
    if (!state.trip && history.state.screen === 'create') screen = 'create';
  } else {
    history.replaceState(snapshot(), '');
  }
  render();
  loadPhotos();
  readInviteLink();
  syncRoom();
  setInterval(syncRoom, POLL_MS);
  document.addEventListener('visibilitychange', syncRoom);
  window.addEventListener('online', syncRoom);
  window.addEventListener('hashchange', readInviteLink);
})();
