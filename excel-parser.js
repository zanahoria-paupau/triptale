/* TripTale: lectura de .xlsx/.csv, plantilla descargable y viaje de ejemplo.
   Expone window.TripTaleExcel. Depende de SheetJS (window.XLSX). */
(function () {
  'use strict';

  const MAX_BYTES = 5 * 1024 * 1024;
  const MAX_ROWS = 2000;
  const MAX_COLS = 40;

  const CATEGORIES = ['Turismo', 'Comida', 'Transporte', 'Alojamiento', 'Naturaleza', 'Ocio', 'Compras', 'Otro'];

  const ITINERARY_HEADERS = ['Día', 'Fecha', 'Hora', 'Actividad', 'Categoría', 'Lugar/Dirección', 'Temperatura_C', 'Notas'];
  const TRAVELER_HEADERS = ['Nombre', 'Edad', 'Género'];

  // Nombres de columna aceptados, ya normalizados (sin acentos, minúsculas, sin símbolos)
  const ALIASES = {
    dia: ['dia', 'dias', 'n dia', 'day'],
    fecha: ['fecha', 'date'],
    hora: ['hora', 'hora inicio', 'horario', 'time'],
    actividad: ['actividad', 'evento', 'titulo', 'plan', 'activity'],
    categoria: ['categoria', 'tipo', 'category'],
    lugar: ['lugar direccion', 'lugar', 'ubicacion', 'sitio', 'place'],
    direccion: ['direccion', 'address'],
    temperatura: ['temperatura c', 'temperatura', 'temp', 'temp c', 'clima'],
    notas: ['notas', 'nota', 'observaciones', 'comentarios', 'notes'],
    nombre: ['nombre', 'viajero', 'persona', 'name'],
    edad: ['edad', 'age'],
    genero: ['genero', 'sexo', 'gender'],
  };

  const CATEGORY_ALIASES = {
    Alojamiento: ['alojamiento', 'hotel', 'hospedaje', 'hostal', 'airbnb', 'check in'],
    Comida: ['comida', 'restaurante', 'desayuno', 'almuerzo', 'cena', 'gastronomia', 'cafe'],
    Transporte: ['transporte', 'traslado', 'vuelo', 'tren', 'bus', 'taxi', 'metro'],
    Turismo: ['turismo', 'visita', 'museo', 'cultura', 'monumento', 'tour'],
    Naturaleza: ['naturaleza', 'parque', 'playa', 'senderismo', 'aire libre'],
    Ocio: ['ocio', 'espectaculo', 'fiesta', 'entretenimiento', 'concierto'],
    Compras: ['compras', 'tienda', 'mercado', 'shopping'],
    Otro: ['otro', 'otros', 'libre'],
  };

  const MONTHS = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];

  /* ---------- Utilidades ---------- */

  const pad = (n) => String(n).padStart(2, '0');
  const text = (v, max) => String(v ?? '').trim().replace(/\s+/g, ' ').slice(0, max);
  const normalize = (v) => String(v ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();

  let counter = 0;
  const uid = (prefix) => `${prefix}-${Date.now().toString(36)}-${(counter++).toString(36)}`;

  const isoFromUTC = (d) => d.toISOString().slice(0, 10);
  const toLocalISO = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;

  function addDays(iso, n) {
    const d = new Date(`${iso}T00:00:00Z`);
    d.setUTCDate(d.getUTCDate() + n);
    return isoFromUTC(d);
  }
  const daysBetween = (a, b) => Math.round((Date.parse(b) - Date.parse(a)) / 86400000);

  function buildISO(y, m, d) {
    if (y < 100) y += 2000;
    if (y < 1990 || y > 2100) return null;
    const date = new Date(Date.UTC(y, m - 1, d));
    return date.getUTCMonth() === m - 1 && date.getUTCDate() === d ? isoFromUTC(date) : null;
  }

  /* ---------- Conversión de celdas ---------- */

  function parseDate(value, date1904) {
    if (value === '' || value == null) return null;
    const raw = String(value).trim();
    // Número de serie de Excel (también si llega como texto desde un CSV)
    if (typeof value === 'number' || /^\d{5}(\.\d+)?$/.test(raw)) {
      const serial = Math.floor(Number(raw)) + (date1904 ? 1462 : 0);
      return serial > 32000 && serial < 73500 ? isoFromUTC(new Date((serial - 25569) * 86400000)) : null;
    }
    let m = raw.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
    if (m) return buildISO(+m[1], +m[2], +m[3]);
    m = raw.match(/(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
    // Orden día/mes/año; si solo tiene sentido al revés, se acepta mes/día/año
    if (m) return buildISO(+m[3], +m[2], +m[1]) || buildISO(+m[3], +m[1], +m[2]);
    m = normalize(raw).match(/(\d{1,2}) (?:de )?([a-z]{3,})(?: (?:de |del )?(\d{4}))?/);
    if (m) {
      const month = MONTHS.indexOf(m[2].slice(0, 3));
      if (month >= 0) return buildISO(m[3] ? +m[3] : new Date().getFullYear(), month + 1, +m[1]);
    }
    return null;
  }

  function parseTime(value) {
    if (value === '' || value == null) return null;
    let h;
    let min;
    const raw = String(value).trim();
    if (typeof value === 'number' || /^\d*\.\d{3,}$/.test(raw)) {
      const n = Number(raw);
      if (n >= 1 && n < 24) { // 9 -> 09:00, 14.3 -> 14:30
        h = Math.floor(n);
        min = Math.round((n - h) * 100);
      } else { // fracción de día
        const total = Math.round((n - Math.floor(n)) * 1440) % 1440;
        h = Math.floor(total / 60);
        min = total % 60;
      }
    } else {
      const m = raw.toLowerCase().match(/^(\d{1,2})(?:\s*[:.h]\s*(\d{2}))?(?::\d{2})?\s*(?:h|hs|hrs)?\s*([ap])?/);
      if (!m) return null;
      h = +m[1];
      min = +(m[2] || 0);
      if (m[3] === 'p' && h < 12) h += 12;
      if (m[3] === 'a' && h === 12) h = 0;
    }
    return h < 24 && min < 60 ? `${pad(h)}:${pad(min)}` : null;
  }

  function parseNumber(value, min, max) {
    const m = String(value ?? '').replace(',', '.').match(/-?\d+(\.\d+)?/);
    const n = m ? Number(m[0]) : NaN;
    return n >= min && n <= max ? n : null;
  }

  function parseCategory(value) {
    const key = normalize(value);
    if (!key) return 'Otro';
    for (const [name, words] of Object.entries(CATEGORY_ALIASES)) {
      if (words.some((w) => ` ${key} `.includes(` ${w} `))) return name;
    }
    return text(value, 30);
  }

  /* ---------- Hojas ---------- */

  function sheetRows(ws) {
    if (!ws || !ws['!ref']) return [];
    const range = XLSX.utils.decode_range(ws['!ref']);
    range.s.r = 0;
    range.s.c = 0;
    range.e.c = Math.min(range.e.c, MAX_COLS - 1);
    range.e.r = Math.min(range.e.r, MAX_ROWS + 20);
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true, range });
  }

  // Busca la fila de encabezados en las primeras 15 filas y decide qué contiene la hoja
  function detectTable(rows) {
    for (let r = 0; r < Math.min(rows.length, 15); r++) {
      const cols = {};
      rows[r].forEach((cell, c) => {
        const key = normalize(cell);
        const field = Object.keys(ALIASES).find((f) => ALIASES[f].includes(key));
        if (field && !(field in cols)) cols[field] = c;
      });
      if ('actividad' in cols && ('dia' in cols || 'fecha' in cols)) return { kind: 'itinerary', header: r, cols };
      if ('nombre' in cols && ('edad' in cols || 'genero' in cols)) return { kind: 'travelers', header: r, cols };
    }
    return null;
  }

  function readItinerary(rows, table, date1904, warnings) {
    const events = [];
    let last = { day: null, date: null };
    for (let r = table.header + 1; r < rows.length; r++) {
      const cell = (f) => (f in table.cols ? rows[r][table.cols[f]] ?? '' : '');
      if (rows[r].every((v) => String(v).trim() === '')) continue;
      if (events.length >= MAX_ROWS) {
        warnings.push(`Solo se importaron las primeras ${MAX_ROWS} actividades.`);
        break;
      }

      const place = [text(cell('lugar'), 160), text(cell('direccion'), 160)].filter(Boolean).join(', ').slice(0, 240);
      const title = text(cell('actividad'), 140) || place;
      if (!title) {
        warnings.push(`Fila ${r + 1}: sin actividad, se omitió.`);
        continue;
      }

      let day = parseNumber(cell('dia'), 1, 366);
      day = day === null ? null : Math.floor(day);
      let date = parseDate(cell('fecha'), date1904);
      if (String(cell('fecha')).trim() && !date) warnings.push(`Fila ${r + 1}: no se entendió la fecha "${text(cell('fecha'), 30)}".`);
      // Celdas combinadas o vacías: heredan el día de la fila anterior
      if (day === null && !date) ({ day, date } = last);
      last = { day, date };

      const time = parseTime(cell('hora'));
      if (String(cell('hora')).trim() && !time) warnings.push(`Fila ${r + 1}: no se entendió la hora "${text(cell('hora'), 30)}".`);

      events.push({
        id: uid('e'), day, date, time, title, place,
        category: parseCategory(cell('categoria')),
        temp: parseNumber(cell('temperatura'), -60, 60),
        notes: text(cell('notas'), 600),
      });
    }
    return events;
  }

  function readTravelers(rows, table) {
    return rows.slice(table.header + 1).map((row) => {
      const cell = (f) => (f in table.cols ? row[table.cols[f]] ?? '' : '');
      const age = parseNumber(cell('edad'), 0, 120);
      return {
        id: uid('p'),
        name: text(cell('nombre'), 60),
        age: age === null ? null : Math.floor(age),
        gender: text(cell('genero'), 30),
      };
    }).filter((p) => p.name).slice(0, 50);
  }

  // Da a cada actividad un número de día y a cada día su fecha
  function resolveDays(events) {
    const dates = events.map((e) => e.date).filter(Boolean).sort();
    const anchor = events.find((e) => e.day && e.date);
    const dayOne = anchor ? addDays(anchor.date, 1 - anchor.day) : dates[0] || null;
    const byDay = new Map();
    for (const e of events) {
      if (!e.day) e.day = e.date && dayOne ? Math.max(1, daysBetween(dayOne, e.date) + 1) : 1;
      if (!byDay.get(e.day)) byDay.set(e.day, e.date || null);
      delete e.date;
    }
    return [...byDay].sort((a, b) => a[0] - b[0])
      .map(([n, date]) => ({ n, date: date || (dayOne ? addDays(dayOne, n - 1) : null) }));
  }

  /* ---------- API: leer archivos ---------- */

  function decodeCSV(buffer) {
    // Excel en español suele guardar CSV en Windows-1252, no en UTF-8
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(buffer);
    } catch {
      return new TextDecoder('windows-1252').decode(buffer);
    }
  }

  async function readWorkbook(file) {
    const isCSV = /\.csv$/i.test(file.name);
    if (!isCSV && !/\.xlsx$/i.test(file.name)) throw new Error(`"${file.name}" no es un archivo .xlsx ni .csv.`);
    if (file.size > MAX_BYTES) throw new Error(`"${file.name}" pesa más de 5 MB.`);
    const buffer = await file.arrayBuffer();
    // raw evita que un CSV con 05/03/2026 se lea como 3 de mayo
    const options = { sheetRows: MAX_ROWS + 20, cellFormula: false, cellHTML: false };
    try {
      return isCSV
        ? XLSX.read(decodeCSV(buffer).replace(/^\uFEFF/, ''), { ...options, type: 'string', raw: true })
        : XLSX.read(buffer, { ...options, type: 'array' });
    } catch {
      throw new Error(`No se pudo leer "${file.name}". Puede estar dañado o protegido con contraseña.`);
    }
  }

  async function parseFiles(fileList) {
    if (!window.XLSX) throw new Error('No se cargó el lector de Excel. Revisa tu conexión y recarga la página.');
    const files = [...fileList];
    const warnings = [];
    let events = [];
    let travelers = [];
    let tripName = '';

    for (const file of files) {
      const wb = await readWorkbook(file);
      const date1904 = Boolean(wb.Workbook?.WBProps?.date1904);
      for (const name of wb.SheetNames) {
        const rows = sheetRows(wb.Sheets[name]);
        const table = detectTable(rows);
        if (table?.kind === 'itinerary') {
          events = events.concat(readItinerary(rows, table, date1904, warnings));
          tripName ||= text(file.name.replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' '), 80);
        } else if (table?.kind === 'travelers') {
          travelers = travelers.concat(readTravelers(rows, table));
        }
      }
    }

    if (!events.length) {
      throw new Error('No encontramos actividades. La hoja necesita las columnas Actividad y Día o Fecha. Descarga la plantilla para ver el formato.');
    }
    return { trip: { id: uid('t'), name: tripName, example: false, days: resolveDays(events), events, travelers }, warnings };
  }

  /* ---------- API: viaje de ejemplo ---------- */

  // [día, hora, actividad, categoría, lugar, temperatura, notas]
  const EXAMPLE_ROWS = [
    [1, '11:00', 'Llegada y traslado al hotel', 'Transporte', 'Aeropuerto Internacional Benito Juárez, Ciudad de México', 21, 'Taxi autorizado dentro de la terminal.'],
    [1, '13:00', 'Hotel Downtown México', 'Alojamiento', 'Isabel la Católica 30, Centro Histórico, Ciudad de México', 23, 'Registro de entrada. Reserva a nombre de Carlos.'],
    [1, '14:30', 'Comida en Café de Tacuba', 'Comida', 'Tacuba 28, Centro Histórico, Ciudad de México', 24, ''],
    [1, '17:00', 'Paseo por el Zócalo y la Catedral', 'Turismo', 'Plaza de la Constitución, Centro Histórico, Ciudad de México', 20, 'Terreno plano, con bancas para descansar.'],
    [2, '09:30', 'Museo Nacional de Antropología', 'Turismo', 'Av. Paseo de la Reforma s/n, Polanco, Ciudad de México', 16, 'Calcular unas tres horas.'],
    [2, '13:30', 'Comida en Polanco', 'Comida', 'Av. Presidente Masaryk, Polanco, Ciudad de México', 23, ''],
    [2, '16:00', 'Lago y bosque de Chapultepec', 'Naturaleza', 'Bosque de Chapultepec, Ciudad de México', 22, 'Posible lluvia por la tarde.'],
    [3, '10:00', 'Museo Frida Kahlo', 'Turismo', 'Londres 247, Del Carmen, Coyoacán, Ciudad de México', 17, 'Comprar las entradas con antelación.'],
    [3, '13:00', 'Mercado de Coyoacán', 'Comida', 'Ignacio Allende s/n, Del Carmen, Coyoacán, Ciudad de México', 25, 'Probar las tostadas.'],
    [3, '16:30', 'Trajineras en Xochimilco', 'Ocio', 'Embarcadero Nuevo Nativitas, Xochimilco, Ciudad de México', 24, 'Acordar el precio por hora antes de subir.'],
    [4, '08:00', 'Pirámides de Teotihuacán', 'Turismo', 'Zona Arqueológica de Teotihuacán, Estado de México', 11, 'Hay mucho sol y poca sombra a mediodía.'],
    [4, '14:00', 'Compras en La Ciudadela', 'Compras', 'Balderas s/n, Centro, Ciudad de México', 26, 'Artesanías.'],
    [4, '19:00', 'Traslado al aeropuerto', 'Transporte', 'Aeropuerto Internacional Benito Juárez, Ciudad de México', 18, ''],
  ];
  const EXAMPLE_PEOPLE = [['Paula', 18, 'Femenino'], ['Carlos', 64, 'Masculino'], ['Marta', 61, 'Femenino'], ['Diego', 32, 'Masculino']];

  // [días en que queda cerca del plan, tipo, nombre, dirección, descripción]
  const EXAMPLE_PLACES = [
    [[1, 4], 'food', 'Azul Histórico', 'Isabel la Católica 30, Centro Histórico, Ciudad de México', 'Cocina mexicana en un patio arbolado'],
    [[1, 4], 'food', 'Churrería El Moro', 'Eje Central Lázaro Cárdenas 42, Centro, Ciudad de México', 'Churros y chocolate caliente'],
    [[1, 4], 'place', 'Palacio de Bellas Artes', 'Av. Juárez s/n, Centro Histórico, Ciudad de México', 'Murales y vitral histórico'],
    [[1, 4], 'place', 'Museo del Templo Mayor', 'Seminario 8, Centro Histórico, Ciudad de México', 'Restos del gran templo mexica'],
    [[2], 'food', 'El Bajío Polanco', 'Alejandro Dumas 7, Polanco, Ciudad de México', 'Cocina tradicional de Veracruz y el Bajío'],
    [[2], 'food', 'Pujol', 'Tennyson 133, Polanco, Ciudad de México', 'Alta cocina mexicana, requiere reserva'],
    [[2], 'place', 'Castillo de Chapultepec', 'Bosque de Chapultepec, Ciudad de México', 'Museo de Historia con vistas a la ciudad'],
    [[2], 'place', 'Museo Tamayo', 'Paseo de la Reforma 51, Bosque de Chapultepec, Ciudad de México', 'Arte contemporáneo'],
    [[3], 'food', 'Los Danzantes', 'Jardín Centenario 12, Coyoacán, Ciudad de México', 'Cocina oaxaqueña frente al jardín'],
    [[3], 'food', 'Café El Jarocho', 'Cuauhtémoc 134, Coyoacán, Ciudad de México', 'Café para llevar, clásico del barrio'],
    [[3], 'place', 'Jardín Centenario', 'Jardín Centenario, Coyoacán, Ciudad de México', 'Fuente de los Coyotes y terrazas'],
    [[3], 'place', 'Museo Casa de León Trotsky', 'Av. Río Churubusco 410, Coyoacán, Ciudad de México', 'Casa histórica con jardín'],
  ];

  function exampleTrip() {
    const start = toLocalISO(new Date()); // empieza hoy para que "¿Qué toca hoy?" tenga respuesta
    return {
      id: uid('t'), name: 'Ciudad de México en 4 días', example: true,
      days: [1, 2, 3, 4].map((n) => ({ n, date: addDays(start, n - 1) })),
      events: EXAMPLE_ROWS.map(([day, time, title, category, place, temp, notes]) =>
        ({ id: uid('e'), day, time, title, category, place, temp, notes })),
      travelers: EXAMPLE_PEOPLE.map(([name, age, gender]) => ({ id: uid('p'), name, age, gender })),
    };
  }

  const examplePlaces = (day) => EXAMPLE_PLACES.filter(([days]) => days.includes(day))
    .map(([, kind, name, place, detail]) => ({ kind, name, place, detail }));

  /* ---------- API: plantilla ---------- */

  function downloadTemplate() {
    if (!window.XLSX) throw new Error('No se cargó el generador de Excel. Revisa tu conexión y recarga la página.');
    const start = toLocalISO(new Date());
    const serial = (iso) => Date.parse(iso) / 86400000 + 25569;
    const fraction = (hhmm) => (Number(hhmm.slice(0, 2)) * 60 + Number(hhmm.slice(3))) / 1440;

    // Fechas y horas reales de Excel, con formato visible
    const itinerary = XLSX.utils.aoa_to_sheet([
      ITINERARY_HEADERS,
      ...EXAMPLE_ROWS.slice(0, 7).map(([day, time, title, category, place, temp, notes]) => [
        day,
        { t: 'n', v: serial(addDays(start, day - 1)), z: 'dd/mm/yyyy' },
        { t: 'n', v: fraction(time), z: 'hh:mm' },
        title, category, place, temp, notes,
      ]),
    ]);
    itinerary['!cols'] = [6, 12, 8, 36, 14, 58, 15, 44].map((wch) => ({ wch }));

    const travelers = XLSX.utils.aoa_to_sheet([TRAVELER_HEADERS, ...EXAMPLE_PEOPLE]);
    travelers['!cols'] = [18, 8, 14].map((wch) => ({ wch }));

    const help = XLSX.utils.aoa_to_sheet([
      ['Cómo llenar la plantilla'],
      ['1. Sustituye las filas de ejemplo de las hojas Itinerario y Viajeros por las tuyas.'],
      ['2. Fecha en formato día/mes/año y hora en formato 24 h, por ejemplo 14:30.'],
      [`3. Categorías: ${CATEGORIES.join(', ')}.`],
      ['4. Usa la categoría Alojamiento con su dirección para llenar la tarjeta "Dónde nos quedamos".'],
      ['5. Temperatura_C es la temperatura esperada a esa hora, solo el número.'],
      ['6. Las personas de 60 años o más abren la app en modo Accesible.'],
    ]);
    help['!cols'] = [{ wch: 96 }];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, itinerary, 'Itinerario');
    XLSX.utils.book_append_sheet(wb, travelers, 'Viajeros');
    XLSX.utils.book_append_sheet(wb, help, 'Instrucciones');
    XLSX.writeFile(wb, 'TripTale_plantilla.xlsx');
  }

  window.TripTaleExcel = { CATEGORIES, parseFiles, downloadTemplate, exampleTrip, examplePlaces, addDays, toLocalISO, normalize, uid };
})();
