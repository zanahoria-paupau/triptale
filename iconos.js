/* TripTale: iconos propios en los colores de la marca. Expone window.TripTaleIconos.
   Son textos fijos escritos aquí: nunca llevan datos del viaje. */
(function () {
  'use strict';

  const X = window.TripTaleExcel;
  const N = 'var(--navy)';
  const T = 'var(--terracotta)';
  const R = 'var(--accent)';
  const C = 'var(--cream)';

  const SUN = `<circle cx="24" cy="24" r="9" fill="${T}"/><path d="M24 5v5M24 38v5M5 24h5M38 24h5M10.5 10.5l3.5 3.5M34 34l3.5 3.5M37.5 10.5L34 14M14 34l-3.5 3.5" stroke="${R}" stroke-width="3.5" stroke-linecap="round"/>`;
  const CLOUD = `<path d="M14 33a8 8 0 0 1-.5-16A12 12 0 0 1 36 19a7 7 0 0 1-1 14z" fill="${N}"/>`;
  const LOW_CLOUD = `<path d="M14 28a8 8 0 0 1-.5-16A12 12 0 0 1 36 14a7 7 0 0 1-1 14z" fill="${N}"/>`;

  const ART = {
    avion: `<path d="M3 23L45 5 17 29z" fill="${T}"/><path d="M45 5L17 29v14l7-10z" fill="${N}"/><path d="M45 5L24 33l13 7z" fill="${R}"/>`,
    barco: `<path d="M27 8h7v11h-7z" fill="${R}"/><path d="M11 18h26v12H11z" fill="${C}" stroke="${N}" stroke-width="2"/><path d="M16 24h3M22.5 24h3M29 24h3" stroke="${N}" stroke-width="3"/><path d="M4 29h40l-6 11H10z" fill="${N}"/><path d="M4 44q5-4 10 0t10 0 10 0 10 0" fill="none" stroke="${T}" stroke-width="2.5"/>`,
    carro: `<path d="M4 28l6-2 5-10h18l7 10 4 2v9H4z" fill="${R}"/><path d="M17.5 19h6v7h-9.5zM26 19h5.5l5 7H26z" fill="${C}"/><circle cx="14" cy="37" r="5" fill="${N}"/><circle cx="35" cy="37" r="5" fill="${N}"/><path d="M4 31h5" stroke="${T}" stroke-width="3"/>`,
    playa: `<path d="M24 22v21" stroke="${N}" stroke-width="3"/><path d="M5 25a19 19 0 0 1 38 0z" fill="${T}"/><path d="M17 25a7 19 0 0 1 14 0z" fill="${R}"/><path d="M7 43h34" stroke="${N}" stroke-width="3" stroke-linecap="round"/>`,
    parque: `<path d="M6 20h9v22H6zM33 20h9v22h-9zM18 16h12v26H18z" fill="${N}"/><path d="M4.5 20l6-11 6 11zM31.5 20l6-11 6 11zM16 16l8-13 8 13z" fill="${R}"/><path d="M15 27h18v15H15z" fill="${T}"/><path d="M20.5 42v-7a3.5 3.5 0 0 1 7 0v7z" fill="${N}"/>`,
    comida: `<circle cx="24" cy="24" r="13" fill="${C}" stroke="${N}" stroke-width="2"/><circle cx="24" cy="24" r="7" fill="${T}"/><path d="M5 8v9a3 3 0 0 0 6 0V8M8 8v33" fill="none" stroke="${N}" stroke-width="2.5"/><path d="M41 41V8q-5 5-4 17h4" fill="${R}" stroke="${R}" stroke-width="2"/>`,
    compras: `<path d="M9 16h30l3 27H6z" fill="${T}"/><path d="M17 21v-7a7 7 0 0 1 14 0v7" fill="none" stroke="${N}" stroke-width="3"/><path d="M7.5 32h33L42 43H6z" fill="${R}"/>`,
    hotel: `<path d="M5 10v32M43 27v15" stroke="${N}" stroke-width="4"/><path d="M5 27h38v9H5z" fill="${N}"/><path d="M20 19h16a7 7 0 0 1 7 8H20z" fill="${R}"/><path d="M8 20h10v7H8z" fill="${T}"/>`,
    museo: `<path d="M4 18L24 6l20 12z" fill="${N}"/><path d="M9 21h5v14H9zM21.5 21h5v14h-5zM34 21h5v14h-5z" fill="${T}"/><path d="M5 37h38v5H5z" fill="${N}"/><circle cx="24" cy="13.5" r="2.5" fill="${R}"/>`,
    naturaleza: `<circle cx="36" cy="13" r="6" fill="${R}"/><path d="M2 41l16-26 16 26z" fill="${N}"/><path d="M22 41l12-18 12 18z" fill="${T}"/><path d="M18 15l5 8-5 3-5-3z" fill="${C}"/>`,
    ocio: `<path d="M4 14h40v7a3.5 3.5 0 0 0 0 7v7H4v-7a3.5 3.5 0 0 0 0-7z" fill="${R}"/><path d="M31 15v20" stroke="${C}" stroke-width="2.5" stroke-dasharray="3 3"/><path d="M17 18l2 4.5 5 .5-3.7 3.2 1.1 4.8-4.4-2.6-4.4 2.6 1.1-4.8L10 23l5-.5z" fill="${C}"/>`,
    bus: `<path d="M7 9h34v28H7z" fill="${N}"/><path d="M11 13h11v10H11zM26 13h11v10H26z" fill="${C}"/><path d="M7 27h34v4H7z" fill="${T}"/><circle cx="15" cy="38" r="4" fill="${R}"/><circle cx="33" cy="38" r="4" fill="${R}"/>`,
    lugar: `<path d="M24 44S9 29 9 19a15 15 0 0 1 30 0c0 10-15 25-15 25z" fill="${R}"/><circle cx="24" cy="19" r="6" fill="${C}"/>`,
    camara: `<path d="M16 12l3-5h10l3 5z" fill="${T}"/><path d="M4 12h40v28H4z" fill="${N}"/><circle cx="24" cy="26" r="9" fill="${C}"/><circle cx="24" cy="26" r="5.5" fill="${R}"/><path d="M35 17h5" stroke="${T}" stroke-width="3"/>`,
    maleta: `<path d="M17 14V7h14v7" fill="none" stroke="${N}" stroke-width="3.5"/><path d="M4 14h40v27H4z" fill="${N}"/><path d="M11 14h6v27h-6zM31 14h6v27h-6z" fill="${T}"/><path d="M21 25h6v5h-6z" fill="${C}"/>`,
    sol: SUN,
    'sol-nube': `<g transform="translate(8 -7) scale(.8)">${SUN}</g><g transform="translate(-3 9)">${CLOUD}</g>`,
    nube: CLOUD,
    niebla: `${LOW_CLOUD}<path d="M8 34h30M14 40h28" stroke="${T}" stroke-width="3.5" stroke-linecap="round"/>`,
    lluvia: `${LOW_CLOUD}<path d="M15 33l-3 8M25 33l-3 8M35 33l-3 8" stroke="${R}" stroke-width="3.5" stroke-linecap="round"/>`,
    tormenta: `${LOW_CLOUD}<path d="M26 24l-9 11h6l-3 10 11-13h-6l4-8z" fill="${R}"/>`,
    nieve: `${LOW_CLOUD}<g fill="${T}"><circle cx="14" cy="35" r="2.5"/><circle cx="24" cy="40" r="2.5"/><circle cx="34" cy="35" r="2.5"/></g>`,
  };

  const BY_CATEGORY = {
    Turismo: 'museo', Comida: 'comida', Transporte: 'bus', Alojamiento: 'hotel', Naturaleza: 'naturaleza', Ocio: 'ocio', Compras: 'compras',
  };

  // Un vuelo puede venir en el título o, si es un traslado, en las notas ("hora del vuelo")
  function isFlight(e) {
    const title = X.normalize(e.title);
    return /\b(vuelo|vuelos|avion|flight)\b/.test(title)
      || (e.category === 'Transporte' && /\bvuelo\b/.test(X.normalize(e.notes)) && !/carro|coche|auto|taxi|traslado/.test(title));
  }

  function forEvent(e) {
    const title = X.normalize(e.title);
    if (isFlight(e)) return 'avion';
    if (/crucero|barco|ferry|embarque|altamar/.test(title)) return 'barco';
    if (e.category === 'Transporte' && /carro|coche|\bauto\b|taxi|\bruta\b/.test(title)) return 'carro';
    if (/playa|beach|piscina|\bcay\b/.test(title)) return 'playa';
    if (/kingdom|disney|universal|epcot|parque tematico/.test(title)) return 'parque';
    return BY_CATEGORY[e.category] || 'lugar';
  }

  const svg = (name, cls = '') =>
    `<svg class="art ${cls}" viewBox="0 0 48 48" aria-hidden="true" focusable="false">${ART[name] || ART.lugar}</svg>`;

  window.TripTaleIconos = { svg, forEvent };
})();
