/* TripTale: resumen del clima y qué llevar cada día. Expone window.TripTaleMaleta. */
(function () {
  'use strict';

  const X = window.TripTaleExcel;

  // Códigos meteorológicos de la OMM, agrupados
  function sky(code) {
    if (code === 0) return ['sun', 'Despejado'];
    if (code <= 2) return ['cloud-sun', 'Algo de nubes'];
    if (code === 3) return ['cloud', 'Nublado'];
    if (code <= 48) return ['cloud-fog', 'Niebla'];
    if (code <= 57) return ['cloud-drizzle', 'Llovizna'];
    if ((code >= 71 && code <= 77) || code === 85 || code === 86) return ['snowflake', 'Nieve'];
    if (code >= 95) return ['cloud-lightning', 'Tormenta'];
    return ['cloud-rain', 'Lluvia'];
  }

  // Usa el pronóstico si lo hay; si no, las temperaturas del Excel
  function weather(events, forecast) {
    if (forecast) {
      const [icon, label] = sky(forecast.code);
      return { ...forecast, icon, label, source: 'forecast' };
    }
    const temps = events.map((e) => e.temp).filter((t) => t !== null);
    if (!temps.length) return null;
    const max = Math.max(...temps);
    const wet = events.some((e) => /lluvi|llov|chubasc|tormenta/.test(X.normalize(e.notes)));
    return {
      max, min: Math.min(...temps), rain: wet ? 60 : null, uv: null, wind: null, source: 'excel',
      icon: wet ? 'cloud-rain' : max >= 20 ? 'sun' : 'cloud-sun',
      label: wet ? 'Posible lluvia' : max >= 28 ? 'Caluroso' : max >= 20 ? 'Templado' : max >= 12 ? 'Fresco' : 'Frío',
    };
  }

  function clothes(w) {
    if (!w) return [];
    const out = [];
    if (w.max >= 28) out.push(['shirt', 'Ropa ligera y transpirable', `Máxima de ${w.max}°`]);
    else if (w.max >= 20) out.push(['shirt', 'Manga corta o camisa ligera', `Máxima de ${w.max}°`]);
    else if (w.max >= 12) out.push(['shirt', 'Manga larga y pantalón largo', `Máxima de ${w.max}°`]);
    else out.push(['snowflake', 'Abrigo y calzado cerrado', `Máxima de ${w.max}°`]);
    if (w.max >= 12 && w.min < 12) out.push(['layers', 'Chaqueta', `Baja hasta ${w.min}°`]);
    else if (w.max >= 12 && (w.min < 17 || w.max - w.min >= 9)) out.push(['layers', 'Suéter o chaqueta ligera', `Baja hasta ${w.min}°`]);
    if (w.rain >= 40) out.push(['umbrella', 'Impermeable o paraguas', w.source === 'forecast' ? `${w.rain} % de lluvia` : 'Posible lluvia']);
    if (w.wind >= 35) out.push(['wind', 'Cortavientos', `Viento de ${Math.round(w.wind)} km/h`]);
    if (w.uv >= 6 || (w.uv === null && w.max >= 28)) out.push(['sun', 'Gorra, gafas y protector solar', w.uv === null ? 'Sol fuerte' : `Índice UV de ${Math.round(w.uv)}`]);
    return out;
  }

  // [actividades a las que aplica, ropa, otras cosas]
  const PLANS = [
    [/playa|beach|piscina|\bcay\b|snorkel|buceo|altamar/, [['waves', 'Traje de baño y sandalias']], [['droplets', 'Toalla y protector solar']]],
    [/kingdom|disney (?!lookout|castaway)|universal|parque tematico|epcot|zoologico/, [], [['battery-charging', 'Batería externa'], ['cup-soda', 'Botella de agua']]],
    [/vuelo|aeropuerto|embarque|frontera/, [], [['id-card', 'Pasaporte y documentos del viaje']]],
    [/carro|coche|\bauto\b|^ruta/, [], [['car', 'Licencia de conducir'], ['cable', 'Cargador para el carro']]],
    [/compras|outlet|mercado/, [], [['shopping-bag', 'Bolsa plegable']]],
    [/senderismo|montana|volcan|caminata/, [['footprints', 'Botas de montaña']], [['cup-soda', 'Botella de agua']]],
  ];
  const WALKING = /turismo|naturaleza|compras|kingdom|disney|parque|museo|paseo/;

  function pack(events, w) {
    const wear = clothes(w);
    const carry = [];
    const add = (list, [icon, text], why) => { if (!list.some((i) => i[1] === text)) list.push([icon, text, why]); };
    for (const e of events) {
      const about = `${X.normalize(e.title)} ${X.normalize(e.category)}`;
      for (const [match, clothing, things] of PLANS) {
        if (!match.test(about)) continue;
        clothing.forEach((i) => add(wear, i, e.title));
        things.forEach((i) => add(carry, i, e.title));
      }
      if (WALKING.test(about) && !/playa|beach|piscina/.test(about)) add(wear, ['footprints', 'Zapatos cómodos'], e.title);
    }
    const item = ([icon, text, why]) => ({ id: X.normalize(text), icon, text, why });
    return { wear: wear.map(item), carry: carry.map(item) };
  }

  window.TripTaleMaleta = { weather, pack };
})();
