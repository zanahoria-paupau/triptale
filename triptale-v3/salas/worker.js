/* Servicio de salas de TripTale (Cloudflare Workers + Durable Objects).

   POST   /salas          {trip}  crea la sala         -> {code, token, version}
   POST   /salas/unirse   {code}  entra con el código  -> {trip, token, version}
   GET    /salas?v=N      token   cambios desde N      -> 204 o {trip, version}
   PUT    /salas          {trip}  token de anfitrión   -> {version}
   DELETE /salas                  token de anfitrión   -> 204

   El código solo sirve para entrar. Después se usa un token aleatorio de 128 bits. */

import { DurableObject } from 'cloudflare:workers';

const CODE_DIGITS = 8;
const MAX_BYTES = 256 * 1024;
const DAY = 86400000;
const KEEP_AFTER_TRIP = 30 * DAY;
const MAX_LIFE = 365 * DAY;

const LIMITS = {
  join: { max: 10, window: 15 * 60000 }, // códigos fallidos por red
  create: { max: 10, window: 60 * 60000 },
};

const HEADERS = {
  'access-control-allow-origin': '*', // sin cookies: el acceso depende solo del token
  'access-control-allow-methods': 'GET, POST, PUT, DELETE',
  'access-control-allow-headers': 'authorization, content-type',
  'access-control-max-age': '86400',
  'cache-control': 'no-store',
  'x-content-type-options': 'nosniff',
};
const reply = (status, body) => (body === undefined
  ? new Response(null, { status, headers: HEADERS })
  : Response.json(body, { status, headers: HEADERS }));

const hex = (bytes) => [...bytes].map((b) => b.toString(16).padStart(2, '0')).join('');
const randomToken = () => hex(crypto.getRandomValues(new Uint8Array(16)));
const digest = async (s) => hex(new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s))));

function randomCode() {
  const range = 10 ** CODE_DIGITS;
  const limit = Math.floor(2 ** 32 / range) * range; // descarta el sobrante para no sesgar
  let n;
  do { [n] = crypto.getRandomValues(new Uint32Array(1)); } while (n >= limit);
  return String(n % range).padStart(CODE_DIGITS, '0');
}

// Una conexión IPv6 dispone de un /64 entero: se limita el bloque, no la dirección
function networkOf(request) {
  const ip = request.headers.get('cf-connecting-ip') || 'local';
  if (!ip.includes(':')) return ip;
  const [head, tail = ''] = ip.split('::');
  const left = head ? head.split(':') : [];
  const right = tail ? tail.split(':') : [];
  const full = ip.includes('::') ? [...left, ...Array(Math.max(0, 8 - left.length - right.length)).fill('0'), ...right] : left;
  return full.slice(0, 4).map((g) => g.toLowerCase().replace(/^0+(?=.)/, '')).join(':');
}

/* ---------- Límite de intentos por red ---------- */

export class Limite extends DurableObject {
  // Reserva el intento antes de comprobar nada, para que las ráfagas en paralelo también cuenten
  async take({ max, window }) {
    const now = Date.now();
    let slot = await this.ctx.storage.get('slot');
    if (!slot || slot.until <= now) {
      slot = { used: 0, until: now + window };
      await this.ctx.storage.setAlarm(slot.until);
    }
    if (slot.used >= max) return Math.ceil((slot.until - now) / 1000);
    slot.used++;
    await this.ctx.storage.put('slot', slot);
    return 0;
  }

  async refund() {
    const slot = await this.ctx.storage.get('slot');
    if (!slot?.used) return;
    slot.used--;
    await this.ctx.storage.put('slot', slot);
  }

  async alarm() { await this.ctx.storage.deleteAll(); }
}

/* ---------- Una sala por código ---------- */

export class Sala extends DurableObject {
  #lifetime(trip) {
    const dates = trip.days.map((d) => Date.parse(d?.date)).filter(Number.isFinite);
    const end = (dates.length ? Math.max(...dates) : Date.now() + 60 * DAY) + KEEP_AFTER_TRIP;
    return Math.min(Math.max(end, Date.now() + 7 * DAY), Date.now() + MAX_LIFE);
  }

  async #store(meta, trip) {
    await this.ctx.storage.transaction(async (tx) => {
      await tx.put('meta', meta);
      await tx.put('trip', JSON.stringify(trip));
    });
    await this.ctx.storage.setAlarm(this.#lifetime(trip));
  }

  async create(trip) {
    if (await this.ctx.storage.get('meta')) return null;
    const host = randomToken();
    // El token de invitado se guarda para entregarlo a quien entra con el código
    const meta = { host: await digest(host), guest: randomToken(), version: 1 };
    await this.#store(meta, trip);
    return { token: host, version: 1 };
  }

  async join() {
    const meta = await this.ctx.storage.get('meta');
    if (!meta) return null;
    return { trip: JSON.parse(await this.ctx.storage.get('trip')), token: meta.guest, version: meta.version };
  }

  async #role(secret) {
    const meta = await this.ctx.storage.get('meta');
    if (!meta) return {};
    const hash = await digest(secret);
    if (hash === meta.host) return { meta, role: 'host' };
    return hash === await digest(meta.guest) ? { meta, role: 'guest' } : {};
  }

  async read(secret, since) {
    const { meta, role } = await this.#role(secret);
    if (!role) return null;
    if (meta.version === since) return { version: since };
    return { trip: JSON.parse(await this.ctx.storage.get('trip')), version: meta.version };
  }

  async write(secret, trip) {
    const { meta, role } = await this.#role(secret);
    if (role !== 'host') return null;
    meta.version++;
    await this.#store(meta, trip);
    return { version: meta.version };
  }

  async close(secret) {
    const { role } = await this.#role(secret);
    if (role !== 'host') return false;
    await this.alarm();
    return true;
  }

  async alarm() {
    await this.ctx.storage.deleteAlarm();
    await this.ctx.storage.deleteAll();
  }
}

/* ---------- Entrada HTTP ---------- */

async function readBody(request) {
  if (Number(request.headers.get('content-length')) > MAX_BYTES) return null;
  const buffer = await request.arrayBuffer();
  if (buffer.byteLength > MAX_BYTES) return null;
  try { return JSON.parse(new TextDecoder().decode(buffer)); } catch { return null; }
}

function validTrip(body) {
  const t = body?.trip;
  const ok = t && [t.days, t.events, t.travelers].every(Array.isArray)
    && t.days.length > 0 && t.days.length <= 400 && t.events.length <= 2000 && t.travelers.length <= 50;
  if (!ok) return null;
  // De cada persona solo se guarda lo necesario: ni edad ni género, aunque lleguen
  const travelers = t.travelers.map((p) => ({ id: p?.id, name: p?.name, mode: p?.mode }));
  return { id: t.id, name: t.name, example: t.example, days: t.days, events: t.events, travelers };
}

export default {
  async fetch(request, env) {
    if (request.method === 'OPTIONS') return reply(204);
    const { pathname, searchParams } = new URL(request.url);
    const route = `${request.method} ${pathname}`;
    const limiter = (kind) => env.LIMITE.getByName(`${kind}:${networkOf(request)}`);

    if (route === 'POST /salas') {
      const trip = validTrip(await readBody(request));
      if (!trip) return reply(400, { error: 'invalid' });
      const retry = await limiter('create').take(LIMITS.create);
      if (retry) return reply(429, { error: 'limit', retry });
      for (let i = 0; i < 5; i++) {
        const code = randomCode();
        const room = await env.SALA.getByName(code).create(trip);
        if (room) return reply(201, { code, version: room.version, token: `${code}.${room.token}` });
      }
      return reply(503, { error: 'busy' });
    }

    if (route === 'POST /salas/unirse') {
      const code = String((await readBody(request))?.code ?? '');
      if (!/^\d{8}$/.test(code)) return reply(400, { error: 'invalid' });
      const limit = limiter('join');
      const retry = await limit.take(LIMITS.join);
      if (retry) return reply(429, { error: 'limit', retry });
      const room = await env.SALA.getByName(code).join();
      if (!room) return reply(404, { error: 'not-found' });
      await limit.refund(); // solo cuentan los fallos
      return reply(200, { ...room, token: `${code}.${room.token}` });
    }

    if (pathname === '/salas') {
      // La misma respuesta si la sala no existe o el token no vale: no revela qué códigos existen
      const [, code, secret] = (request.headers.get('authorization') || '').match(/^Bearer (\d{8})\.([0-9a-f]{32})$/) || [];
      if (!code) return reply(401, { error: 'closed' });
      const room = env.SALA.getByName(code);
      if (request.method === 'GET') {
        const result = await room.read(secret, Number(searchParams.get('v')));
        if (!result) return reply(401, { error: 'closed' });
        return result.trip ? reply(200, result) : reply(204);
      }
      if (request.method === 'PUT') {
        const trip = validTrip(await readBody(request));
        if (!trip) return reply(400, { error: 'invalid' });
        const result = await room.write(secret, trip);
        return result ? reply(200, result) : reply(401, { error: 'closed' });
      }
      if (request.method === 'DELETE') return await room.close(secret) ? reply(204) : reply(401, { error: 'closed' });
    }
    return reply(404, { error: 'route' });
  },
};
