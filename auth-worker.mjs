import { insertAuditEvents, listAuditEvents, recordServerFailure, validateClientEvents } from './audit-service.mjs';
import { listGameOptions, listGames } from './games-service.mjs';
import { deleteGame, getGame, saveGame } from './game-entry-service.mjs';
import { listPlayerStats } from './stats-service.mjs';
import { listDecks } from './decks-service.mjs';
import { ScryfallError, autocompleteCardNames, fetchCardRulings, fetchCommanderSelection, fetchKeywordCatalog, fetchKeywordReminder } from './commanders-service.mjs';
import { listCommanderStats, listRankings, setCommanderPower } from './rankings-service.mjs';
import { createCustomRecord, listRecords, saveRecord } from './records-service.mjs';
import { deleteDraftResult, fetchDraftSets, listDraftResults, saveDraftResult } from './drafts-service.mjs';

const SESSION_COOKIE = 'commander_identity';
const SESSION_SECONDS = 365 * 24 * 60 * 60;
const MAX_BODY_BYTES = 4096;
const ADMIN_USERNAME = 'baily';
const ADMIN_PASSWORD_ITERATIONS = 600000;
const ADMIN_VERIFIER_MESSAGE = 'commander-admin-password-v1';
const encoder = new TextEncoder();
const decoder = new TextDecoder();

function json(body, status = 200, headers = {}) {
  return Response.json(body, { status, headers: { 'Cache-Control': 'no-store', ...headers } });
}

function base64url(bytes) {
  return btoa(String.fromCharCode(...bytes)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

function fromBase64url(value) {
  if (!/^[A-Za-z0-9_-]+$/.test(value)) throw new Error('Invalid session encoding');
  const text = atob(value.replace(/-/g, '+').replace(/_/g, '/'));
  return Uint8Array.from(text, (character) => character.charCodeAt(0));
}

function loadConfig(env) {
  if (typeof env.SESSION_SECRET !== 'string' || encoder.encode(env.SESSION_SECRET).length < 32) {
    throw new Error('SESSION_SECRET must contain at least 32 bytes');
  }
  if (typeof env.AUTH_PLAYERS_BASE64 !== 'string') throw new Error('AUTH_PLAYERS_BASE64 is required');
  const players = JSON.parse(decoder.decode(fromBase64url(env.AUTH_PLAYERS_BASE64)));
  if (!Array.isArray(players) || !players.length) throw new Error('AUTH_PLAYERS_BASE64 must contain players');
  const usernames = new Set();
  for (const player of players) {
    if (!player || typeof player.username !== 'string' || !player.username
      || player.username !== player.username.toLowerCase()
      || typeof player.displayName !== 'string' || !player.displayName.trim()
      || usernames.has(player.username)) {
      throw new Error('AUTH_PLAYERS_BASE64 contains an invalid or duplicate username');
    }
    usernames.add(player.username);
  }
  return players;
}

async function signingKey(secret) {
  return crypto.subtle.importKey('raw', encoder.encode(secret), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign', 'verify']);
}

async function adminVersion(env) {
  if (!env.ADMIN_PASSWORD_SALT && !env.ADMIN_PASSWORD_VERIFIER) return null;
  if (typeof env.ADMIN_PASSWORD_SALT !== 'string' || typeof env.ADMIN_PASSWORD_VERIFIER !== 'string'
    || fromBase64url(env.ADMIN_PASSWORD_SALT).length !== 16
    || fromBase64url(env.ADMIN_PASSWORD_VERIFIER).length !== 32) {
    throw new Error('Invalid administrator password configuration');
  }
  const signature = await crypto.subtle.sign(
    'HMAC',
    await signingKey(env.SESSION_SECRET),
    encoder.encode(`admin-v1:${env.ADMIN_PASSWORD_SALT}:${env.ADMIN_PASSWORD_VERIFIER}`),
  );
  return base64url(new Uint8Array(signature));
}

async function verifyAdminPassword(password, env) {
  const passwordKey = await crypto.subtle.importKey('raw', encoder.encode(password), 'PBKDF2', false, ['deriveKey']);
  const key = await crypto.subtle.deriveKey(
    { name: 'PBKDF2', salt: fromBase64url(env.ADMIN_PASSWORD_SALT), iterations: ADMIN_PASSWORD_ITERATIONS, hash: 'SHA-256' },
    passwordKey, { name: 'HMAC', hash: 'SHA-256', length: 256 }, false, ['verify'],
  );
  return crypto.subtle.verify('HMAC', key, fromBase64url(env.ADMIN_PASSWORD_VERIFIER), encoder.encode(ADMIN_VERIFIER_MESSAGE));
}

async function createSession(username, env, version) {
  const payload = base64url(encoder.encode(JSON.stringify({
    username, expires: Date.now() + SESSION_SECONDS * 1000,
    ...(username === ADMIN_USERNAME ? { adminVersion: version } : {}),
  })));
  const signature = await crypto.subtle.sign('HMAC', await signingKey(env.SESSION_SECRET), encoder.encode(payload));
  return `${payload}.${base64url(new Uint8Array(signature))}`;
}

async function readSession(request, players, env) {
  const cookie = (request.headers.get('Cookie') || '').split(';')
    .map((part) => part.trim())
    .find((part) => part.startsWith(`${SESSION_COOKIE}=`));
  if (!cookie || cookie.length > 4096) return null;
  const parts = cookie.slice(SESSION_COOKIE.length + 1).split('.');
  if (parts.length !== 2) return null;
  let payload;
  try {
    const valid = await crypto.subtle.verify('HMAC', await signingKey(env.SESSION_SECRET), fromBase64url(parts[1]), encoder.encode(parts[0]));
    if (!valid) return null;
    payload = JSON.parse(decoder.decode(fromBase64url(parts[0])));
    if (typeof payload.username !== 'string' || !Number.isSafeInteger(payload.expires) || payload.expires <= Date.now()) return null;
  } catch (error) {
    if (error instanceof SyntaxError || error instanceof TypeError || error instanceof DOMException || error.message === 'Invalid session encoding') return null;
    throw error;
  }
  const player = players.find((entry) => entry.username === payload.username);
  if (!player) return null;
  if (player.username === ADMIN_USERNAME) {
    const version = await adminVersion(env);
    if (!version || payload.adminVersion !== version) return null;
  }
  return { ...player, isAdmin: player.username === ADMIN_USERNAME };
}

function cookieValue(request, value, maxAge) {
  const secure = new URL(request.url).protocol === 'https:' ? '; Secure' : '';
  return `${SESSION_COOKIE}=${value}; Path=/; HttpOnly; SameSite=Lax; Max-Age=${maxAge}${secure}`;
}

async function readJsonBody(request, maxBytes = MAX_BODY_BYTES) {
  if (!request.body) return null;
  const reader = request.body.getReader();
  const chunks = [];
  let length = 0;
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    length += value.length;
    if (length > maxBytes) {
      await reader.cancel();
      return null;
    }
    chunks.push(value);
  }
  const bytes = new Uint8Array(length);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.length;
  }
  try {
    return JSON.parse(decoder.decode(bytes));
  } catch (error) {
    if (error instanceof SyntaxError) return null;
    throw error;
  }
}

async function handleRequest(request, env, context) {
    const url = new URL(request.url);
    let path;
    try {
      const decodedPath = decodeURIComponent(url.pathname).replace(/\\/g, '/').replace(/\/+/g, '/');
      path = new URL(decodedPath, url.origin).pathname.toLowerCase();
    } catch (error) {
      if (error instanceof URIError) return json({ error: 'Invalid URL.' }, 400);
      throw error;
    }
    const isAdminPage = path === '/admin-logs' || path.startsWith('/admin-logs/') || path.startsWith('/admin-logs.html');
    const isAuthPath = ['/api/auth/session', '/api/auth/login', '/api/auth/logout'].includes(url.pathname);
    const isAuditWrite = url.pathname === '/api/audit/events';
    const isAuditRead = url.pathname === '/api/admin/audit';
    const isGameRead = ['/api/games', '/api/games/options', '/api/stats/players', '/api/stats/rankings', '/api/stats/commanders', '/api/decks', '/api/games/detail'].includes(url.pathname);
    const isGameWrite = url.pathname === '/api/games' && (request.method === 'POST' || request.method === 'PUT' || request.method === 'DELETE');
    const isPowerWrite = url.pathname === '/api/commanders/power';
    const isCardLookup = ['/api/commanders', '/api/keywords', '/api/keywords/reminder', '/api/commander-image', '/api/cards/autocomplete', '/api/cards/rulings'].includes(url.pathname);
    const isRecords = url.pathname === '/api/records';
    const isDrafts = url.pathname === '/api/drafts' || url.pathname === '/api/drafts/sets';
    if (!isAdminPage && !isAuthPath && !isAuditWrite && !isAuditRead && !isGameRead && !isGameWrite && !isPowerWrite && !isCardLookup && !isRecords && !isDrafts) return env.ASSETS.fetch(request);
    try {
      const players = loadConfig(env);
      if (isDrafts) {
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (url.pathname === '/api/drafts/sets') {
          if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
          try {
            return json({ sets: await fetchDraftSets() }, 200, { 'Cache-Control': 'private, max-age=3600' });
          } catch (error) {
            if (!(error instanceof ScryfallError)) throw error;
            return json({ error: error.message }, 502);
          }
        }
        if (request.method === 'GET') return json(await listDraftResults(env.GAMES_DB));
        if (request.method !== 'POST' && request.method !== 'DELETE') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET, POST, DELETE' });
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        if (request.method === 'DELETE') {
          if (!player.isAdmin) return json({ error: 'Administrator login required.' }, 403);
          return await deleteDraftResult(env.GAMES_DB, url.searchParams.get('id') || '')
            ? json({ ok: true }) : json({ error: 'Draft result not found.' }, 404);
        }
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) return json({ error: 'Expected JSON.' }, 415);
        const body = await readJsonBody(request);
        const importId = typeof body?.legacyId === 'string' && body.legacyId.length <= 200 ? body.legacyId : '';
        const id = await saveDraftResult(env.GAMES_DB, body, { importId });
        return id ? json({ ok: true, id }, 201) : json({ error: 'Invalid draft result.' }, 400);
      }
      if (isCardLookup) {
        if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (url.pathname === '/api/commander-image') {
          let target;
          try { target = new URL(url.searchParams.get('url') || ''); } catch { target = null; }
          if (!target || target.protocol !== 'https:' || target.hostname !== 'cards.scryfall.io') return json({ error: 'Invalid image URL.' }, 400);
          let upstream;
          try {
            upstream = await fetch(target.toString(), { headers: { 'User-Agent': 'CommanderTracker/1.0', Accept: 'image/*' } });
          } catch {
            return json({ error: 'Image unavailable.' }, 502);
          }
          if (!upstream.ok) return json({ error: 'Image unavailable.' }, 502);
          return new Response(upstream.body, { status: 200, headers: {
            'Content-Type': upstream.headers.get('Content-Type') || 'image/jpeg',
            'Cache-Control': 'private, max-age=86400',
          } });
        }
        try {
          if (url.pathname === '/api/keywords') return json(await fetchKeywordCatalog(), 200, { 'Cache-Control': 'private, max-age=3600' });
          if (url.pathname === '/api/keywords/reminder') return json(await fetchKeywordReminder(url.searchParams.get('name')), 200, { 'Cache-Control': 'private, max-age=86400' });
          if (url.pathname === '/api/cards/autocomplete') return json(await autocompleteCardNames(url.searchParams.get('q')), 200, { 'Cache-Control': 'private, max-age=3600' });
          if (url.pathname === '/api/cards/rulings') return json(await fetchCardRulings(url.searchParams.get('name')), 200, { 'Cache-Control': 'private, max-age=3600' });
          const selection = await fetchCommanderSelection({
            mode: url.searchParams.get('mode'),
            identity: url.searchParams.get('identity'),
            keywords: url.searchParams.getAll('keyword'),
          });
          return json(selection, 200, { 'Cache-Control': 'private, no-store' });
        } catch (error) {
          if (isDrafts) {
            console.error('Draft service error:', error);
            return json({ error: 'Draft results are unavailable.' }, 503);
          }
          if (!(error instanceof ScryfallError)) throw error;
          return json({ error: error.message }, 502);
        }
      }
      if (isAuditRead) {
        if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
        const player = await readSession(request, players, env);
        if (!player?.isAdmin) return json({ error: 'Administrator login required.' }, 403);
        const result = await listAuditEvents(env.AUDIT_DB, url.searchParams);
        return result ? json(result) : json({ error: 'Invalid log filters.' }, 400);
      }
      if (url.pathname === '/api/commanders/power') {
        if (request.method !== 'PUT') return json({ error: 'Method not allowed.' }, 405, { Allow: 'PUT' });
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) {
          return json({ error: 'Expected JSON.' }, 415);
        }
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        const body = await readJsonBody(request, 2048);
        const power = body?.power === null ? null : body?.power;
        return await setCommanderPower(env.GAMES_DB, body?.commander, power)
          ? json({ ok: true }, 200, { 'Cache-Control': 'no-store' })
          : json({ error: 'Invalid commander power level.' }, 400);
      }
      if (isRecords) {
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (request.method === 'GET') return json(await listRecords(env.GAMES_DB), 200, { 'Cache-Control': 'private, no-store' });
        if (request.method !== 'PUT' && request.method !== 'POST') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET, PUT, POST' });
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) {
          return json({ error: 'Expected JSON.' }, 415);
        }
        const body = await readJsonBody(request, 4096);
        if (request.method === 'PUT') {
          return await saveRecord(env.GAMES_DB, body)
            ? json({ ok: true }, 200, { 'Cache-Control': 'no-store' })
            : json({ error: 'Invalid record.' }, 400);
        }
        const id = await createCustomRecord(env.GAMES_DB, body);
        return id ? json({ ok: true, id }, 201, { 'Cache-Control': 'no-store' }) : json({ error: 'Invalid record.' }, 400);
      }
      if (isGameWrite) {
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        if (request.method === 'DELETE') {
          const player = await readSession(request, players, env);
          if (!player?.isAdmin) return json({ error: 'Administrator login required.' }, 403);
          return await deleteGame(env.GAMES_DB, url.searchParams.get('id') || '')
            ? json({ ok: true }, 200, { 'Cache-Control': 'no-store' })
            : json({ error: 'Game not found.' }, 404);
        }
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) {
          return json({ error: 'Expected JSON.' }, 415);
        }
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        const body = await readJsonBody(request, 32768);
        if (!body || typeof body !== 'object') return json({ error: 'Invalid game.' }, 400);
        const result = await saveGame(env.GAMES_DB, body, { existingId: request.method === 'PUT' ? String(body.id || '') : '' });
        if (result.error) return json({ error: result.error }, result.status || 400);
        return json({ ok: true, id: result.id }, request.method === 'POST' ? 201 : 200, { 'Cache-Control': 'no-store' });
      }
      if (isGameRead) {
        if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (url.pathname === '/api/games/detail') {
          const game = await getGame(env.GAMES_DB, url.searchParams.get('id') || '');
          return game ? json(game, 200, { 'Cache-Control': 'private, no-store' }) : json({ error: 'Game not found.' }, 404);
        }
        if (url.pathname === '/api/stats/players') return json(await listPlayerStats(env.GAMES_DB), 200, { 'Cache-Control': 'private, no-store' });
        if (url.pathname === '/api/decks') return json(await listDecks(env.GAMES_DB), 200, { 'Cache-Control': 'private, no-store' });
        if (url.pathname === '/api/stats/commanders') return json(await listCommanderStats(env.GAMES_DB), 200, { 'Cache-Control': 'private, no-store' });
        if (url.pathname === '/api/stats/rankings') return json(await listRankings(env.GAMES_DB), 200, { 'Cache-Control': 'private, no-store' });
        if (url.pathname === '/api/games/options') return json(await listGameOptions(env.GAMES_DB), 200, { 'Cache-Control': 'private, no-store' });
        const result = await listGames(env.GAMES_DB, url.searchParams);
        return result ? json(result, 200, { 'Cache-Control': 'private, no-store' }) : json({ error: 'Invalid game filters.' }, 400);
      }
      if (isAuditWrite) {
        if (request.method !== 'POST') return json({ error: 'Method not allowed.' }, 405, { Allow: 'POST' });
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) {
          return json({ error: 'Expected JSON.' }, 415);
        }
        const body = await readJsonBody(request, 32768);
        const player = await readSession(request, players, env);
        const events = validateClientEvents(body?.events, player);
        if (!events) return json({ error: 'Invalid audit events.' }, 400);
        await insertAuditEvents(env.AUDIT_DB, events);
        return json({ accepted: body.events.map((event) => event.id) });
      }
      if (isAdminPage) {
        const player = await readSession(request, players, env);
        if (!player?.isAdmin) {
          return new Response('Administrator login required. Return to the app and sign in.', {
            status: 403, headers: { 'Content-Type': 'text/plain; charset=utf-8', 'Cache-Control': 'no-store' },
          });
        }
        const response = await env.ASSETS.fetch(request);
        const headers = new Headers(response.headers);
        headers.set('Cache-Control', 'private, no-store');
        return new Response(response.body, { status: response.status, statusText: response.statusText, headers });
      }
      if (url.pathname === '/api/auth/session' && request.method === 'GET') {
        const player = await readSession(request, players, env);
        return json({ user: player ? { username: player.username, displayName: player.displayName, isAdmin: player.isAdmin } : null });
      }
      if (request.method !== 'POST' || url.pathname === '/api/auth/session') {
        return json({ error: 'Method not allowed.' }, 405, { Allow: url.pathname === '/api/auth/session' ? 'GET' : 'POST' });
      }
      if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
      if (url.pathname === '/api/auth/logout') {
        return json({ user: null }, 200, { 'Set-Cookie': cookieValue(request, '', 0) });
      }
      if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) {
        return json({ error: 'Expected JSON.' }, 415);
      }
      const body = await readJsonBody(request);
      const username = typeof body?.username === 'string' ? body.username.trim().toLowerCase() : '';
      const password = typeof body?.password === 'string' ? body.password : '';
      const player = players.find((entry) => entry.username === username);
      if (player) context.attemptedUsername = player.username;
      let version = null;
      if (player?.username === ADMIN_USERNAME) {
        version = await adminVersion(env);
        if (!version) return json({ error: 'Administrator password is not configured. Run npm run auth:admin-password.' }, 503);
      }
      const validPassword = player && (version
        ? await verifyAdminPassword(password, env)
        : password === `commander-${username}`);
      if (!validPassword) {
        return json({ error: 'Invalid username or password.' }, 401);
      }
      const session = await createSession(player.username, env, version);
      return json({ user: { username: player.username, displayName: player.displayName, isAdmin: Boolean(version) } }, 200, {
        'Set-Cookie': cookieValue(request, session, SESSION_SECONDS),
      });
    } catch (error) {
      if (isRecords) return json({ error: 'Records are unavailable.' }, 503);
      console.error(isGameRead ? 'Game history error:' : isAuditRead || isAuditWrite ? 'Audit service error:' : 'Identity service error:', error);
      if (isGameRead || isGameWrite) return json({ error: 'Game history is unavailable.' }, 503);
      return json({ error: isAuditRead || isAuditWrite ? 'Audit service is unavailable.' : 'Login service is unavailable.' }, 503);
    }
}

export default {
  async fetch(request, env) {
    let response;
    const context = {};
    try {
      response = await handleRequest(request, env, context);
    } catch (error) {
      console.error('Request failed:', error);
      response = json({ error: 'Request failed.' }, 500);
    }
    if (response.status < 400) return response;
    let player = null;
    try {
      player = await readSession(request, loadConfig(env), env);
    } catch (error) {
      console.error('Unable to identify failed request:', error);
    }
    try {
      await recordServerFailure(env.AUDIT_DB, request, response.status, player, context.attemptedUsername);
      return response;
    } catch (error) {
      console.error('Unable to record request failure:', error);
      const headers = new Headers(response.headers);
      headers.set('X-Audit-Status', 'unavailable');
      return new Response(response.body, { status: response.status, statusText: response.statusText, headers });
    }
  },
}

