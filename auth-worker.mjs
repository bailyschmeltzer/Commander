import { insertAuditEvents, listAuditEvents, recordServerFailure, recordServerSuccess, validateClientEvents } from './audit-service.mjs';
import { listGameOptions, listGames } from './games-service.mjs';
import { deleteGame, getGameForEdit, listDeletedGames, restoreDeletedGame, saveGame } from './game-entry-service.mjs';
import { listPlayerStats } from './stats-service.mjs';
import { listDecks } from './decks-service.mjs';
import { deleteDeck, listDeckHistory, listDeletedDecks, readDeck, readDeckHistory, restoreDeckHistory, restoreDeletedDeck, saveDeck, transferDeck } from './deck-storage-service.mjs';
import { fetchCommanderBanList, fetchDeckArts, fetchDeckCard, fetchDeckCollection, searchDeckRecommendations, searchDeckTokens } from './deck-cards-service.mjs';
import { ScryfallError, autocompleteCardNames, fetchCardRulings, fetchCommanderSelection, fetchKeywordCatalog, fetchKeywordReminder, lookupCardName } from './commanders-service.mjs';
import { catalogCardName, catalogCardRulings, catalogCommanderBanList, catalogDeckArts, catalogDeckCard, catalogDeckCollection, catalogDraftSets, catalogFlickerRecommendations, catalogKeywordCatalog, catalogListStatus, catalogTokenCard } from './scryfall-catalog-service.mjs';
import { listCommanderStats, listHeadToHead, listRankings, setCommanderPower } from './rankings-service.mjs';
import { createCustomRecord, listRecords, saveRecord } from './records-service.mjs';
import { deleteDraftResult, fetchDraftSets, listDraftResults, saveDraftResult } from './drafts-service.mjs';
import { finishLiveGame, readLiveGame, validateLiveCommanders, writeLiveGame } from './live-game-service.mjs';
import { listAuthPlayers, registerGamePlayers } from './auth-players-service.mjs';
import { purgeExpiredRecovery } from './recovery-service.mjs';

const SESSION_COOKIE = 'commander_identity';
const SESSION_SECONDS = 2147483647;
const MAX_BODY_BYTES = 4096;
const ADMIN_USERNAME = 'baily';
const LEGACY_PASSWORD_ITERATIONS = 600000;
const FAST_VERIFIER_PREFIX = 'fast1:';
const ADMIN_VERIFIER_MESSAGE = 'commander-admin-password-v1';
const PASSWORD_VERIFIER_MESSAGE = 'commander-user-password-v1';
const encoder = new TextEncoder();
const decoder = new TextDecoder();

function json(body, status = 200, headers = {}) {
  return Response.json(body, { status, headers: { 'Cache-Control': 'no-store', ...headers } });
}

async function cachedCardResponse(request, load) {
  const cache = globalThis.caches?.default;
  if (!cache) return load((fetchData) => fetchData());
  const key = new URL(request.url);
  key.pathname = `/__card_cache${key.pathname}`;
  let cached;
  if (request.method === 'GET') {
    try {
      cached = await cache.match(key.toString());
    } catch (error) {
      console.error('Card cache read failed:', error);
    }
  }
  if (cached) {
    const headers = new Headers(cached.headers);
    headers.set('Cache-Control', 'no-store');
    return new Response(cached.body, { status: cached.status, headers });
  }
  const upstream = async (fetchData) => {
    const cooldownKey = new URL('/__card_cache/scryfall-cooldown', request.url).toString();
    try {
      if (await cache.match(cooldownKey)) {
        throw new ScryfallError('Scryfall is rate-limiting requests. Wait 30 seconds before trying again.', 429);
      }
    } catch (error) {
      if (error instanceof ScryfallError) throw error;
      console.error('Card cache cooldown read failed:', error);
    }
    try {
      return await fetchData();
    } catch (error) {
      if (error instanceof ScryfallError && error.upstreamStatus === 429) {
        try {
          await cache.put(cooldownKey, new Response('rate-limited', { headers: { 'Cache-Control': 'public, max-age=30' } }));
        } catch (cacheError) {
          console.error('Card cache cooldown write failed:', cacheError);
        }
      }
      throw error;
    }
  };
  const response = await load(upstream);
  if (request.method === 'GET' && response.status === 200) {
    const headers = new Headers(response.headers);
    headers.set('Cache-Control', 'public, max-age=86400');
    try {
      await cache.put(key.toString(), new Response(response.clone().body, { status: response.status, headers }));
    } catch (error) {
      console.error('Card cache write failed:', error);
    }
  }
  return response;
}

function scryfallErrorResponse(error, context) {
  context.upstreamStatus = error.upstreamStatus;
  return error.upstreamStatus === 429
    ? json({ error: error.message }, 429, { 'Retry-After': '30' })
    : json({ error: error.message }, 502);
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

function verifierBytes(verifier) {
  return fromBase64url(verifier.startsWith(FAST_VERIFIER_PREFIX) ? verifier.slice(FAST_VERIFIER_PREFIX.length) : verifier);
}

async function fastPasswordKey(salt, usages) {
  return crypto.subtle.importKey('raw', salt, { name: 'HMAC', hash: 'SHA-256' }, false, usages);
}

function fastPasswordMessage(message, password) {
  return encoder.encode(`${message}\0${password}`);
}

async function makeFastVerifier(password, salt, message) {
  const signature = await crypto.subtle.sign('HMAC', await fastPasswordKey(salt, ['sign']), fastPasswordMessage(message, password));
  return FAST_VERIFIER_PREFIX + base64url(new Uint8Array(signature));
}

async function verifyFastPassword(password, salt, verifier, message) {
  return crypto.subtle.verify('HMAC', await fastPasswordKey(salt, ['verify']), verifierBytes(verifier), fastPasswordMessage(message, password));
}

async function adminVersion(env) {
  if (!env.ADMIN_PASSWORD_SALT && !env.ADMIN_PASSWORD_VERIFIER) return null;
  if (typeof env.ADMIN_PASSWORD_SALT !== 'string' || typeof env.ADMIN_PASSWORD_VERIFIER !== 'string'
    || fromBase64url(env.ADMIN_PASSWORD_SALT).length !== 16
    || verifierBytes(env.ADMIN_PASSWORD_VERIFIER).length !== 32) {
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
  if (env.ADMIN_PASSWORD_VERIFIER.startsWith(FAST_VERIFIER_PREFIX)) {
    return verifyFastPassword(password, fromBase64url(env.ADMIN_PASSWORD_SALT), env.ADMIN_PASSWORD_VERIFIER, ADMIN_VERIFIER_MESSAGE);
  }
  const passwordKey = await crypto.subtle.importKey('raw', encoder.encode(password), 'PBKDF2', false, ['deriveKey']);
  const key = await crypto.subtle.deriveKey(
    { name: 'PBKDF2', salt: fromBase64url(env.ADMIN_PASSWORD_SALT), iterations: LEGACY_PASSWORD_ITERATIONS, hash: 'SHA-256' },
    passwordKey, { name: 'HMAC', hash: 'SHA-256', length: 256 }, false, ['verify'],
  );
  return crypto.subtle.verify('HMAC', key, fromBase64url(env.ADMIN_PASSWORD_VERIFIER), encoder.encode(ADMIN_VERIFIER_MESSAGE));
}

async function getCredential(env, username, version) {
  const row = await env.GAMES_DB.prepare(
    'SELECT salt, verifier, revision, must_change, admin_version FROM auth_credentials WHERE username = ?',
  ).bind(username).first();
  if (username === ADMIN_USERNAME && row && row.admin_version !== version) return null;
  return row || null;
}

async function passwordKey(password, salt, usages) {
  const material = await crypto.subtle.importKey('raw', encoder.encode(password), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey(
    { name: 'PBKDF2', salt, iterations: LEGACY_PASSWORD_ITERATIONS, hash: 'SHA-256' },
    material, { name: 'HMAC', hash: 'SHA-256', length: 256 }, false, usages,
  );
}

async function verifyPassword(password, player, credential, env) {
  if (credential?.verifier) {
    if (credential.verifier.startsWith(FAST_VERIFIER_PREFIX)) {
      return verifyFastPassword(password, fromBase64url(credential.salt), credential.verifier, PASSWORD_VERIFIER_MESSAGE);
    }
    const key = await passwordKey(password, fromBase64url(credential.salt), ['verify']);
    return crypto.subtle.verify('HMAC', key, fromBase64url(credential.verifier), encoder.encode(PASSWORD_VERIFIER_MESSAGE));
  }
  if (player.username === ADMIN_USERNAME) return verifyAdminPassword(password, env);
  const key = await signingKey(env.SESSION_SECRET);
  const expected = await crypto.subtle.sign('HMAC', key, encoder.encode(`commander-${player.username}`));
  return crypto.subtle.verify('HMAC', key, expected, encoder.encode(password));
}

async function savePassword(env, player, credential, version, password) {
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const verifier = await makeFastVerifier(password, salt, PASSWORD_VERIFIER_MESSAGE);
  const revision = crypto.randomUUID();
  let statement;
  if (credential) {
    statement = env.GAMES_DB.prepare(
      'UPDATE auth_credentials SET salt = ?, verifier = ?, revision = ?, must_change = 0, admin_version = ? WHERE username = ? AND revision = ?',
    ).bind(base64url(salt), verifier, revision, version, player.username, credential.revision);
  } else {
    statement = env.GAMES_DB.prepare(
      'INSERT OR IGNORE INTO auth_credentials (username, salt, verifier, revision, must_change, admin_version) VALUES (?, ?, ?, ?, 0, ?)',
    ).bind(player.username, base64url(salt), verifier, revision, version);
  }
  const [result] = await env.GAMES_DB.batch([
    statement,
    env.GAMES_DB.prepare(
      'INSERT INTO auth_audit_outbox (id, occurred_at, action, actor, target) SELECT ?, ?, ?, ?, ? WHERE EXISTS (SELECT 1 FROM auth_credentials WHERE username = ? AND revision = ?)',
    ).bind(crypto.randomUUID(), new Date().toISOString(), 'password-change', player.username, player.username, player.username, revision),
  ]);
  return (result.meta?.changes ?? result.changes ?? 0) === 1 ? revision : null;
}

async function upgradeLegacyPassword(env, username, credential, password) {
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const verifier = await makeFastVerifier(password, salt, PASSWORD_VERIFIER_MESSAGE);
  const result = await env.GAMES_DB.prepare(
    'UPDATE auth_credentials SET salt = ?, verifier = ? WHERE username = ? AND revision = ? AND verifier = ?',
  ).bind(base64url(salt), verifier, username, credential.revision, credential.verifier).run();
  return (result.meta?.changes ?? result.changes ?? 0) === 1;
}

async function flushPasswordAudit(env) {
  const { results } = await env.GAMES_DB.prepare(
    `SELECT o.id, o.occurred_at, o.action, o.actor, o.target, p.display_name
     FROM auth_audit_outbox o LEFT JOIN auth_players p ON p.username = o.target
     ORDER BY o.occurred_at DESC, o.id DESC LIMIT 1000`,
  ).all();
  if (!results.length) return;
  await insertAuditEvents(env.AUDIT_DB, results.map((entry) => ({
    id: entry.id, occurredAt: entry.occurred_at, result: 'success', action: entry.action,
    actor: entry.actor, source: 'Server: authentication', entityId: entry.target,
    detail: entry.action === 'account-create'
      ? `Account created for ${entry.display_name || entry.target} (username: ${entry.target})`
      : entry.action === 'password-reset' ? 'Password reset by administrator' : 'Password changed',
    metadata: entry.action === 'account-create'
      ? { fields: { Player: entry.target, ...(entry.display_name ? { Name: entry.display_name } : {}) }, changes: [], omittedChanges: 0 }
      : {},
  })));
  await env.GAMES_DB.batch(results.map((entry) =>
    env.GAMES_DB.prepare('DELETE FROM auth_audit_outbox WHERE id = ?').bind(entry.id)));
}

async function createSession(username, env, version, credentialVersion) {
  const payload = base64url(encoder.encode(JSON.stringify({
    username, credentialVersion, sessionId: crypto.randomUUID(),
    ...(username === ADMIN_USERNAME ? { adminVersion: version } : {}),
  })));
  const signature = await crypto.subtle.sign('HMAC', await signingKey(env.SESSION_SECRET), encoder.encode(payload));
  return `${payload}.${base64url(new Uint8Array(signature))}`;
}

async function readSession(request, players, env, allowPasswordChange = false) {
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
    if (typeof payload.username !== 'string'
      || (payload.expires !== undefined && (!Number.isSafeInteger(payload.expires) || payload.expires <= Date.now()))) return null;
  } catch (error) {
    if (error instanceof SyntaxError || error instanceof TypeError || error instanceof DOMException || error.message === 'Invalid session encoding') return null;
    throw error;
  }
  const player = players.find((entry) => entry.username === payload.username);
  if (!player) return null;
  const revoked = await env.GAMES_DB.prepare('SELECT signature FROM auth_revoked_sessions WHERE signature = ?')
    .bind(parts[1]).first();
  if (revoked) return null;
  let version = null;
  if (player.username === ADMIN_USERNAME) {
    version = await adminVersion(env);
    if (!version || payload.adminVersion !== version) return null;
  }
  const credential = await getCredential(env, player.username, version);
  if ((payload.credentialVersion || 'temporary') !== (credential?.revision || 'temporary')) return null;
  const mustChangePassword = player.username !== ADMIN_USERNAME && (!credential || credential.must_change === 1);
  if (mustChangePassword && !allowPasswordChange) return null;
  return {
    ...player, isAdmin: player.username === ADMIN_USERNAME, mustChangePassword,
    ...(allowPasswordChange ? {
      credential, adminVersion: version, sessionSignature: parts[1],
      sessionValue: parts.join('.'), legacySession: payload.expires !== undefined,
    } : {}),
  };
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
    const isAuthPath = ['/api/auth/session', '/api/auth/login', '/api/auth/logout', '/api/auth/password', '/api/auth/password-reset-request', '/api/admin/reset-password', '/api/admin/password-reset-requests'].includes(url.pathname);
    const isAuditWrite = url.pathname === '/api/audit/events';
    const isAuditRead = url.pathname === '/api/admin/audit';
    const isGameRead = ['/api/games', '/api/games/options', '/api/stats/players', '/api/stats/rankings', '/api/stats/head-to-head', '/api/stats/commanders', '/api/decks', '/api/games/detail'].includes(url.pathname);
    const isGameWrite = url.pathname === '/api/games' && (request.method === 'POST' || request.method === 'PUT' || request.method === 'DELETE');
    const isPowerWrite = url.pathname === '/api/commanders/power';
    const isCardLookup = ['/api/commanders', '/api/keywords', '/api/keywords/reminder', '/api/commander-image', '/api/cards/autocomplete', '/api/cards/rulings'].includes(url.pathname);
    const isRecords = url.pathname === '/api/records';
    const isDrafts = url.pathname === '/api/drafts' || url.pathname === '/api/drafts/sets';
    const isLiveGame = ['/api/live-game', '/api/live-game/validate', '/api/live-game/finish'].includes(url.pathname);
    const isDeckDetail = url.pathname === '/api/decks/detail';
    const isDeckHistory = url.pathname === '/api/decks/history';
    const isDeckOwners = url.pathname === '/api/decks/owners';
    const isDeckCards = url.pathname === '/api/deck-cards';
    const isBackupStatus = url.pathname === '/api/admin/backup-status' || url.pathname === '/api/backup-status/report';
    const isDatabaseUsage = url.pathname === '/api/admin/database-usage';
    const isCatalogStatus = url.pathname === '/api/admin/catalog-status';
    const isRecovery = url.pathname === '/api/recovery';
    if (!isAdminPage && !isAuthPath && !isAuditWrite && !isAuditRead && !isGameRead && !isGameWrite && !isPowerWrite && !isCardLookup && !isRecords && !isDrafts && !isLiveGame && !isDeckDetail && !isDeckHistory && !isDeckOwners && !isDeckCards && !isBackupStatus && !isDatabaseUsage && !isCatalogStatus && !isRecovery) return env.ASSETS.fetch(request);
    try {
      if (url.pathname === '/api/backup-status/report') {
        if (request.method !== 'POST') return json({ error: 'Method not allowed.' }, 405, { Allow: 'POST' });
        if (typeof env.BACKUP_STATUS_SECRET !== 'string' || env.BACKUP_STATUS_SECRET.length < 32) {
          return json({ error: 'Backup reporting is not configured.' }, 503);
        }
        const authorization = request.headers.get('Authorization') || '';
        if (authorization.length > 1024) return json({ error: 'Invalid backup reporting credential.' }, 403);
        const provided = authorization.startsWith('Bearer ') ? authorization.slice(7) : '';
        const key = await signingKey(env.BACKUP_STATUS_SECRET);
        const signature = await crypto.subtle.sign('HMAC', key, encoder.encode('backup-status'));
        const suppliedKey = await signingKey(provided || 'invalid');
        if (!await crypto.subtle.verify('HMAC', suppliedKey, signature, encoder.encode('backup-status'))) {
          return json({ error: 'Invalid backup reporting credential.' }, 403);
        }
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) return json({ error: 'Expected JSON.' }, 415);
        const body = await readJsonBody(request, 1024);
        if (typeof body?.runId !== 'string' || !/^[0-9]{1,30}$/.test(body.runId)) return json({ error: 'Invalid backup run ID.' }, 400);
        await env.GAMES_DB.prepare(`INSERT INTO backup_status (id, completed_at, run_id) VALUES (1, ?, ?)
          ON CONFLICT(id) DO UPDATE SET completed_at = excluded.completed_at, run_id = excluded.run_id`)
          .bind(new Date().toISOString(), body.runId).run();
        return json({ ok: true });
      }
      if (request.method === 'POST' && (url.pathname === '/api/auth/login' || url.pathname === '/api/auth/password-reset-request')) {
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        const limiter = url.pathname === '/api/auth/login' ? env.LOGIN_RATE_LIMITER : env.RESET_RATE_LIMITER;
        const ip = request.headers.get('CF-Connecting-IP') || env.LOCAL_RATE_LIMIT_KEY;
        context.skipFailureAudit = true;
        if (!ip || !limiter || typeof limiter.limit !== 'function') {
          throw new Error('Authentication rate limiter or client IP is unavailable');
        }
        const result = await limiter.limit({ key: ip });
        if (typeof result?.success !== 'boolean') throw new Error('Invalid authentication rate limiter response');
        if (!result.success) return json({ error: 'Too many attempts. Please wait a minute and try again.' }, 429);
        context.skipFailureAudit = false;
      }
      const configuredPlayers = loadConfig(env);
      let players = await listAuthPlayers(env.GAMES_DB, configuredPlayers);
      if (isRecovery) {
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (request.method === 'GET') {
          const decks = await listDeletedDecks(env.GAMES_DB, player);
          const games = player.isAdmin ? await listDeletedGames(env.GAMES_DB) : { games: [] };
          return json({ ...decks, ...games });
        }
        if (request.method !== 'POST') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET, POST' });
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) return json({ error: 'Expected JSON.' }, 415);
        const body = await readJsonBody(request, 2048);
        if (!['game', 'deck'].includes(body?.type)) return json({ error: 'Invalid recovery type.' }, 400);
        if (body.type === 'game' && !player.isAdmin) return json({ error: 'Administrator login required.' }, 403);
        const result = body.type === 'game'
          ? await restoreDeletedGame(env.GAMES_DB, body.id)
          : await restoreDeletedDeck(env.GAMES_DB, player, body.id);
        if (result.error) return json({ error: result.error }, result.status);
        await recordServerSuccess(env.AUDIT_DB, player, `${body.type}-save`, body.id, 'recovery',
          body.type === 'game' ? 'Deleted game restored' : 'Deleted deck restored');
        return json(result);
      }
      if (url.pathname === '/api/admin/backup-status') {
        if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
        const player = await readSession(request, players, env);
        if (!player?.isAdmin) return json({ error: 'Administrator login required.' }, 403);
        if (typeof env.BACKUP_STATUS_SECRET !== 'string' || env.BACKUP_STATUS_SECRET.length < 32) {
          return json({ configured: false });
        }
        const backup = await env.GAMES_DB.prepare('SELECT completed_at, run_id FROM backup_status WHERE id = ?').bind(1).first();
        return json({ configured: true, backup: backup || null });
      }
      if (isDatabaseUsage) {
        if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
        const player = await readSession(request, players, env);
        if (!player?.isAdmin) return json({ error: 'Administrator login required.' }, 403);
        const configuredLimit = env.D1_DATABASE_LIMIT_BYTES;
        const limitBytes = typeof configuredLimit === 'string' && /^[1-9]\d*$/.test(configuredLimit) ? Number(configuredLimit) : NaN;
        if (!Number.isSafeInteger(limitBytes)) return json({ error: 'Database size limit is not configured correctly.' }, 503);
        const result = await env.GAMES_DB.prepare('SELECT 1').run();
        const sizeBytes = result?.meta?.size_after;
        if (!result?.success || !Number.isSafeInteger(sizeBytes) || sizeBytes < 0) {
          throw new Error('D1 did not return a valid database size');
        }
        return json({ sizeBytes, limitBytes });
      }
      if (isCatalogStatus) {
        if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
        const player = await readSession(request, players, env);
        if (!player?.isAdmin) return json({ error: 'Administrator login required.' }, 403);
        if (!env.SCRYFALL_DB) return json({ configured: false });
        const result = await env.SCRYFALL_DB.prepare(`SELECT completed_at, cards_refreshed_at,
          prices_refreshed_at, auxiliary_refreshed_at FROM scryfall_import WHERE id = ?`).bind(1).all();
        const sizeBytes = result?.meta?.size_after;
        if (!result?.success || !Array.isArray(result.results) || result.results.length > 1 ||
            !Number.isSafeInteger(sizeBytes) || sizeBytes < 0) {
          throw new Error('D1 did not return valid catalog status');
        }
        const state = result.results[0];
        if (!state) return json({ configured: true, imported: false, sizeBytes });
        const refreshed = {
          cards: state.cards_refreshed_at || state.completed_at,
          prices: state.prices_refreshed_at,
          auxiliary: state.auxiliary_refreshed_at || state.completed_at,
        };
        if (Object.values(refreshed).some((time) => typeof time !== 'string' || !Number.isFinite(Date.parse(time)))) {
          throw new Error('Catalog refresh timestamps are invalid');
        }
        const listsRefreshedAt = await catalogListStatus(env.SCRYFALL_DB);
        return json({ configured: true, imported: true, sizeBytes, refreshed, listsRefreshedAt });
      }
      if (isDeckCards) {
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        try {
          if (request.method === 'POST') {
            if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
            if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) return json({ error: 'Expected JSON.' }, 415);
            const body = await readJsonBody(request, 131072);
            return await cachedCardResponse(request, async (upstream) => {
              const catalog = env.SCRYFALL_DB ? await catalogDeckCollection(env.SCRYFALL_DB, body?.names) : null;
              let result;
              if (!catalog || catalog.missing.length) {
                const remote = await upstream(() => fetchDeckCollection(catalog ? catalog.missing : body?.names));
                result = remote.error ? remote : { cards: [...(catalog?.cards || []), ...remote.cards] };
              } else {
                result = { cards: catalog.cards };
              }
              return result.error ? json(result, 400) : json(result);
            });
          }
          if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET, POST' });
          return await cachedCardResponse(request, async (upstream) => {
            const mode = url.searchParams.get('mode');
            let result;
            if (mode === 'banned') {
              result = env.SCRYFALL_DB ? await catalogCommanderBanList(env.SCRYFALL_DB) : null;
              if (!result) result = await upstream(() => fetchCommanderBanList());
            }
            else if (mode === 'card') {
              result = env.SCRYFALL_DB ? await catalogDeckCard(env.SCRYFALL_DB, url.searchParams.get('name')) : null;
              if (!result) result = await upstream(() => fetchDeckCard(url.searchParams.get('name')));
            }
            else if (mode === 'token-card') {
              const name = url.searchParams.get('name');
              result = env.SCRYFALL_DB ? await catalogTokenCard(env.SCRYFALL_DB, name) : null;
              if (!result) result = await upstream(() => fetchDeckCard(name, { token: true }));
            }
            else if (mode === 'tokens') result = await upstream(() => searchDeckTokens(url.searchParams.get('q')));
            else if (mode === 'art') {
              result = env.SCRYFALL_DB ? await catalogDeckArts(env.SCRYFALL_DB,
                url.searchParams.get('name'), url.searchParams.get('oracleId')) : null;
              if (!result?.prints?.length) result = await upstream(() => fetchDeckArts(url.searchParams.get('name'), url.searchParams.get('oracleId')));
            }
            else if (mode === 'recommendations') result = await searchDeckRecommendations(url.searchParams.get('category'), url.searchParams.get('identity'), url.searchParams.get('page'), {
              maxPrice: url.searchParams.get('maxPrice'),
              cardType: url.searchParams.get('cardType'),
              minManaValue: url.searchParams.get('minManaValue'),
              maxManaValue: url.searchParams.get('maxManaValue'),
              rarity: url.searchParams.get('rarity'),
              excludeGameChangers: url.searchParams.get('excludeGameChangers'),
              sort: url.searchParams.get('sort'),
              subtype: url.searchParams.get('subtype'),
              ability: url.searchParams.get('ability'),
              commanderThemes: url.searchParams.get('commanderThemes'),
            }, fetch, { upstream, catalogSearch: env.SCRYFALL_DB
              ? (options) => catalogFlickerRecommendations(env.SCRYFALL_DB, options) : null });
            else return json({ error: 'Invalid card lookup.' }, 400);
            return result.error ? json(result, 400) : json(result);
          });
        } catch (error) {
          if (!(error instanceof ScryfallError)) throw error;
          return scryfallErrorResponse(error, context);
        }
      }
      if (isDeckOwners) {
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (!player.isAdmin) return json({ error: 'Administrator login required.' }, 403);
        if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
        players = await registerGamePlayers(env.GAMES_DB, configuredPlayers);
        return json({ players: players.map(({ username, displayName }) => ({ username, displayName })) });
      }
      if (isDeckHistory) {
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (request.method === 'GET') {
          const id = url.searchParams.get('id');
          const versions = await listDeckHistory(env.GAMES_DB, id);
          if (versions.error) return json({ error: versions.error }, versions.status);
          const version = url.searchParams.get('version');
          const result = version ? await readDeckHistory(env.GAMES_DB, id, version) : versions;
          return result.error ? json({ error: result.error }, result.status) : json(result);
        }
        if (request.method !== 'POST') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET, POST' });
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) return json({ error: 'Expected JSON.' }, 415);
        const body = await readJsonBody(request, 2048);
        const result = await restoreDeckHistory(env.GAMES_DB, player, body);
        if (result.error) return json({ error: result.error }, result.status);
        await recordServerSuccess(env.AUDIT_DB, player, 'deck-update', result.deck.id, 'decks', 'Deck version restored', { Name: result.deck.name, Owner: result.deck.owner });
        return json(result);
      }
      if (isDeckDetail) {
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (request.method === 'GET') {
          const result = await readDeck(env.GAMES_DB, url.searchParams.get('id'));
          return result.error ? json({ error: result.error }, result.status) : json(result);
        }
        if (request.method !== 'PUT' && request.method !== 'PATCH' && request.method !== 'DELETE') {
          return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET, PUT, PATCH, DELETE' });
        }
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) return json({ error: 'Expected JSON.' }, 415);
        const body = await readJsonBody(request, 1048576);
        const result = request.method === 'PUT'
          ? await saveDeck(env.GAMES_DB, player, body, players)
          : request.method === 'PATCH'
            ? await transferDeck(env.GAMES_DB, player, body, players)
            : await deleteDeck(env.GAMES_DB, player, body?.id, body?.revision);
        if (!result.error) {
          const created = request.method === 'PUT' && body?.revision === null;
          const action = request.method === 'DELETE' ? 'deck-delete' : created ? 'deck-save' : 'deck-update';
          const detail = request.method === 'DELETE' ? 'Deck removed'
            : request.method === 'PATCH' ? 'Deck owner changed' : created ? 'Deck saved' : 'Deck edited';
          await recordServerSuccess(env.AUDIT_DB, player, action, result.deck?.id || body?.id, 'decks', detail, {
            Name: result.deck?.name,
            Owner: result.deck?.owner,
            Commander: result.deck?.commander?.name,
          });
        }
        return result.error ? json({ error: result.error }, result.status) : json(result);
      }
      if (isLiveGame) {
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (url.pathname === '/api/live-game' && request.method === 'GET') return json(await readLiveGame(env.GAMES_DB, player.username), 200, { 'Cache-Control': 'private, no-store' });
        const method = url.pathname === '/api/live-game' ? 'PUT' : 'POST';
        if (request.method !== method) return json({ error: 'Method not allowed.' }, 405, { Allow: url.pathname === '/api/live-game' ? 'GET, PUT' : 'POST' });
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) return json({ error: 'Expected JSON.' }, 415);
        const body = await readJsonBody(request, 262144);
        const result = url.pathname === '/api/live-game/validate'
          ? await validateLiveCommanders(env.GAMES_DB, body?.rows, undefined, env.SCRYFALL_DB)
          : url.pathname === '/api/live-game/finish'
            ? await finishLiveGame(env.GAMES_DB, player.username, body)
            : await writeLiveGame(env.GAMES_DB, player.username, body);
        if (!result.error && url.pathname === '/api/live-game/finish' && result.id) {
          await recordServerSuccess(env.AUDIT_DB, player, 'game-save', String(result.id), 'live game', 'Game saved from live game');
        }
        return result.error ? json({ error: result.error }, result.status || 400) : json(result);
      }
      if (isDrafts) {
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (url.pathname === '/api/drafts/sets') {
          if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
          try {
            const sets = env.SCRYFALL_DB ? await catalogDraftSets(env.SCRYFALL_DB) : null;
            return json({ sets: sets || await fetchDraftSets() }, 200, { 'Cache-Control': 'private, max-age=3600' });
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
          const id = url.searchParams.get('id') || '';
          if (!await deleteDraftResult(env.GAMES_DB, id)) return json({ error: 'Draft result not found.' }, 404);
          await recordServerSuccess(env.AUDIT_DB, player, 'draft-delete', id, 'drafts', 'Draft result removed');
          return json({ ok: true });
        }
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) return json({ error: 'Expected JSON.' }, 415);
        const body = await readJsonBody(request);
        const importId = typeof body?.legacyId === 'string' && body.legacyId.length <= 200 ? body.legacyId : '';
        const id = await saveDraftResult(env.GAMES_DB, body, { importId });
        if (id) await recordServerSuccess(env.AUDIT_DB, player, 'draft-save', String(id), 'drafts', 'Draft result saved');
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
          const localPreview = ['localhost', '127.0.0.1', '[::1]'].includes(url.hostname);
          const imageUrl = localPreview
            ? `https://commander.cards45and12.workers.dev/api/commander-image?src=${encodeURIComponent(target.href)}`
            : target.href;
          let upstream;
          try {
            upstream = await fetch(imageUrl, { headers: { 'User-Agent': 'CommanderTracker/1.0', Accept: 'image/*' } });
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
          if (url.pathname === '/api/keywords') {
            const catalog = env.SCRYFALL_DB ? await catalogKeywordCatalog(env.SCRYFALL_DB) : null;
            return json(catalog || await fetchKeywordCatalog(), 200, { 'Cache-Control': 'private, max-age=3600' });
          }
          if (url.pathname === '/api/keywords/reminder') return json(await fetchKeywordReminder(url.searchParams.get('name')), 200, { 'Cache-Control': 'private, max-age=86400' });
          if (url.pathname === '/api/cards/autocomplete') {
            return await cachedCardResponse(request, async (upstream) => {
              const result = await upstream(() => autocompleteCardNames(url.searchParams.get('q')));
              return json(result, 200, { 'Cache-Control': 'private, max-age=3600' });
            });
          }
          if (url.pathname === '/api/cards/rulings') {
            const name = url.searchParams.get('name');
            const result = env.SCRYFALL_DB ? await catalogCardRulings(env.SCRYFALL_DB, name) : null;
            return json(result || await fetchCardRulings(name), 200, { 'Cache-Control': 'private, max-age=3600' });
          }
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
          return scryfallErrorResponse(error, context);
        }
      }
      if (isAuditRead) {
        if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
        const player = await readSession(request, players, env);
        if (!player?.isAdmin) return json({ error: 'Administrator login required.' }, 403);
        await flushPasswordAudit(env);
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
        if (!await setCommanderPower(env.GAMES_DB, body?.commander, power)) {
          return json({ error: 'Invalid commander power level.' }, 400);
        }
        await recordServerSuccess(env.AUDIT_DB, player, 'power-level-update', '', 'commander stats', 'Power level changed', {
          Commander: typeof body.commander === 'string' ? body.commander : '',
          Value: power === null ? 'Cleared' : String(power),
        });
        return json({ ok: true }, 200, { 'Cache-Control': 'no-store' });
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
          if (!await saveRecord(env.GAMES_DB, body)) return json({ error: 'Invalid record. Check the value and date; use commas only as thousands separators.' }, 400);
          await recordServerSuccess(env.AUDIT_DB, player, 'record-update', '', 'records', 'Record edited');
          return json({ ok: true }, 200, { 'Cache-Control': 'no-store' });
        }
        const id = await createCustomRecord(env.GAMES_DB, body);
        if (id) await recordServerSuccess(env.AUDIT_DB, player, 'record-save', String(id), 'records', 'Record saved');
        return id ? json({ ok: true, id }, 201, { 'Cache-Control': 'no-store' }) : json({ error: 'Invalid record. Check the title, value and date; use commas only as thousands separators.' }, 400);
      }
      if (isGameWrite) {
        if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
        if (request.method === 'DELETE') {
          const player = await readSession(request, players, env);
          if (!player?.isAdmin) return json({ error: 'Administrator login required.' }, 403);
          const id = url.searchParams.get('id') || '';
          if (!await deleteGame(env.GAMES_DB, id)) return json({ error: 'Game not found.' }, 404);
          await recordServerSuccess(env.AUDIT_DB, player, 'game-delete', id, 'history', 'Game removed');
          return json({ ok: true }, 200, { 'Cache-Control': 'no-store' });
        }
        if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) {
          return json({ error: 'Expected JSON.' }, 415);
        }
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        const body = await readJsonBody(request, 32768);
        if (!body || typeof body !== 'object') return json({ error: 'Invalid game.' }, 400);
        if (request.method === 'PUT' && (typeof body.id !== 'string' || !/^[A-Za-z0-9_-]{1,100}$/.test(body.id))) {
          return json({ error: 'Invalid game ID.' }, 400);
        }
        const result = await saveGame(env.GAMES_DB, body, {
          existingId: request.method === 'PUT' ? String(body.id || '') : '',
          lookupCard: env.SCRYFALL_DB
            ? async (name) => (await catalogCardName(env.SCRYFALL_DB, name)) || lookupCardName(name)
            : lookupCardName,
        });
        if (result.error) return json({ error: result.error }, result.status || 400);
        const updated = request.method === 'PUT';
        await recordServerSuccess(env.AUDIT_DB, player, updated ? 'game-update' : 'game-save', String(result.id || ''), 'history',
          updated ? 'Game edited' : 'Game saved');
        return json({ ok: true, id: result.id }, request.method === 'POST' ? 201 : 200, { 'Cache-Control': 'no-store' });
      }
      if (isGameRead) {
        if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
        const player = await readSession(request, players, env);
        if (!player) return json({ error: 'Login required.' }, 401);
        if (url.pathname === '/api/games/detail') {
          const game = await getGameForEdit(env.GAMES_DB, url.searchParams.get('id') || '');
          return game ? json(game, 200, { 'Cache-Control': 'private, no-store' }) : json({ error: 'Game not found.' }, 404);
        }
        if (url.pathname === '/api/stats/players') return json(await listPlayerStats(env.GAMES_DB), 200, { 'Cache-Control': 'private, no-store' });
        if (url.pathname === '/api/decks') return json(await listDecks(env.GAMES_DB), 200, { 'Cache-Control': 'private, no-store' });
        if (url.pathname === '/api/stats/commanders') return json(await listCommanderStats(env.GAMES_DB), 200, { 'Cache-Control': 'private, no-store' });
        if (url.pathname === '/api/stats/rankings') return json(await listRankings(env.GAMES_DB), 200, { 'Cache-Control': 'private, no-store' });
        if (url.pathname === '/api/stats/head-to-head') {
          const result = await listHeadToHead(env.GAMES_DB, url.searchParams);
          return result ? json(result, 200, { 'Cache-Control': 'private, no-store' }) : json({ error: 'Choose two different players or commanders.' }, 400);
        }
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
      if (url.pathname === '/api/admin/password-reset-requests' && request.method === 'GET') {
        const admin = await readSession(request, players, env);
        if (!admin?.isAdmin) return json({ error: 'Administrator login required.' }, 403);
        const { results } = await env.GAMES_DB.prepare(
          'SELECT username, requested_at FROM auth_reset_requests ORDER BY requested_at',
        ).all();
        return json({ requests: results.map((entry) => ({
          username: entry.username,
          displayName: players.find((player) => player.username === entry.username)?.displayName || entry.username,
          requestedAt: entry.requested_at,
        })) });
      }
      if (url.pathname === '/api/auth/session' && request.method === 'GET') {
        const player = await readSession(request, players, env, true);
        if (!player) return json({ user: null });
        let session = player.sessionValue;
        if (player.legacySession) {
          session = await createSession(player.username, env, player.adminVersion, player.credential?.revision || 'temporary');
          await env.GAMES_DB.prepare('INSERT OR IGNORE INTO auth_revoked_sessions (signature) VALUES (?)')
            .bind(player.sessionSignature).run();
        }
        return json({ user: { username: player.username, displayName: player.displayName, isAdmin: player.isAdmin, mustChangePassword: player.mustChangePassword } }, 200, {
          'Set-Cookie': cookieValue(request, session, SESSION_SECONDS),
        });
      }
      if (request.method !== 'POST' || url.pathname === '/api/auth/session') {
        return json({ error: 'Method not allowed.' }, 405, { Allow: url.pathname === '/api/auth/session' ? 'GET' : 'POST' });
      }
      if (request.headers.get('Origin') !== url.origin) return json({ error: 'Invalid request origin.' }, 403);
      if (url.pathname === '/api/auth/logout') {
        const player = await readSession(request, players, env, true);
        if (player) {
          await env.GAMES_DB.prepare('INSERT OR IGNORE INTO auth_revoked_sessions (signature) VALUES (?)')
            .bind(player.sessionSignature).run();
        }
        return json({ user: null }, 200, { 'Set-Cookie': cookieValue(request, '', 0) });
      }
      if (!(request.headers.get('Content-Type') || '').toLowerCase().startsWith('application/json')) {
        return json({ error: 'Expected JSON.' }, 415);
      }
      const body = await readJsonBody(request);
      if (url.pathname === '/api/auth/password-reset-request') {
        const target = typeof body?.username === 'string' ? body.username.trim().toLowerCase() : '';
        if (!target || target.length > 100) return json({ error: 'Enter your username.' }, 400);
        players = await registerGamePlayers(env.GAMES_DB, configuredPlayers);
        if (target !== ADMIN_USERNAME && players.some((player) => player.username === target)) {
          await env.GAMES_DB.prepare(
            'INSERT OR IGNORE INTO auth_reset_requests (username, requested_at) VALUES (?, ?)',
          ).bind(target, new Date().toISOString()).run();
        }
        return json({ accepted: true }, 202);
      }
      if (url.pathname === '/api/auth/password') {
        const player = await readSession(request, players, env, true);
        if (!player) return json({ error: 'Login required.' }, 401);
        const currentPassword = typeof body?.currentPassword === 'string' ? body.currentPassword : '';
        const newPassword = typeof body?.newPassword === 'string' ? body.newPassword : '';
        if (newPassword.length < 12 || encoder.encode(newPassword).length > 1024) {
          return json({ error: 'Choose a password with at least 12 characters and at most 1024 UTF-8 bytes.' }, 400);
        }
        if (!player.mustChangePassword && !await verifyPassword(currentPassword, player, player.credential, env)) {
          return json({ error: 'Current password is incorrect.' }, 401);
        }
        if (await verifyPassword(newPassword, player, player.credential, env)) {
          return json({ error: 'Choose a different password.' }, 400);
        }
        const stored = player.credential || (player.isAdmin
          ? await env.GAMES_DB.prepare('SELECT revision FROM auth_credentials WHERE username = ?').bind(player.username).first()
          : null);
        const revision = await savePassword(env, player, stored, player.adminVersion, newPassword);
        if (!revision) return json({ error: 'Password changed in another session. Log in again.' }, 409);
        const session = await createSession(player.username, env, player.adminVersion, revision);
        return json({ user: { username: player.username, displayName: player.displayName, isAdmin: player.isAdmin, mustChangePassword: false } }, 200, {
          'Set-Cookie': cookieValue(request, session, SESSION_SECONDS),
        });
      }
      if (url.pathname === '/api/admin/reset-password') {
        const admin = await readSession(request, players, env);
        if (!admin?.isAdmin) return json({ error: 'Administrator login required.' }, 403);
        const target = typeof body?.username === 'string' ? body.username.trim().toLowerCase() : '';
        players = await registerGamePlayers(env.GAMES_DB, configuredPlayers);
        if (!players.some((player) => player.username === target) || target === ADMIN_USERNAME) {
          return json({ error: 'Choose a non-administrator account.' }, 400);
        }
        await env.GAMES_DB.batch([
          env.GAMES_DB.prepare(
            'INSERT INTO auth_credentials (username, salt, verifier, revision, must_change, admin_version) VALUES (?, NULL, NULL, ?, 1, NULL) ON CONFLICT(username) DO UPDATE SET salt = NULL, verifier = NULL, revision = excluded.revision, must_change = 1, admin_version = NULL',
          ).bind(target, crypto.randomUUID()),
          env.GAMES_DB.prepare(
            'INSERT INTO auth_audit_outbox (id, occurred_at, action, actor, target) VALUES (?, ?, ?, ?, ?)',
          ).bind(crypto.randomUUID(), new Date().toISOString(), 'password-reset', admin.username, target),
          env.GAMES_DB.prepare('DELETE FROM auth_reset_requests WHERE username = ?').bind(target),
        ]);
        return json({ reset: true });
      }
      const username = typeof body?.username === 'string' ? body.username.trim().toLowerCase() : '';
      const password = typeof body?.password === 'string' ? body.password : '';
      players = await registerGamePlayers(env.GAMES_DB, configuredPlayers);
      const player = players.find((entry) => entry.username === username);
      if (player) context.attemptedUsername = player.username;
      let version = null;
      if (player?.username === ADMIN_USERNAME) {
        version = await adminVersion(env);
        if (!version) return json({ error: 'Administrator password is not configured. Run npm run auth:admin-password.' }, 503);
      }
      const credential = player ? await getCredential(env, username, version) : null;
      const validPassword = player && await verifyPassword(password, player, credential, env);
      if (!validPassword) {
        return json({ error: 'Invalid username or password.' }, 401);
      }
      if (credential?.verifier && !credential.verifier.startsWith(FAST_VERIFIER_PREFIX)
        && !await upgradeLegacyPassword(env, player.username, credential, password)) {
        return json({ error: 'Password changed in another session. Log in again.' }, 409);
      }
      const session = await createSession(player.username, env, version, credential?.revision || 'temporary');
      const mustChangePassword = !version && (!credential || credential.must_change === 1);
      return json({ user: { username: player.username, displayName: player.displayName, isAdmin: Boolean(version), mustChangePassword } }, 200, {
        'Set-Cookie': cookieValue(request, session, SESSION_SECONDS),
      });
    } catch (error) {
      if (isCatalogStatus) {
        console.error('Catalog status error:', error);
        return json({ error: 'Catalog status is unavailable.' }, 503);
      }
      if (isLiveGame) {
        console.error('Live game service error:', error);
        return json({ error: 'Live game storage is unavailable.' }, 503);
      }
      if (isRecords) return json({ error: 'Records are unavailable.' }, 503);
      if (isDeckCards) {
        console.error('Deck card service error:', error);
        return json({ error: 'Deck card service is unavailable.' }, 503);
      }
      if (url.pathname === '/api/decks' || isDeckDetail || isDeckHistory || isDeckOwners) {
        console.error('Deck service error:', error);
        return json({ error: 'Deck service is unavailable.' }, 503);
      }
      console.error(isGameRead ? 'Game history error:' : isAuditRead || isAuditWrite ? 'Audit service error:' : 'Identity service error:', error);
      if (isGameRead || isGameWrite) return json({ error: 'Game history is unavailable.' }, 503);
      return json({ error: isAuditRead || isAuditWrite ? 'Audit service is unavailable.' : 'Login service is unavailable.' }, 503);
    }
}

export default {
  async scheduled(controller, env) {
    await purgeExpiredRecovery(env.GAMES_DB);
  },
  async fetch(request, env) {
    let response;
    const context = {};
    try {
      response = await handleRequest(request, env, context);
    } catch (error) {
      console.error('Request failed:', error);
      response = json({ error: 'Request failed.' }, 500);
    }
    if (response.status < 400 || context.skipFailureAudit) return response;
    let player = null;
    try {
      player = await readSession(request, loadConfig(env), env);
    } catch (error) {
      console.error('Unable to identify failed request:', error);
    }
    try {
      await recordServerFailure(env.AUDIT_DB, request, response.status, player, context.attemptedUsername, context.upstreamStatus);
      return response;
    } catch (error) {
      console.error('Unable to record request failure:', error);
      const headers = new Headers(response.headers);
      headers.set('X-Audit-Status', 'unavailable');
      return new Response(response.body, { status: response.status, statusText: response.statusText, headers });
    }
  },
}

