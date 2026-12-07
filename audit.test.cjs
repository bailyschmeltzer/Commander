const assert = require('node:assert/strict');
const { test } = require('node:test');
const { DatabaseSync } = require('node:sqlite');
const { randomUUID, pbkdf2Sync, createHmac } = require('node:crypto');
const fs = require('node:fs');
const vm = require('node:vm');

function database() {
  const sqlite = new DatabaseSync(':memory:');
  sqlite.exec(fs.readFileSync('migrations/audit.sql', 'utf8'));
  sqlite.exec(fs.readFileSync('migrations/games.sql', 'utf8'));
  return {
    sqlite,
    prepare(sql) {
      return {
        all: async () => ({ results: sqlite.prepare(sql).all() }),
        bind(...args) {
          return {
            run: async () => sqlite.prepare(sql).run(...args),
            first: async () => sqlite.prepare(sql).get(...args),
            all: async () => ({ results: sqlite.prepare(sql).all(...args) }),
          };
        },
      };
    },
    async batch(statements) {
      sqlite.exec('BEGIN');
      try {
        const results = [];
        for (const statement of statements) results.push(await statement.run());
        sqlite.exec('COMMIT');
        return results;
      } catch (error) {
        sqlite.exec('ROLLBACK');
        throw error;
      }
    },
  };
}

function environment(db) {
  const salt = Buffer.alloc(16, 7);
  const key = pbkdf2Sync('private-test-password-only', salt, 600000, 32, 'sha256');
  return {
    SESSION_SECRET: 'test-secret-with-more-than-thirty-two-bytes',
    AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([
      { username: 'baily', displayName: 'Synthetic Admin' },
      { username: 'alex', displayName: 'Synthetic Player' },
    ])).toString('base64url'),
    ADMIN_PASSWORD_SALT: salt.toString('base64url'),
    ADMIN_PASSWORD_VERIFIER: createHmac('sha256', key).update('commander-admin-password-v1').digest('base64url'),
    LOGIN_RATE_LIMITER: { limit: async () => ({ success: true }) },
    RESET_RATE_LIMITER: { limit: async () => ({ success: true }) },
    AUDIT_DB: db,
    GAMES_DB: db,
    ASSETS: { fetch: async () => new Response('asset') },
  };
}

async function request(worker, env, path, options = {}) {
  return worker.fetch(new Request(`https://example.test${path}`, options), env);
}

function post(body, cookie = '') {
  return {
    method: 'POST',
    headers: { Origin: 'https://example.test', 'Content-Type': 'application/json', 'CF-Connecting-IP': '192.0.2.1', Cookie: cookie },
    body: JSON.stringify(body),
  };
}

async function login(worker, env, username, password) {
  const response = await request(worker, env, '/api/auth/login', post({ username, password }));
  assert.equal(response.status, 200);
  const cookie = response.headers.get('Set-Cookie').split(';')[0];
  if (username === 'baily') return cookie;
  const changed = await request(worker, env, '/api/auth/password', post({ newPassword: 'new-test-password-only' }, cookie));
  assert.equal(changed.status, 200);
  env.GAMES_DB.sqlite.prepare('DELETE FROM auth_audit_outbox WHERE actor = ?').run(username);
  return changed.headers.get('Set-Cookie').split(';')[0];
}

test('audit records changes and failures, excludes successful reads and logins, and is admin-only', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const db = database();
  const env = environment(db);
  const admin = await login(worker, env, 'baily', 'private-test-password-only');
  const ordinary = await login(worker, env, 'alex', 'commander-alex');
  await request(worker, env, '/api/auth/session', { headers: { Cookie: admin } });
  await request(worker, env, '/index.html');
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM audit_events').get().count, 0);

  const failed = await request(worker, env, '/api/auth/login', post({ username: 'alex', password: 'secret-should-not-appear' }));
  assert.equal(failed.status, 401);
  assert.equal((await request(worker, env, '/api/admin/audit')).status, 403);
  assert.equal((await request(worker, env, '/api/admin/audit', { headers: { Cookie: ordinary } })).status, 403);

  const events = ['game-save', 'game-update', 'game-delete', 'deck-save', 'deck-update', 'deck-delete', 'draft-save']
    .map((action) => ({
      id: randomUUID(), occurredAt: new Date().toISOString(), result: 'success', action,
      actor: 'alex', page: '/index.html', entityId: 'test-id',
      secret: 'secret-should-not-appear',
    }));
  events[1].metadata = {
    fields: { Date: '2026-01-02', Players: 'Alex' },
    changes: [{ field: 'Date', before: '2026-01-01', after: '2026-01-02', password: 'secret-should-not-appear' }],
    omittedChanges: 0,
    password: 'secret-should-not-appear',
  };
  events.push({
    id: randomUUID(), occurredAt: new Date().toISOString(), result: 'failed',
    action: 'validation', actor: 'alex', page: '/index.html', entityId: '',
  });
  assert.equal((await request(worker, env, '/api/audit/events', post({ events }, ordinary))).status, 200);
  assert.equal((await request(worker, env, '/api/audit/events', post({ events }, ordinary))).status, 200);
  const result = await request(worker, env, '/api/admin/audit?size=50', { headers: { Cookie: admin } });
  const data = await result.json();
  assert.equal(data.total, 11);
  assert.equal(data.entries.filter((entry) => entry.actor === 'alex' && entry.source.startsWith('Client:')).length, 8);
  assert.equal(data.entries.filter((entry) => entry.action === 'authentication').length, 1);
  assert.equal(data.entries.find((entry) => entry.action === 'authentication').actor, 'Attempt: alex');
  assert.equal(data.entries.find((entry) => entry.action === 'authentication').metadata.reason, 'login-invalid');
  assert.deepEqual(data.entries.find((entry) => entry.action === 'game-update').metadata.changes, [
    { field: 'Date', before: '2026-01-01', after: '2026-01-02' },
  ]);
  assert.equal(JSON.stringify(data).includes('secret-should-not-appear'), false);
  const filtered = await request(worker, env, '/api/admin/audit?result=success&action=game-update&actor=alex', { headers: { Cookie: admin } });
  assert.deepEqual((await filtered.json()).entries.map((entry) => entry.action), ['game-update']);
  const invalid = await request(worker, env, '/api/admin/audit?action=unknown', { headers: { Cookie: admin } });
  assert.equal(invalid.status, 400);
});

test('reset requests are unverified, deduplicated and resolved by an audited admin reset', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const gamesDb = database();
  const auditDb = database();
  const env = { ...environment(gamesDb), AUDIT_DB: auditDb };
  const admin = await login(worker, env, 'baily', 'private-test-password-only');
  const player = await login(worker, env, 'alex', 'commander-alex');
  const requestReset = () => request(worker, env, '/api/auth/password-reset-request', post({ username: 'Alex' }));
  assert.equal((await requestReset()).status, 202);
  assert.equal((await requestReset()).status, 202);
  const unknown = await request(worker, env, '/api/auth/password-reset-request', post({ username: 'unknown' }));
  assert.deepEqual(await unknown.json(), { accepted: true });
  assert.equal((await request(worker, env, '/api/admin/password-reset-requests')).status, 403);
  assert.equal((await request(worker, env, '/api/admin/password-reset-requests', { headers: { Cookie: player } })).status, 403);
  const pending = await request(worker, env, '/api/admin/password-reset-requests', { headers: { Cookie: admin } });
  const requests = (await pending.json()).requests;
  assert.equal(requests.length, 1);
  assert.equal(requests[0].username, 'alex');
  assert.equal((await request(worker, env, '/api/admin/reset-password', post({ username: 'alex' }, player))).status, 403);
  const reset = await request(worker, env, '/api/admin/reset-password', post({ username: 'alex' }, admin));
  assert.equal(reset.status, 200);
  assert.deepEqual((await (await request(worker, env, '/api/admin/password-reset-requests', { headers: { Cookie: admin } })).json()).requests, []);
  assert.equal(gamesDb.sqlite.prepare('SELECT COUNT(*) AS count FROM auth_audit_outbox').get().count, 1);
  const logs = await request(worker, env, '/api/admin/audit?action=password-reset', { headers: { Cookie: admin } });
  const entry = (await logs.json()).entries[0];
  assert.equal(entry.actor, 'baily');
  assert.equal(entry.entity_id, 'alex');
  assert.equal(entry.detail, 'Password reset by administrator');
  assert.equal(gamesDb.sqlite.prepare('SELECT COUNT(*) AS count FROM auth_audit_outbox').get().count, 0);
  assert.equal(JSON.stringify(entry).includes('commander-alex'), false);
  assert.equal((await request(worker, env, '/api/admin/audit?action=password-reset', { headers: { Cookie: admin } })).status, 200);
  assert.equal(auditDb.sqlite.prepare("SELECT COUNT(*) AS count FROM audit_events WHERE action = 'password-reset'").get().count, 1);
});

test('password audit stays queued if audit storage fails and is delivered after recovery', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const gamesDb = database();
  const auditDb = database();
  const env = { ...environment(gamesDb), AUDIT_DB: auditDb };
  const admin = await login(worker, env, 'baily', 'private-test-password-only');
  const brokenEnv = { ...env, AUDIT_DB: { prepare() { throw new Error('test audit unavailable'); } } };
  const reset = await request(worker, brokenEnv, '/api/admin/reset-password', post({ username: 'alex' }, admin));
  assert.equal(reset.status, 200);
  assert.equal(gamesDb.sqlite.prepare('SELECT COUNT(*) AS count FROM auth_audit_outbox').get().count, 1);
  const logs = await request(worker, env, '/api/admin/audit?action=password-reset', { headers: { Cookie: admin } });
  assert.equal((await logs.json()).entries[0].entity_id, 'alex');
  assert.equal(gamesDb.sqlite.prepare('SELECT COUNT(*) AS count FROM auth_audit_outbox').get().count, 0);
});

test('audit expires old entries, prevents actor misattribution, and reports database failure', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const db = database();
  const env = environment(db);
  const admin = await login(worker, env, 'baily', 'private-test-password-only');
  const ordinary = await login(worker, env, 'alex', 'commander-alex');
  const expiredId = randomUUID();
  db.sqlite.prepare('INSERT INTO audit_events VALUES (?, ?, ?, ?, ?, ?, ?, ?)').run(
    expiredId, new Date(Date.now() - 90 * 86400000 - 60000).toISOString(),
    'failed', 'request', 'Anonymous', 'Server', '', 'Request failed',
  );
  db.sqlite.prepare('INSERT INTO audit_event_details VALUES (?, ?)').run(expiredId, '{}');
  db.sqlite.prepare('INSERT INTO audit_events VALUES (?, ?, ?, ?, ?, ?, ?, ?)').run(
    randomUUID(), new Date(Date.now() - 90 * 86400000 + 60000).toISOString(),
    'failed', 'request', 'Anonymous', 'Server', '', 'Request failed',
  );
  const event = {
    id: randomUUID(), occurredAt: new Date().toISOString(), result: 'success',
    action: 'game-save', actor: 'baily', page: '/index.html', entityId: '',
  };
  await request(worker, env, '/api/audit/events', post({ events: [event] }, ordinary));
  const response = await request(worker, env, '/api/admin/audit', { headers: { Cookie: admin } });
  const data = await response.json();
  assert.equal(data.total, 2);
  assert.equal(data.entries.find((entry) => entry.id === event.id).actor, 'Anonymous');
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM audit_events').get().count, 2);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM audit_event_details WHERE event_id = ?').get(expiredId).count, 0);

  const brokenEnv = { ...env, AUDIT_DB: { prepare() { throw new Error('test database unavailable'); } } };
  const originalError = console.error;
  console.error = () => {};
  try {
    const failed = await request(worker, brokenEnv, '/api/auth/login', post({ username: 'alex', password: 'bad' }));
    assert.equal(failed.status, 401);
    assert.equal(failed.headers.get('X-Audit-Status'), 'unavailable');
    assert.equal((await request(worker, brokenEnv, '/api/admin/audit', { headers: { Cookie: admin } })).status, 503);
  } finally {
    console.error = originalError;
  }
});

test('browser queues changes and retries delivery without losing event ids', async () => {
  const values = new Map();
  const listeners = {};
  const sent = [];
  let online = false;
  const localStorage = {
    get length() { return values.size; },
    key: (index) => [...values.keys()][index],
    getItem: (key) => values.get(key) || null,
    setItem: (key, value) => values.set(key, value),
    removeItem: (key) => values.delete(key),
  };
  const document = {
    documentElement: { appendChild() {} },
    body: { appendChild() {} },
    createElement: () => ({ setAttribute() {}, style: {} }),
    addEventListener() {},
  };
  const window = {
    crypto: { randomUUID },
    fetch: async (url, options) => {
      if (!online) throw new Error('offline');
      const events = JSON.parse(options.body).events;
      sent.push(...events);
      return { ok: true, json: async () => ({ accepted: events.map((event) => event.id) }) };
    },
    setTimeout: () => 1,
    addEventListener: (name, handler) => { listeners[name] = handler; },
  };
  const context = vm.createContext({
    window, document, localStorage, crypto: window.crypto, location: { pathname: '/index.html' },
    MutationObserver: class { observe() {} },
    Element: class {},
    console: { error() {} },
    URL, TextEncoder,
  });
  vm.runInContext(fs.readFileSync('audit.js', 'utf8'), context);
  window.CommanderAudit.setUser({ username: 'alex' });
  const empty = { games: [], decks: [], deckLists: [], records: [], draftResults: [], powerLevels: {}, activeGame: null };
  window.CommanderAudit.recordChanges(empty, { ...empty, games: [{ id: 'test-game' }] });
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(values.size, 1);
  const queued = JSON.parse([...values.values()][0]);
  assert.equal(queued.action, 'game-save');
  online = true;
  listeners.online();
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(values.size, 0);
  assert.equal(sent.length, 1);
  assert.equal(sent[0].id, queued.id);
  assert.equal(sent[0].actor, 'alex');

  const originalGame = {
    id: 'test-game', date: '2026-01-01', notes: 'private note',
    playerRows: [{ player: 'Alex', commander: 'Atraxa', place: 1, kills: 1 }],
    liveSummary: { turnNumber: 8 },
  };
  const updatedGame = {
    ...originalGame, date: '2026-01-02', notes: 'password=do-not-log',
    playerRows: [{ player: 'Alex', commander: 'Atraxa', place: 1, kills: 2 }],
    liveSummary: { turnNumber: 9 },
  };
  window.CommanderAudit.recordChanges({ ...empty, games: [originalGame] }, { ...empty, games: [updatedGame] });
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(sent[1].action, 'game-update');
  assert.equal(sent[1].metadata.fields.Players, 'Alex');
  assert.deepEqual(JSON.parse(JSON.stringify(sent[1].metadata.changes)), [
    { field: 'Date', before: '2026-01-01', after: '2026-01-02' },
    { field: 'Kills', before: 'Alex: 1', after: 'Alex: 2' },
    { field: 'Winning turn', before: '8', after: '9' },
    { field: 'Notes', before: '[not logged]', after: '[changed; contents not logged]' },
  ]);
  assert.equal(JSON.stringify(sent[1]).includes('do-not-log'), false);

  const deck = { id: 'deck', name: 'Example', owner: 'Alex', commander: { name: 'Atraxa' }, cards: [{ name: 'Forest', count: 2 }] };
  const editedDeck = { ...deck, cards: [{ name: 'Forest', count: 3 }] };
  window.CommanderAudit.recordChanges({ ...empty, decks: [deck] }, { ...empty, decks: [editedDeck] });
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(JSON.parse(JSON.stringify(sent[2].metadata.changes)), [
    { field: 'Main deck card', item: 'Forest', before: '2', after: '3' },
  ]);
});
