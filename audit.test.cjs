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

test('server failures identify the affected authentication and deck services', async () => {
  const { recordServerFailure, validateClientEvents } = await import('./audit-service.mjs');
  const db = database();
  for (const path of ['/api/auth/session', '/api/deck-cards?name=private-card', '/api/decks/detail?id=private-id']) {
    await recordServerFailure(db, new Request(`https://example.test${path}`), 503, null);
  }
  const events = db.sqlite.prepare(`SELECT e.source, d.context FROM audit_events e
    JOIN audit_event_details d ON d.event_id = e.id ORDER BY e.rowid`).all();
  assert.deepEqual(events.map((event) => event.source), ['Server: authentication', 'Server: card search', 'Server: decks']);
  assert.deepEqual(events.map((event) => JSON.parse(event.context).target), ['authentication', 'card-search', 'deck-editor']);
  assert.doesNotMatch(JSON.stringify(events), /private-card|private-id/);
  const client = {
    id: randomUUID(), occurredAt: new Date().toISOString(), result: 'failed', action: 'network',
    actor: 'alex', page: '/index.html', entityId: '',
    metadata: { reason: 'invalid-response', target: 'authentication', status: 502 },
  };
  assert.ok(validateClientEvents([client], { username: 'alex' }));
});

test('deck service failures are not mislabeled as login failures', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const db = database();
  const env = { ...environment(db), GAMES_DB: { prepare() { throw new Error('synthetic database failure'); } } };
  const originalError = console.error;
  console.error = () => {};
  try {
    for (const [path, message] of [
      ['/api/auth/session', /Login service is unavailable/],
      ['/api/deck-cards', /Deck card service is unavailable/],
      ['/api/decks/detail', /Deck service is unavailable/],
    ]) {
      const response = await request(worker, env, path);
      assert.equal(response.status, 503);
      assert.match((await response.json()).error, message);
    }
  } finally {
    console.error = originalError;
  }
});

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

test('backup status accepts only the reporting secret and is visible only to admins', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const db = database();
  const env = { ...environment(db), BACKUP_STATUS_SECRET: 'a-test-secret-with-at-least-32-characters' };
  const admin = await login(worker, env, 'baily', 'private-test-password-only');
  const ordinary = await login(worker, env, 'alex', 'commander-alex');
  const report = (secret, runId) => request(worker, env, '/api/backup-status/report', {
    method: 'POST', headers: { Authorization: `Bearer ${secret}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ runId }),
  });
  assert.equal((await report('wrong', '123')).status, 403);
  assert.equal((await report(env.BACKUP_STATUS_SECRET, 'invalid')).status, 400);
  assert.equal((await request(worker, env, '/api/admin/backup-status', { headers: { Cookie: ordinary } })).status, 403);
  assert.equal((await report(env.BACKUP_STATUS_SECRET, '123')).status, 200);
  const status = await request(worker, env, '/api/admin/backup-status', { headers: { Cookie: admin } });
  const body = await status.json();
  assert.equal(body.configured, true);
  assert.equal(body.backup.run_id, '123');
  assert.ok(Number.isFinite(Date.parse(body.backup.completed_at)));
});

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

test('new player accounts are audited with their usernames', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const db = database();
  const env = environment(db);
  const admin = await login(worker, env, 'baily', 'private-test-password-only');
  db.sqlite.exec("PRAGMA foreign_keys = OFF; INSERT INTO game_participants (game_id, position, player, commander) VALUES ('g1', 0, 'Zed Newcomer', 'Test')");
  assert.equal((await request(worker, env, '/api/decks/owners', { headers: { Cookie: admin } })).status, 200);
  assert.equal((await request(worker, env, '/api/decks/owners', { headers: { Cookie: admin } })).status, 200);
  const logs = await (await request(worker, env, '/api/admin/audit?action=account-create', { headers: { Cookie: admin } })).json();
  assert.equal(logs.total, 1);
  assert.equal(logs.entries[0].detail, 'Account created for Zed Newcomer (username: zed)');
  assert.equal(logs.entries[0].entity_id, 'zed');
  assert.equal(logs.entries[0].result, 'success');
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
  const documentListeners = {};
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
    addEventListener(name, handler) { documentListeners[name] = handler; },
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
    window, document, localStorage, crypto: window.crypto,
    location: { pathname: '/index.html', href: 'https://example.test/index.html', origin: 'https://example.test' },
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

  documentListeners.invalid({ target: { name: 'player', value: 'private value', validity: { valueMissing: true } } });
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(sent[3].metadata, { reason: 'field-required', field: 'player' });
  documentListeners.invalid({ target: { id: 'draft-placement', validity: { rangeUnderflow: true } } });
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(sent[4].metadata, { reason: 'field-range', field: 'placement' });
  documentListeners.invalid({ target: { id: 'live-starting-life', validity: { stepMismatch: true } } });
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(sent[5].metadata, { reason: 'field-step', field: 'starting life' });
  documentListeners.invalid({ target: { id: 'constructor', validity: { typeMismatch: true } } });
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(sent[6].metadata, { reason: 'field-format', field: '' });
  assert.equal(JSON.stringify(sent).includes('private value'), false);

  listeners.error({ target: { tagName: 'IMG', src: 'https://example.test/api/commander-image?url=private-value' } });
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(sent[7].metadata, { reason: 'image-load', target: 'card-image' });
  listeners.error({
    target: window, error: { name: 'TypeError', message: 'private-value' },
    filename: 'https://example.test/playtest/playtest.js?private-value', lineno: 123,
  });
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(sent[8].metadata, { reason: 'script-error', errorType: 'TypeError', script: 'playtest', line: 123 });
  listeners.unhandledrejection({ reason: {
    name: 'QuotaExceededError', message: 'private-value',
    stack: 'QuotaExceededError: private-value\n    at save (https://example.test/playtest/playtest.js?v=1:456:7)',
  } });
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(sent[9].metadata, { reason: 'promise-rejection', errorType: 'QuotaExceededError', script: 'playtest', line: 456 });
  listeners.error({ target: window, error: { name: 'private-value' }, filename: 'https://other.test/playtest/playtest.js', lineno: 8 });
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(sent[10].metadata, { reason: 'script-error' });
  assert.equal(JSON.stringify(sent).includes('private-value'), false);

  const { validateClientEvents } = await import('./audit-service.mjs');
  const acceptedFailures = validateClientEvents(sent.slice(7, 11), { username: 'alex' });
  assert.equal(acceptedFailures.length, 4);
  assert.deepEqual(acceptedFailures[1].metadata, sent[8].metadata);
  assert.equal(validateClientEvents([{ ...sent[8], metadata: { ...sent[8].metadata, script: 'private-value' } }], { username: 'alex' }), null);
  assert.equal(validateClientEvents([{ ...sent[8], metadata: { ...sent[8].metadata, line: -1 } }], { username: 'alex' }), null);

  localStorage.setItem = () => { throw Object.assign(new Error('quota'), { name: 'QuotaExceededError' }); };
  window.CommanderAudit.failure('storage', { reason: 'storage-quota', operation: 'write', storageItem: 'selected-card', errorType: 'QuotaExceededError', valueLength: 13 });
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(sent[11].action, 'storage');
  assert.equal(sent[11].metadata.reason, 'storage-quota');
  assert.ok(validateClientEvents([sent[11]], { username: 'alex' }));
});

test('repeated status renders do not flood logs and card failures identify their source', () => {
  const events = [];
  let observe;
  class FakeElement {
    constructor(id) {
      this.id = id;
      this.textContent = '';
      this.hidden = false;
      this.isError = true;
      this.classList = { contains: () => this.isError };
    }
    closest(selector) {
      if (selector === '[hidden]') return this.hidden ? this : null;
      return this.isError ? this : null;
    }
  }
  const window = {
    crypto: { randomUUID }, fetch: async () => {}, setTimeout: () => 1,
    addEventListener() {},
  };
  const context = vm.createContext({
    window, crypto: window.crypto,
    document: { documentElement: {}, addEventListener() {} },
    localStorage: { setItem: (key, value) => events.push(JSON.parse(value)) },
    location: { pathname: '/deckbuilder.html', href: 'https://example.test/deckbuilder.html', origin: 'https://example.test' },
    MutationObserver: class { constructor(callback) { observe = callback; } observe() {} },
    Element: FakeElement, URL, TextEncoder, console,
  });
  vm.runInContext(fs.readFileSync('audit.js', 'utf8'), context);
  const image = new FakeElement('deck-builder-image-status');
  image.textContent = 'Private image failure';
  image.hidden = true;
  observe([{ target: image, type: 'childList' }]);
  assert.equal(events.length, 0);
  image.hidden = false;
  observe([{ target: image, type: 'attributes' }]);
  observe([{ target: image, type: 'childList' }]);
  assert.equal(events.length, 1);
  assert.equal(events[0].metadata.target, 'card-image');
  assert.doesNotMatch(JSON.stringify(events), /Private image failure/);
  image.isError = false;
  observe([{ target: image, type: 'attributes' }]);
  image.isError = true;
  observe([{ target: image, type: 'attributes' }]);
  assert.equal(events.length, 2);
  const recommendation = new FakeElement('deck-builder-recommendation-status');
  recommendation.textContent = 'Unable to search';
  observe([{ target: recommendation, type: 'childList' }]);
  assert.equal(events[2].metadata.target, 'card-search');
});

test('live game validation records specific safe reasons through the audit pipeline', async () => {
  const liveSource = fs.readFileSync('livegame.js', 'utf8');
  const modalSource = fs.readFileSync('shared-live-modal.js', 'utf8');
  const adminSource = fs.readFileSync('admin-logs.js', 'utf8');
  const extract = (source, pattern) => {
    const match = source.match(pattern);
    assert.ok(match);
    return match[0];
  };
  const events = [];
  const context = vm.createContext({
    window: { CommanderAudit: { failure: (action, metadata) => events.push({ action, metadata }) } },
    showLiveModal: async () => {},
    liveReady: true, liveBlocked: false, activeGameState: null, liveSetupInFlight: false,
    LIVE_MAX_PLAYERS: 6, liveStartingLifeInput: { value: '40' },
    getLiveSetupRows: () => context.rows,
    rows: [{ player: 'Alex' }, { player: ' alex ' }],
  });
  vm.runInContext(extract(liveSource, /^function getDuplicatePlayerName\(rows\) \{[\s\S]*?^\}/m), context);
  vm.runInContext(extract(modalSource, /^async function promptLiveAlert\([\s\S]*?^\}/m), context);
  vm.runInContext(extract(liveSource, /^async function startLiveGame\(\) \{[\s\S]*?^\}/m), context);
  await context.startLiveGame();
  context.rows = [{ player: 'Alex' }];
  await context.startLiveGame();
  context.rows = [{ player: 'Alex' }, { player: 'Sam' }];
  context.liveStartingLifeInput.value = '0';
  await context.startLiveGame();
  assert.deepEqual(events.map((event) => event.metadata.reason), ['live-duplicate-player', 'live-player-count', 'live-starting-life']);

  const { validateClientEvents, insertAuditEvents } = await import('./audit-service.mjs');
  const db = database();
  const submitted = events.map((event) => ({
    id: randomUUID(), occurredAt: new Date().toISOString(), result: 'failed',
    ...event, actor: 'alex', page: '/livegame.html', entityId: '',
  }));
  const accepted = validateClientEvents(submitted, { username: 'alex' });
  assert.ok(accepted);
  await insertAuditEvents(db, accepted);
  const stored = JSON.parse(db.sqlite.prepare('SELECT context FROM audit_event_details WHERE event_id = ?').get(submitted[0].id).context);
  assert.deepEqual(stored, { reason: 'live-duplicate-player' });
  assert.equal(JSON.stringify(stored).includes('Alex'), false);
  vm.runInContext(extract(adminSource, /^  function failureExplanation\(entry\) \{[\s\S]*?^  \}/m), context);
  assert.match(context.failureExplanation({ metadata: stored }), /same player.*more than once/i);
  assert.equal(validateClientEvents([{ ...submitted[0], metadata: { reason: 'password=private' } }], { username: 'alex' }), null);
});

test('draft validation records the relevant invalid category', async () => {
  const source = fs.readFileSync('drafts.js', 'utf8');
  const definition = source.match(/^  async function handleEntrySubmit\(event\) \{[\s\S]*?^  \}/m);
  assert.ok(definition);
  const reasons = [];
  const context = vm.createContext({
    draftWinsInput: { value: '0' }, draftLossesInput: { value: '0' }, draftTiesInput: { value: '0' },
    draftPlacementInput: { value: '1' }, draftPlayerInput: { value: '' }, draftSetInput: { value: 'Example' },
    officialSets: [{ name: 'Example', code: 'EXM' }],
    window: { CommanderAudit: { failure: (action, metadata) => reasons.push(metadata.reason) } },
    setStatus() {},
  });
  vm.runInContext(definition[0], context);
  const event = { preventDefault() {} };
  await context.handleEntrySubmit(event);
  context.draftPlayerInput.value = 'Alex';
  context.draftSetInput.value = 'Unknown';
  await context.handleEntrySubmit(event);
  context.draftSetInput.value = 'Example';
  context.draftWinsInput.value = '-1';
  await context.handleEntrySubmit(event);
  context.draftWinsInput.value = '0';
  context.draftPlacementInput.value = '0';
  await context.handleEntrySubmit(event);
  assert.deepEqual(reasons, ['draft-player', 'draft-set', 'draft-record', 'draft-placement']);
});

test('new validation reasons are accepted and displayed without exposing raw metadata', async () => {
  const { validateClientEvents } = await import('./audit-service.mjs');
  const source = fs.readFileSync('admin-logs.js', 'utf8');
  const definition = source.match(/^  function failureExplanation\(entry\) \{[\s\S]*?^  \}/m);
  assert.ok(definition);
  const context = vm.createContext({});
  vm.runInContext(definition[0], context);
  const reasons = [
    'field-required', 'field-range', 'field-step', 'field-format',
    'live-player-count', 'live-duplicate-player', 'live-starting-life',
    'live-swap-players', 'live-rematch-players', 'live-restore-players',
    'draft-player', 'draft-set', 'draft-record', 'draft-placement',
    'card-token-section', 'card-duplicate', 'card-commander-legality', 'card-commander-pairing',
  ];
  const events = reasons.map((reason) => ({
    id: randomUUID(), occurredAt: new Date().toISOString(), result: 'failed',
    action: 'validation', actor: 'alex', page: '/livegame.html', entityId: '',
    metadata: { reason, raw: 'private value' },
  }));
  const accepted = validateClientEvents(events, { username: 'alex' });
  assert.equal(accepted.length, reasons.length);
  for (const event of accepted) {
    assert.deepEqual(Object.keys(event.metadata), ['reason']);
    assert.notEqual(context.failureExplanation(event), 'No more specific explanation was captured for this event.');
  }
});

test('storage audit metadata is allowlisted and survives persistence', async () => {
  const { validateClientEvents, insertAuditEvents } = await import('./audit-service.mjs');
  const db = database();
  const event = {
    id: randomUUID(), occurredAt: new Date().toISOString(), result: 'failed', action: 'storage',
    actor: 'alex', page: '/deckbuilder.html', entityId: '',
    metadata: { reason: 'storage-quota', operation: 'write', storageItem: 'selected-card',
      errorType: 'QuotaExceededError', valueLength: 123, raw: 'private value' },
  };
  const accepted = validateClientEvents([event], { username: 'alex' });
  assert.ok(accepted);
  await insertAuditEvents(db, accepted);
  const stored = JSON.parse(db.sqlite.prepare('SELECT context FROM audit_event_details WHERE event_id = ?').get(event.id).context);
  assert.deepEqual(stored, { reason: 'storage-quota', operation: 'write', storageItem: 'selected-card', errorType: 'QuotaExceededError', valueLength: 123 });
  assert.equal(validateClientEvents([{ ...event, metadata: { ...event.metadata, storageItem: 'private key' } }], { username: 'alex' }), null);
  assert.equal(validateClientEvents([{ ...event, metadata: { ...event.metadata, errorType: 'private value' } }], { username: 'alex' }), null);
  assert.equal(validateClientEvents([{ ...event, metadata: { ...event.metadata, operation: 'read' } }], { username: 'alex' }), null);
  const playtest = { ...event, metadata: { ...event.metadata, storageItem: 'playtest-session' } };
  assert.equal(validateClientEvents([playtest], { username: 'alex' })[0].metadata.storageItem, 'playtest-session');
});
