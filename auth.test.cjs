const assert = require('node:assert/strict');
const { test } = require('node:test');
const { pbkdf2Sync, createHmac } = require('node:crypto');
const { DatabaseSync } = require('node:sqlite');
const { EventEmitter } = require('node:events');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { playersFromSnapshot } = require('./scripts/auth-players.cjs');
const { adminConfigTarget, configureAdminPassword, promptPassword } = require('./scripts/set-admin-password.cjs');

const salt = Buffer.alloc(16, 7);
function verifier(password) {
  return `fast1:${createHmac('sha256', salt).update('commander-admin-password-v1\0').update(password).digest('base64url')}`;
}
function legacyVerifier(password, message) {
  const key = pbkdf2Sync(password, salt, 600000, 32, 'sha256');
  return createHmac('sha256', key).update(message).digest('base64url');
}
const adminPassword = 'private-test-password-only';
const sqlite = new DatabaseSync(':memory:');
sqlite.exec(fs.readFileSync('migrations/games.sql', 'utf8'));
const catalogSqlite = new DatabaseSync(':memory:');
catalogSqlite.exec(fs.readFileSync('migrations/scryfall-catalog.sql', 'utf8'));
const authDb = {
  prepare(sql) {
    return {
      all: async () => ({ results: sqlite.prepare(sql).all() }),
      bind(...args) {
        return {
          first: async () => sqlite.prepare(sql).get(...args),
          run: async () => sqlite.prepare(sql).run(...args),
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
const env = {
  SESSION_SECRET: 'test-secret-with-more-than-thirty-two-bytes',
  AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([
    { username: 'baily', displayName: 'Baily Example' },
    { username: 'alex', displayName: 'Alex Example' },
  ])).toString('base64url'),
  ADMIN_PASSWORD_SALT: salt.toString('base64url'),
  ADMIN_PASSWORD_VERIFIER: verifier(adminPassword),
  LOGIN_RATE_LIMITER: { limit: async () => ({ success: true }) },
  RESET_RATE_LIMITER: { limit: async () => ({ success: true }) },
  GAMES_DB: authDb,
  ASSETS: { fetch: async () => new Response('asset') },
  AUDIT_DB: {
    prepare: () => ({ bind: () => ({}) }),
    batch: async () => [],
  },
};
const catalogDb = {
  prepare(sql) {
    return {
      bind(...args) {
        return { all: async () => ({ success: true, results: catalogSqlite.prepare(sql).all(...args) }) };
      },
    };
  },
};

async function call(path, options = {}, config = env) {
  const { default: worker } = await import('./auth-worker.mjs');
  return worker.fetch(new Request(`https://example.test${path}`, options), config);
}

function post(body) {
  return {
    method: 'POST',
    headers: { Origin: 'https://example.test', 'Content-Type': 'application/json', 'CF-Connecting-IP': '192.0.2.1' },
    body: JSON.stringify(body),
  };
}

test('login and reset rate limits use separate per-IP allowances before database access', async () => {
  const production = JSON.parse(fs.readFileSync('wrangler.production.jsonc', 'utf8'));
  const local = JSON.parse(fs.readFileSync('wrangler.auth.jsonc', 'utf8'));
  const names = ['LOGIN_RATE_LIMITER', 'RESET_RATE_LIMITER'];
  const limits = [10, 3];
  for (const config of [production, local]) {
    assert.deepEqual(names.map((name) => {
      const binding = config.ratelimits.find((entry) => entry.name === name);
      return binding && binding.simple;
    }), limits.map((limit) => ({ limit, period: 60 })));
  }
  const makeLimiter = (limit) => {
    const counts = new Map();
    return { async limit({ key }) {
      const count = counts.get(key) || 0;
      counts.set(key, count + 1);
      return { success: count < limit };
    } };
  };
  const configured = {
    ...env,
    LOGIN_RATE_LIMITER: makeLimiter(limits[0]),
    RESET_RATE_LIMITER: makeLimiter(limits[1]),
  };
  const attempt = (route, ip = '192.0.2.1', config = configured) => call(route, {
    ...post({ username: 'unknown', password: 'wrong' }),
    headers: { ...post({}).headers, 'CF-Connecting-IP': ip },
  }, config);
  for (let i = 0; i < limits[0]; i++) assert.equal((await attempt('/api/auth/login')).status, 401);
  for (let i = 0; i < limits[1]; i++) assert.equal((await attempt('/api/auth/password-reset-request')).status, 202);
  const noDatabase = {
    ...configured,
    GAMES_DB: { prepare() { throw new Error('unexpected database access'); } },
    AUDIT_DB: { prepare() { throw new Error('unexpected audit access'); } },
  };
  for (const route of ['/api/auth/login', '/api/auth/password-reset-request']) {
    const blocked = await attempt(route, '192.0.2.1', noDatabase);
    assert.equal(blocked.status, 429);
    assert.match((await blocked.json()).error, /too many/i);
    assert.equal(blocked.headers.get('X-Audit-Status'), null);
  }
  assert.equal((await attempt('/api/auth/login', '192.0.2.2')).status, 401);
  assert.equal((await attempt('/api/auth/password-reset-request', '192.0.2.2')).status, 202);
  const localRequest = post({ username: 'unknown', password: 'wrong' });
  delete localRequest.headers['CF-Connecting-IP'];
  assert.equal((await call('/api/auth/login', localRequest, { ...configured, LOCAL_RATE_LIMIT_KEY: 'local-preview' })).status, 401);
});

test('authentication rate limiting fails closed when the IP or limiter is unavailable', async () => {
  const originalError = console.error;
  console.error = () => {};
  try {
    const body = post({ username: 'alex', password: 'commander-alex' });
    const cases = [
      [body, { ...env, LOGIN_RATE_LIMITER: undefined }],
      [{ ...body, headers: { Origin: 'https://example.test', 'Content-Type': 'application/json' } }, env],
      [body, { ...env, LOGIN_RATE_LIMITER: { limit: async () => { throw new Error('unavailable'); } } }],
      [body, { ...env, LOGIN_RATE_LIMITER: { limit: async () => ({}) } }],
    ];
    for (const [options, config] of cases) {
      const response = await call('/api/auth/login', options, {
        ...config,
        GAMES_DB: { prepare() { throw new Error('unexpected database access'); } },
        AUDIT_DB: { prepare() { throw new Error('unexpected audit access'); } },
      });
      assert.equal(response.status, 503);
      assert.equal(response.headers.get('X-Audit-Status'), null);
    }
  } finally {
    console.error = originalError;
  }
});

async function completePlayerLogin(username = 'alex') {
  const login = await call('/api/auth/login', post({ username, password: `commander-${username}` }));
  const cookie = login.headers.get('Set-Cookie').split(';')[0];
  const changed = await call('/api/auth/password', {
    ...post({ newPassword: 'new-test-password-only' }),
    headers: { ...post({}).headers, Cookie: cookie },
  });
  assert.equal(changed.status, 200);
  return changed.headers.get('Set-Cookie').split(';')[0];
}

test('recorded players receive unique first-name usernames', () => {
  const players = playersFromSnapshot({
    games: [
      { players: ['Baily Example', 'Alex Brown', 'Alex2 Person'] },
      { playerRows: [{ player: 'Alex White' }, { player: 'baily example' }] },
    ],
    draftResults: [{ player: 'Not In A Game' }],
  });
  assert.deepEqual(players.map((player) => player.username), ['alex', 'alex3', 'alex2', 'baily']);
  assert.throws(() => playersFromSnapshot({ games: [] }), /no recorded players/i);
});

test('production login setup is separate, retains existing files, and requires an administrator', async () => {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-production-auth-test-'));
  try {
    const scripts = path.join(directory, 'scripts');
    fs.mkdirSync(scripts);
    for (const name of ['seed-auth.cjs', 'auth-players.cjs']) {
      fs.copyFileSync(path.join(__dirname, 'scripts', name), path.join(scripts, name));
    }
    const snapshot = path.join(directory, 'snapshot.json');
    fs.writeFileSync(snapshot, JSON.stringify({ games: [{ players: ['Baily Example', 'Alex Example'] }] }));
    const preview = path.join(directory, '.dev.vars.auth');
    fs.writeFileSync(preview, 'existing preview');
    const script = path.join(scripts, 'seed-auth.cjs');
    const output = execFileSync(process.execPath, [script, '--production', snapshot], { encoding: 'utf8' });
    const production = path.join(directory, '.dev.vars.production');
    const content = fs.readFileSync(production, 'utf8');
    const values = Object.fromEntries(content.trim().split('\n').map((line) => {
      const separator = line.indexOf('=');
      return [line.slice(0, separator), line.slice(separator + 1)];
    }));
    assert.deepEqual(JSON.parse(Buffer.from(values.AUTH_PLAYERS_BASE64, 'base64url').toString('utf8'))
      .map((player) => player.username), ['alex', 'baily']);
    assert.match(values.SESSION_SECRET, /^[a-f0-9]{64}$/);
    assert.equal(output.includes(values.SESSION_SECRET), false);
    assert.equal(fs.readFileSync(preview, 'utf8'), 'existing preview');
    assert.throws(() => execFileSync(process.execPath, [script, '--production', snapshot], { stdio: 'pipe' }));
    assert.equal(fs.readFileSync(production, 'utf8'), content);
    configureAdminPassword(production, adminPassword, adminPassword);
    const configuredValues = Object.fromEntries(fs.readFileSync(production, 'utf8').trim().split('\n').map((line) => {
      const separator = line.indexOf('=');
      return [line.slice(0, separator), line.slice(separator + 1)];
    }));
    const configured = { ...env, ...configuredValues };
    const admin = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }), configured);
    assert.equal((await admin.json()).user.isAdmin, true);
    const player = await call('/api/auth/login', post({ username: 'alex', password: 'commander-alex' }), configured);
    assert.equal((await player.json()).user.mustChangePassword, true);
    fs.unlinkSync(production);
    fs.writeFileSync(snapshot, JSON.stringify({ games: [{ players: ['Alex Example'] }] }));
    assert.throws(() => execFileSync(process.execPath, [script, '--production', snapshot], { stdio: 'pipe' }));
    assert.equal(fs.existsSync(production), false);
    assert.equal(path.basename(adminConfigTarget([])), '.dev.vars.auth');
    assert.equal(path.basename(adminConfigTarget(['--production'])), '.dev.vars.production');
    assert.throws(() => adminConfigTarget(['--invalid']), /Usage/);
  } finally {
    fs.rmSync(directory, { recursive: true, force: true });
  }
});

test('new recorded players receive stable accounts, even when first names collide', async () => {
  sqlite.exec('DELETE FROM auth_players; DELETE FROM game_participants; DELETE FROM games; DELETE FROM auth_credentials');
  sqlite.prepare('INSERT INTO games VALUES (?, ?, ?, ?, ?, ?, ?)')
    .run('roster-test', '2026-01-01', '', 0, 0, '{}', '{}');
  const addPlayer = sqlite.prepare('INSERT INTO game_participants VALUES (?, ?, ?, ?)');
  addPlayer.run('roster-test', 0, 'Alex Zulu', '');
  addPlayer.run('roster-test', 2, '', '');
  const firstLogin = await call('/api/auth/login', post({ username: 'alex2', password: 'commander-alex2' }));
  assert.equal(firstLogin.status, 200);
  assert.equal((await firstLogin.json()).user.mustChangePassword, true);

  addPlayer.run('roster-test', 1, 'Alex Alpha', '');
  assert.equal((await call('/api/auth/login', post({ username: 'alex2', password: 'commander-alex2' }))).status, 200);
  const newLogin = await call('/api/auth/login', post({ username: 'alex3', password: 'commander-alex3' }));
  assert.equal((await newLogin.json()).user.displayName, 'Alex Alpha');
  const admin = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }));
  const roster = await call('/api/decks/owners', { headers: { Cookie: admin.headers.get('Set-Cookie').split(';')[0] } });
  assert.equal((await roster.json()).players.find((player) => player.username === 'alex2').displayName, 'Alex Zulu');
  sqlite.exec('DELETE FROM auth_players; DELETE FROM game_participants; DELETE FROM games');
});

test('new player reset requests register accounts without assigning another player their natural username', async () => {
  sqlite.exec('DELETE FROM auth_players; DELETE FROM game_participants; DELETE FROM games; DELETE FROM auth_reset_requests');
  sqlite.prepare('INSERT INTO games VALUES (?, ?, ?, ?, ?, ?, ?)')
    .run('roster-test', '2026-01-01', '', 0, 0, '{}', '{}');
  const addPlayer = sqlite.prepare('INSERT INTO game_participants VALUES (?, ?, ?, ?)');
  addPlayer.run('roster-test', 0, 'Alex New', '');
  addPlayer.run('roster-test', 1, 'Alex2 Person', '');
  assert.equal((await call('/api/auth/password-reset-request', post({ username: 'alex2' }))).status, 202);
  assert.equal(sqlite.prepare('SELECT username FROM auth_reset_requests WHERE username = ?').get('alex2').username, 'alex2');
  assert.equal((await (await call('/api/auth/login', post({ username: 'alex2', password: 'commander-alex2' }))).json()).user.displayName, 'Alex2 Person');
  assert.equal((await (await call('/api/auth/login', post({ username: 'alex3', password: 'commander-alex3' }))).json()).user.displayName, 'Alex New');
  const admin = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }));
  addPlayer.run('roster-test', 2, 'Casey New', '');
  const reset = await call('/api/admin/reset-password', {
    ...post({ username: 'casey' }),
    headers: { ...post({}).headers, Cookie: admin.headers.get('Set-Cookie').split(';')[0] },
  });
  assert.equal(reset.status, 200);
  assert.equal((await (await call('/api/auth/login', post({ username: 'casey', password: 'commander-casey' }))).json()).user.mustChangePassword, true);
  sqlite.exec('DELETE FROM auth_players; DELETE FROM game_participants; DELETE FROM games; DELETE FROM auth_reset_requests; DELETE FROM auth_credentials; DELETE FROM auth_audit_outbox');
});

test('login validates recorded player and retains a signed session until logout', async () => {
  const unknown = await call('/api/auth/login', post({ username: 'unknown', password: 'commander-unknown' }));
  assert.equal(unknown.status, 401);
  const wrong = await call('/api/auth/login', post({ username: 'baily', password: 'wrong' }));
  assert.equal(wrong.status, 401);
  assert.equal((await call('/api/auth/login', post({ username: 'baily', password: 'commander-baily' }))).status, 401);
  const login = await call('/api/auth/login', post({ username: ' BAILY ', password: adminPassword }));
  assert.equal(login.status, 200);
  assert.equal((await login.json()).user.displayName, 'Baily Example');
  const cookie = login.headers.get('Set-Cookie');
  assert.match(cookie, /HttpOnly/);
  assert.match(cookie, /Secure/);
  const sessionCookie = cookie.split(';')[0];
  const session = await call('/api/auth/session', { headers: { Cookie: sessionCookie } });
  assert.equal((await session.json()).user.username, 'baily');
  const forged = await call('/api/auth/session', { headers: { Cookie: `${sessionCookie}x` } });
  assert.equal((await forged.json()).user, null);
  const removedPlayer = await call('/api/auth/session', { headers: { Cookie: sessionCookie } }, {
    ...env, AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([{ username: 'other', displayName: 'Other' }])).toString('base64url'),
  });
  assert.equal((await removedPlayer.json()).user, null);
  const originalNow = Date.now;
  try {
    Date.now = () => originalNow() + 366 * 24 * 60 * 60 * 1000;
    const expired = await call('/api/auth/session', { headers: { Cookie: sessionCookie } });
    assert.equal((await expired.json()).user.username, 'baily');
  } finally {
    Date.now = originalNow;
  }
  const logout = await call('/api/auth/logout', {
    ...post({}), headers: { ...post({}).headers, Cookie: sessionCookie },
  });
  assert.match(logout.headers.get('Set-Cookie'), /Max-Age=0/);
  assert.equal((await (await call('/api/auth/session', { headers: { Cookie: sessionCookie } })).json()).user, null);
  const nextLogin = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }));
  const nextCookie = nextLogin.headers.get('Set-Cookie').split(';')[0];
  assert.notEqual(nextCookie, sessionCookie);
  assert.equal((await (await call('/api/auth/session', { headers: { Cookie: nextCookie } })).json()).user.username, 'baily');
});

test('only private-password admin sessions can access the admin page', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  const missingConfig = { ...env };
  delete missingConfig.ADMIN_PASSWORD_SALT;
  delete missingConfig.ADMIN_PASSWORD_VERIFIER;
  assert.equal((await call('/api/auth/login', post({ username: 'baily', password: 'commander-baily' }), missingConfig)).status, 503);
  assert.equal((await call('/api/auth/login', post({ username: 'alex', password: 'commander-alex' }), missingConfig)).status, 200);
  for (const route of ['/admin-logs', '/admin-logs.html', '/%61dmin-logs.html']) {
    assert.equal((await call(route)).status, 403);
  }
  const ordinaryCookie = await completePlayerLogin();
  assert.equal((await call('/admin-logs.html', { headers: { Cookie: ordinaryCookie } })).status, 403);

  const payload = Buffer.from(JSON.stringify({ username: 'baily', expires: Date.now() + 60000 })).toString('base64url');
  const signature = createHmac('sha256', env.SESSION_SECRET).update(payload).digest('base64url');
  const oldCookie = `commander_identity=${payload}.${signature}`;
  assert.equal((await call('/admin-logs.html', { headers: { Cookie: oldCookie } })).status, 403);
  assert.equal((await (await call('/api/auth/session', { headers: { Cookie: oldCookie } })).json()).user, null);

  const adminLogin = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }));
  assert.equal((await adminLogin.clone().json()).user.isAdmin, true);
  const adminCookie = adminLogin.headers.get('Set-Cookie').split(';')[0];
  const page = await call('/admin-logs.html', { headers: { Cookie: adminCookie } });
  assert.equal(page.status, 200);
  assert.match(page.headers.get('Cache-Control'), /no-store/);
  const rotated = { ...env, ADMIN_PASSWORD_VERIFIER: verifier('another-private-password') };
  assert.equal((await call('/admin-logs.html', { headers: { Cookie: adminCookie } }, rotated)).status, 403);
});

test('database usage is admin-only and uses the configured per-database limit', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  const ordinaryCookie = await completePlayerLogin();
  const adminLogin = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }));
  const adminCookie = adminLogin.headers.get('Set-Cookie').split(';')[0];
  const config = {
    ...env,
    D1_DATABASE_LIMIT_BYTES: '500000000',
    GAMES_DB: {
      ...authDb,
      prepare(sql) {
        return sql === 'SELECT 1'
          ? { run: async () => ({ success: true, meta: { size_after: 11100160 } }) }
          : authDb.prepare(sql);
      },
    },
  };
  const route = '/api/admin/database-usage';
  assert.equal((await call(route, {}, config)).status, 403);
  assert.equal((await call(route, { headers: { Cookie: ordinaryCookie } }, config)).status, 403);
  const options = { headers: { Cookie: adminCookie } };
  const response = await call(route, options, config);
  assert.equal(response.status, 200);
  assert.match(response.headers.get('Cache-Control'), /no-store/);
  assert.deepEqual(await response.json(), { sizeBytes: 11100160, limitBytes: 500000000 });
  const paid = await call(route, options, { ...config, D1_DATABASE_LIMIT_BYTES: '10000000000' });
  assert.equal((await paid.json()).limitBytes, 10000000000);
  assert.equal((await call(route, { ...options, method: 'POST' }, config)).status, 405);
  for (const limit of [undefined, '0', '-1', '500 MB', '9007199254740992']) {
    const invalid = await call(route, options, { ...config, D1_DATABASE_LIMIT_BYTES: limit });
    assert.equal(invalid.status, 503);
    assert.match((await invalid.json()).error, /limit.*configured/i);
  }
});

test('catalog status is admin-only and reports import and refresh status', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  const ordinaryCookie = await completePlayerLogin();
  const adminLogin = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }));
  const adminCookie = adminLogin.headers.get('Set-Cookie').split(';')[0];
  const options = { headers: { Cookie: adminCookie } };
  const route = '/api/admin/catalog-status';
  assert.equal((await call(route)).status, 403);
  assert.equal((await call(route, { headers: { Cookie: ordinaryCookie } })).status, 403);
  assert.deepEqual(await (await call(route, options)).json(), { configured: false });
  let state = null;
  const config = { ...env, SCRYFALL_DB: { prepare: (sql) => ({ bind: () => ({
    all: async () => ({ success: true, results: sql.includes('sqlite_master') ? [] : state ? [state] : [], meta: { size_after: 12345 } }),
  }) }) } };
  assert.deepEqual(await (await call(route, options, config)).json(), { configured: true, imported: false, sizeBytes: 12345 });
  state = { completed_at: '2026-01-01T00:00:00Z', cards_refreshed_at: '2026-01-02T00:00:00Z',
    prices_refreshed_at: '2026-01-03T00:00:00Z', auxiliary_refreshed_at: null };
  assert.deepEqual(await (await call(route, options, config)).json(), {
    configured: true, imported: true, sizeBytes: 12345,
    refreshed: { cards: state.cards_refreshed_at, prices: state.prices_refreshed_at, auxiliary: state.completed_at },
    listsRefreshedAt: null,
  });
  assert.equal((await call(route, { ...options, method: 'POST' }, config)).status, 405);
});

test('deck owner roster and transfers require an authenticated administrator', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  const ordinaryCookie = await completePlayerLogin();
  const adminLogin = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }));
  const adminCookie = adminLogin.headers.get('Set-Cookie').split(';')[0];
  assert.equal((await call('/api/decks/owners')).status, 401);
  assert.equal((await call('/api/decks/owners', { headers: { Cookie: ordinaryCookie } })).status, 403);
  const roster = await call('/api/decks/owners', { headers: { Cookie: adminCookie } });
  assert.deepEqual(await roster.json(), { players: [
    { username: 'baily', displayName: 'Baily Example' },
    { username: 'alex', displayName: 'Alex Example' },
  ] });
  const transfer = {
    method: 'PATCH',
    headers: { Origin: 'https://example.test', 'Content-Type': 'application/json', Cookie: ordinaryCookie },
    body: JSON.stringify({ id: 'deck', revision: 'a'.repeat(36), ownerUserId: 'alex', isAdmin: true }),
  };
  assert.equal((await call('/api/decks/detail', transfer)).status, 403);
  transfer.headers.Cookie = adminCookie;
  transfer.headers.Origin = 'https://other.example';
  assert.equal((await call('/api/decks/detail', transfer)).status, 403);
});

test('temporary passwords require a change and admin reset revokes existing sessions', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  const legacyPayload = Buffer.from(JSON.stringify({ username: 'alex', expires: Date.now() + 60000 })).toString('base64url');
  const legacySignature = createHmac('sha256', env.SESSION_SECRET).update(legacyPayload).digest('base64url');
  const legacyCookie = `commander_identity=${legacyPayload}.${legacySignature}`;
  const upgraded = await call('/api/auth/session', { headers: { Cookie: legacyCookie } });
  assert.equal((await upgraded.clone().json()).user.mustChangePassword, true);
  assert.match(upgraded.headers.get('Set-Cookie'), /Max-Age=2147483647/);
  assert.equal((await (await call('/api/auth/session', { headers: { Cookie: legacyCookie } })).json()).user, null);
  const temporary = await call('/api/auth/login', post({ username: 'alex', password: 'commander-alex' }));
  assert.equal((await temporary.clone().json()).user.mustChangePassword, true);
  const temporaryCookie = temporary.headers.get('Set-Cookie').split(';')[0];
  assert.equal((await call('/api/games/options', { headers: { Cookie: temporaryCookie } })).status, 401);
  assert.equal((await (await call('/api/auth/session', { headers: { Cookie: temporaryCookie } })).json()).user.mustChangePassword, true);
  const changeHeaders = { ...post({}).headers, Cookie: temporaryCookie };
  assert.equal((await call('/api/auth/password', { ...post({ newPassword: 'short' }), headers: changeHeaders })).status, 400);
  const changed = await call('/api/auth/password', { ...post({ newPassword: 'new-test-password-only' }), headers: changeHeaders });
  assert.equal(changed.status, 200);
  const cookie = changed.headers.get('Set-Cookie').split(';')[0];
  assert.equal((await (await call('/api/auth/session', { headers: { Cookie: temporaryCookie } })).json()).user, null);
  assert.equal((await call('/api/auth/login', post({ username: 'alex', password: 'commander-alex' }))).status, 401);
  assert.equal((await call('/api/auth/login', post({ username: 'alex', password: 'new-test-password-only' }))).status, 200);
  const row = sqlite.prepare('SELECT * FROM auth_credentials WHERE username = ?').get('alex');
  assert.equal(JSON.stringify(row).includes('new-test-password-only'), false);
  assert.match(row.verifier, /^fast1:/);
  assert.equal((await call('/api/auth/password', {
    ...post({ currentPassword: 'wrong', newPassword: 'another-test-password' }),
    headers: { ...post({}).headers, Cookie: cookie },
  })).status, 401);
  assert.equal((await call('/api/admin/reset-password', {
    ...post({ username: 'alex' }), headers: { ...post({}).headers, Cookie: cookie },
  })).status, 403);
  const admin = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }));
  const adminCookie = admin.headers.get('Set-Cookie').split(';')[0];
  const adminHeaders = { ...post({}).headers, Cookie: adminCookie };
  assert.equal((await call('/api/admin/reset-password', { ...post({ username: 'baily' }), headers: adminHeaders })).status, 400);
  assert.equal((await call('/api/admin/reset-password', { ...post({ username: 'alex' }), headers: adminHeaders })).status, 200);
  assert.equal((await (await call('/api/auth/session', { headers: { Cookie: cookie } })).json()).user, null);
  assert.equal((await call('/api/auth/login', post({ username: 'alex', password: 'new-test-password-only' }))).status, 401);
  const resetLogin = await call('/api/auth/login', post({ username: 'alex', password: 'commander-alex' }));
  const resetCookie = resetLogin.headers.get('Set-Cookie').split(';')[0];
  assert.equal((await resetLogin.json()).user.mustChangePassword, true);
  assert.equal((await call('/api/admin/reset-password', { ...post({ username: 'alex' }), headers: adminHeaders })).status, 200);
  assert.equal((await call('/api/auth/password', {
    ...post({ newPassword: 'new-test-password-only' }),
    headers: { ...post({}).headers, Cookie: resetCookie },
  })).status, 401);
});

test('legacy player credentials upgrade on login without changing passwords or sessions', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  const password = 'legacy-player-test-password';
  const oldVerifier = legacyVerifier(password, 'commander-user-password-v1');
  sqlite.prepare('INSERT INTO auth_credentials (username, salt, verifier, revision, must_change) VALUES (?, ?, ?, ?, 0)')
    .run('alex', salt.toString('base64url'), oldVerifier, 'legacy-revision');
  const payload = Buffer.from(JSON.stringify({ username: 'alex', credentialVersion: 'legacy-revision', sessionId: 'old-session' })).toString('base64url');
  const signature = createHmac('sha256', env.SESSION_SECRET).update(payload).digest('base64url');
  const oldCookie = `commander_identity=${payload}.${signature}`;

  assert.equal((await call('/api/auth/login', post({ username: 'alex', password: 'wrong' }))).status, 401);
  assert.equal(sqlite.prepare('SELECT verifier FROM auth_credentials WHERE username = ?').get('alex').verifier, oldVerifier);
  const login = await call('/api/auth/login', post({ username: 'alex', password }));
  assert.equal(login.status, 200);
  const cookie = login.headers.get('Set-Cookie').split(';')[0];
  const upgraded = sqlite.prepare('SELECT verifier, revision FROM auth_credentials WHERE username = ?').get('alex');
  assert.match(upgraded.verifier, /^fast1:/);
  assert.equal(upgraded.revision, 'legacy-revision');
  assert.equal((await (await call('/api/auth/session', { headers: { Cookie: oldCookie } })).json()).user.username, 'alex');
  assert.equal((await (await call('/api/auth/session', { headers: { Cookie: cookie } })).json()).user.username, 'alex');
  assert.equal((await call('/api/auth/login', post({ username: 'alex', password }))).status, 200);
});

test('legacy administrator configuration remains usable locally', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  const legacy = { ...env, ADMIN_PASSWORD_VERIFIER: legacyVerifier(adminPassword, 'commander-admin-password-v1') };
  assert.equal((await call('/api/auth/login', post({ username: 'baily', password: adminPassword }), legacy)).status, 200);
  assert.equal((await call('/api/auth/login', post({ username: 'baily', password: 'wrong' }), legacy)).status, 401);
});

test('administrator can change their private password and restore it through the existing configuration', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  const login = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }));
  const cookie = login.headers.get('Set-Cookie').split(';')[0];
  const changed = await call('/api/auth/password', {
    ...post({ currentPassword: adminPassword, newPassword: 'new-admin-private-password' }),
    headers: { ...post({}).headers, Cookie: cookie },
  });
  assert.equal(changed.status, 200);
  assert.equal((await (await call('/api/auth/session', { headers: { Cookie: cookie } })).json()).user, null);
  assert.equal((await call('/api/auth/login', post({ username: 'baily', password: adminPassword }))).status, 401);
  assert.equal((await call('/api/auth/login', post({ username: 'baily', password: 'new-admin-private-password' }))).status, 200);
  const replacement = { ...env, ADMIN_PASSWORD_VERIFIER: verifier('another-private-password') };
  assert.equal((await call('/api/auth/login', post({ username: 'baily', password: 'another-private-password' }), replacement)).status, 200);
});

test('card lookup endpoints serve catalog hits without contacting Scryfall', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  catalogSqlite.exec('DELETE FROM scryfall_rulings; DELETE FROM scryfall_prices; DELETE FROM scryfall_cards; DELETE FROM scryfall_taggings; DELETE FROM scryfall_tags; DELETE FROM scryfall_lists; DELETE FROM scryfall_import;');
  const oracleId = '123e4567-e89b-12d3-a456-426614174000';
  const card = {
    object: 'card', id: 'catalog-card', oracle_id: oracleId, illustration_id: 'catalog-art',
    name: 'Catalog Example', lang: 'en', released_at: '2025-01-01', color_identity: ['W'],
    type_line: 'Legendary Creature', legalities: { commander: 'legal' }, game_changer: false,
    games: ['paper'], edhrec_rank: 1,
  };
  catalogSqlite.prepare('INSERT INTO scryfall_cards VALUES (?, ?, ?, ?, ?, ?, ?, ?)')
    .run(card.id, oracleId, card.illustration_id, card.name, card.lang, 'set', '1', JSON.stringify(card));
  const token = { object: 'card', id: 'catalog-token', name: 'Catalog Token', lang: 'en',
    type_line: 'Token Creature', color_identity: [], released_at: '2025-01-01' };
  catalogSqlite.prepare('INSERT INTO scryfall_cards VALUES (?, ?, ?, ?, ?, ?, ?, ?)')
    .run(token.id, null, null, token.name, token.lang, 'set', '2', JSON.stringify(token));
  const banned = { name: 'Banned // Back', card_faces: [{ name: 'Banned' }, { name: 'Back' }],
    legalities: { commander: 'banned' } };
  catalogSqlite.prepare('INSERT INTO scryfall_cards VALUES (?, ?, ?, ?, ?, ?, ?, ?)')
    .run('banned', null, null, banned.name, 'en', 'set', '3', JSON.stringify(banned));
  catalogSqlite.prepare('INSERT INTO scryfall_rulings VALUES (?, ?)').run(oracleId, JSON.stringify({
    object: 'ruling', oracle_id: oracleId, published_at: '2025-01-02', comment: 'Catalog ruling.',
  }));
  catalogSqlite.prepare(`INSERT INTO scryfall_import (id, completed_at, counts, prices_refreshed_at)
    VALUES (1, ?, '{}', ?)`).run('2026-01-01', '2026-01-01');
  catalogSqlite.prepare('INSERT INTO scryfall_tags VALUES (?, ?, ?, ?)')
    .run('flicker-tag', 'oracle', 'flicker', JSON.stringify({ child_ids: [] }));
  catalogSqlite.prepare('INSERT INTO scryfall_taggings VALUES (?, ?, ?)').run('flicker-tag', oracleId, '{}');
  catalogSqlite.prepare('INSERT INTO scryfall_prices VALUES (?, ?)').run(card.id, JSON.stringify({ usd: '2.50' }));
  const list = catalogSqlite.prepare('INSERT INTO scryfall_lists VALUES (?, ?, ?)');
  const refreshed = new Date().toISOString();
  list.run('keyword-abilities', JSON.stringify(['Flying']), refreshed);
  list.run('keyword-actions', JSON.stringify(['Scry']), refreshed);
  list.run('ability-words', JSON.stringify(['Landfall']), refreshed);
  list.run('sets', JSON.stringify([{ code: 'abc', name: 'Example Set', set_type: 'expansion',
    digital: false, released_at: '2025-01-01' }]), refreshed);
  const cookie = await completePlayerLogin();
  const config = { ...env, SCRYFALL_DB: catalogDb };
  const originalFetch = globalThis.fetch;
  let fetchCalls = 0;
  globalThis.fetch = async () => {
    fetchCalls += 1;
    throw new Error('Scryfall should not be called for a catalog hit');
  };
  try {
    const headers = { Cookie: cookie };
    const keywords = await call('/api/keywords', { headers }, config);
    assert.deepEqual(await keywords.json(), { keywordAbilities: ['Flying'], keywordActions: ['Scry'], abilityWords: ['Landfall'] });
    const sets = await call('/api/drafts/sets', { headers }, config);
    assert.deepEqual((await sets.json()).sets, [{ code: 'abc', name: 'Example Set', releasedAt: '2025-01-01' }]);
    const rulings = await call('/api/cards/rulings?name=Catalog%20Example', { headers }, config);
    assert.deepEqual((await rulings.json()).rulings, [
      { publishedAt: '2025-01-02', comment: 'Catalog ruling.' },
    ]);
    const lookup = await call('/api/deck-cards?mode=card&name=Catalog%20Example', { headers }, config);
    assert.equal((await lookup.json()).card.id, 'catalog-card');
    const tokenLookup = await call('/api/deck-cards?mode=token-card&name=Catalog%20Token', { headers }, config);
    assert.equal((await tokenLookup.json()).card.id, 'catalog-token');
    const banList = await call('/api/deck-cards?mode=banned', { headers }, config);
    assert.deepEqual((await banList.json()).names, ['Banned // Back', 'Banned', 'Back']);
    const flicker = await call('/api/deck-cards?mode=recommendations&category=custom&identity=w&page=1&ability=blink', { headers }, config);
    assert.equal((await flicker.json()).cards[0].priceUsd, '2.50');
    const collection = await call('/api/deck-cards', {
      method: 'POST',
      headers: { ...post({}).headers, Cookie: cookie },
      body: JSON.stringify({ names: ['Catalog Example'] }),
    }, config);
    assert.equal((await collection.json()).cards[0].id, 'catalog-card');
    const arts = await call(`/api/deck-cards?mode=art&oracleId=${oracleId}`, { headers }, config);
    assert.equal((await arts.json()).prints[0].id, 'catalog-card');
    assert.equal(fetchCalls, 0);
  } finally {
    globalThis.fetch = originalFetch;
  }
});

test('autocomplete preserves upstream substring results and missing tokens fall back to Scryfall', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  const cookie = await completePlayerLogin();
  const config = { ...env, SCRYFALL_DB: catalogDb };
  const originalFetch = globalThis.fetch;
  const requests = [];
  globalThis.fetch = async (target) => {
    const url = new URL(target);
    requests.push(url);
    if (url.pathname === '/cards/autocomplete') return Response.json({ data: ['Catalog Example', 'Other Catalog Card'] });
    return Response.json({ data: [{ object: 'card', id: 'remote-token', name: 'Remote Token',
      type_line: 'Token Creature', color_identity: [] }] });
  };
  try {
    const headers = { Cookie: cookie };
    const autocomplete = await call('/api/cards/autocomplete?q=Catalog', { headers }, config);
    assert.deepEqual((await autocomplete.json()).names, ['Catalog Example', 'Other Catalog Card']);
    const token = await call('/api/deck-cards?mode=token-card&name=Remote%20Token', { headers }, config);
    assert.equal((await token.json()).card.id, 'remote-token');
    assert.deepEqual(requests.map((url) => url.pathname), ['/cards/autocomplete', '/cards/search']);
  } finally {
    globalThis.fetch = originalFetch;
  }
});

test('Scryfall cooldown blocks fallback requests without blocking catalog hits', async () => {
  sqlite.exec('DELETE FROM auth_credentials');
  const card = { object: 'card', id: 'cooldown-card', name: 'Cooldown Example', color_identity: [],
    oracle_id: 'cooldown-oracle', lang: 'en', games: ['paper'], edhrec_rank: 1,
    legalities: { commander: 'legal' }, released_at: '2025-01-01' };
  catalogSqlite.prepare('INSERT OR REPLACE INTO scryfall_cards VALUES (?, ?, ?, ?, ?, ?, ?, ?)')
    .run(card.id, card.oracle_id, null, card.name, 'en', 'set', '1', JSON.stringify(card));
  catalogSqlite.prepare(`INSERT OR IGNORE INTO scryfall_import (id, completed_at, counts, prices_refreshed_at)
    VALUES (1, ?, '{}', ?)`).run('2026-01-01', '2026-01-01');
  catalogSqlite.prepare('INSERT OR REPLACE INTO scryfall_tags VALUES (?, ?, ?, ?)')
    .run('cooldown-tag', 'oracle', 'flicker', JSON.stringify({ child_ids: [] }));
  catalogSqlite.prepare('INSERT INTO scryfall_taggings VALUES (?, ?, ?)').run('cooldown-tag', card.oracle_id, '{}');
  catalogSqlite.prepare('INSERT OR REPLACE INTO scryfall_prices VALUES (?, ?)').run(card.id, 'null');
  const cookie = await completePlayerLogin();
  const config = { ...env, SCRYFALL_DB: catalogDb };
  const originalFetch = globalThis.fetch;
  const originalCaches = globalThis.caches;
  const entries = new Map();
  let requests = 0;
  globalThis.caches = { default: {
    match: async (key) => entries.get(key)?.clone(),
    put: async (key, response) => { entries.set(key, response.clone()); },
  } };
  globalThis.fetch = async () => {
    requests += 1;
    return new Response('', { status: 429 });
  };
  try {
    const headers = { Cookie: cookie };
    const missing = await call('/api/deck-cards?mode=card&name=Absent', { headers }, config);
    assert.equal(missing.status, 429);
    const local = await call('/api/deck-cards?mode=card&name=Cooldown%20Example', { headers }, config);
    assert.equal(local.status, 200);
    assert.equal((await local.json()).card.id, card.id);
    const collection = await call('/api/deck-cards', {
      method: 'POST',
      headers: { ...post({}).headers, Cookie: cookie },
      body: JSON.stringify({ names: [card.name] }),
    }, config);
    assert.equal(collection.status, 200);
    const localSearch = await call('/api/deck-cards?mode=recommendations&category=custom&identity=c&page=1&ability=blink', { headers }, config);
    assert.equal(localSearch.status, 200);
    assert.equal((await localSearch.json()).cards[0].id, card.id);
    const unsupportedSearch = await call('/api/deck-cards?mode=recommendations&category=custom&identity=c&page=1&ability=blink&cardType=creature', { headers }, config);
    assert.equal(unsupportedSearch.status, 429);
    const fallback = await call('/api/cards/autocomplete?q=Absent', { headers }, config);
    assert.equal(fallback.status, 429);
    assert.equal(requests, 1);
  } finally {
    globalThis.fetch = originalFetch;
    if (originalCaches === undefined) delete globalThis.caches;
    else globalThis.caches = originalCaches;
  }
});

test('local card images use the existing Cloudflare proxy, while deployed Workers fetch Scryfall directly', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  sqlite.exec('DELETE FROM auth_credentials');
  const cookie = await completePlayerLogin();
  const image = 'https://cards.scryfall.io/large/back/a/b/print.jpg?123';
  const requested = [];
  const originalFetch = globalThis.fetch;
  globalThis.fetch = async (target) => {
    requested.push(String(target));
    return new Response('image', { headers: { 'Content-Type': 'image/jpeg' } });
  };
  try {
    const path = `/api/commander-image?url=${encodeURIComponent(image)}`;
    const local = await worker.fetch(new Request(`http://127.0.0.1:18743${path}`, { headers: { Cookie: cookie } }), env);
    assert.equal(local.status, 200);
    assert.equal(local.headers.get('Content-Type'), 'image/jpeg');
    assert.equal(requested[0], `https://commander.cards45and12.workers.dev/api/commander-image?src=${encodeURIComponent(image)}`);
    const deployed = await call(path, { headers: { Cookie: cookie } });
    assert.equal(deployed.status, 200);
    assert.equal(requested[1], image);
    const invalid = await worker.fetch(new Request('http://127.0.0.1:18743/api/commander-image?url=https%3A%2F%2Fexample.org%2Fimage.jpg', {
      headers: { Cookie: cookie },
    }), env);
    assert.equal(invalid.status, 400);
    assert.equal(requested.length, 2);
  } finally {
    globalThis.fetch = originalFetch;
  }
});

test('admin setup preserves local configuration and never echoes the password', async () => {
  const input = new EventEmitter();
  input.setRawMode = () => {};
  input.resume = () => {};
  input.pause = () => {};
  let outputText = '';
  const output = { write: (text) => { outputText += text; } };
  const prompt = promptPassword('Password: ', input, output);
  for (const character of adminPassword) input.emit('keypress', character, { name: character });
  input.emit('keypress', '\r', { name: 'return' });
  assert.equal(await prompt, adminPassword);
  assert.equal(outputText, 'Password: \n');

  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-auth-test-'));
  const file = path.join(directory, 'vars');
  try {
    fs.writeFileSync(file, 'SESSION_SECRET=existing-secret\nADMIN_PASSWORD_SALT=old\nADMIN_PASSWORD_VERIFIER=old\n');
    assert.throws(() => configureAdminPassword(file, 'short', 'short'), /at least 16/);
    assert.throws(() => configureAdminPassword(file, adminPassword, 'different-password'), /do not match/);
    configureAdminPassword(file, adminPassword, adminPassword);
    const text = fs.readFileSync(file, 'utf8');
    assert.match(text, /^SESSION_SECRET=existing-secret$/m);
    assert.equal(text.includes(adminPassword), false);
    const values = Object.fromEntries(text.trim().split('\n').map((line) => {
      const separator = line.indexOf('=');
      return [line.slice(0, separator), line.slice(separator + 1)];
    }));
    const configured = { ...env, ...values, SESSION_SECRET: env.SESSION_SECRET };
    const login = await call('/api/auth/login', post({ username: 'baily', password: adminPassword }), configured);
    assert.equal(login.status, 200);
  } finally {
    fs.unlinkSync(file);
    fs.rmdirSync(directory);
  }
});

test('login rejects cross-origin requests and oversized bodies', async () => {
  const crossOrigin = post({ username: 'baily', password: 'commander-baily' });
  crossOrigin.headers.Origin = 'https://other.example';
  assert.equal((await call('/api/auth/login', crossOrigin)).status, 403);
  assert.equal((await call('/api/auth/login', post({ username: 'x'.repeat(5000), password: '' }))).status, 401);
  assert.equal((await call('/api/auth/login')).status, 405);
});
