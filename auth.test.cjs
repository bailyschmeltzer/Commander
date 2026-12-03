const assert = require('node:assert/strict');
const { test } = require('node:test');
const { pbkdf2Sync, createHmac } = require('node:crypto');
const { EventEmitter } = require('node:events');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { playersFromSnapshot } = require('./scripts/auth-players.cjs');
const { configureAdminPassword, promptPassword } = require('./scripts/set-admin-password.cjs');

const salt = Buffer.alloc(16, 7);
function verifier(password) {
  const key = pbkdf2Sync(password, salt, 600000, 32, 'sha256');
  return createHmac('sha256', key).update('commander-admin-password-v1').digest('base64url');
}
const adminPassword = 'private-test-password-only';
const env = {
  SESSION_SECRET: 'test-secret-with-more-than-thirty-two-bytes',
  AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([
    { username: 'baily', displayName: 'Baily Example' },
    { username: 'alex', displayName: 'Alex Example' },
  ])).toString('base64url'),
  ADMIN_PASSWORD_SALT: salt.toString('base64url'),
  ADMIN_PASSWORD_VERIFIER: verifier(adminPassword),
  ASSETS: { fetch: async () => new Response('asset') },
  AUDIT_DB: {
    prepare: () => ({ bind: () => ({}) }),
    batch: async () => [],
  },
};

async function call(path, options = {}, config = env) {
  const { default: worker } = await import('./auth-worker.mjs');
  return worker.fetch(new Request(`https://example.test${path}`, options), config);
}

function post(body) {
  return {
    method: 'POST',
    headers: { Origin: 'https://example.test', 'Content-Type': 'application/json' },
    body: JSON.stringify(body),
  };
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
    assert.equal((await expired.json()).user, null);
  } finally {
    Date.now = originalNow;
  }
  const logout = await call('/api/auth/logout', post({}));
  assert.match(logout.headers.get('Set-Cookie'), /Max-Age=0/);
});

test('only private-password admin sessions can access the admin page', async () => {
  const missingConfig = { ...env };
  delete missingConfig.ADMIN_PASSWORD_SALT;
  delete missingConfig.ADMIN_PASSWORD_VERIFIER;
  assert.equal((await call('/api/auth/login', post({ username: 'baily', password: 'commander-baily' }), missingConfig)).status, 503);
  assert.equal((await call('/api/auth/login', post({ username: 'alex', password: 'commander-alex' }), missingConfig)).status, 200);
  for (const route of ['/admin-logs', '/admin-logs.html', '/%61dmin-logs.html']) {
    assert.equal((await call(route)).status, 403);
  }
  const ordinaryLogin = await call('/api/auth/login', post({ username: 'alex', password: 'commander-alex' }));
  assert.equal((await ordinaryLogin.clone().json()).user.isAdmin, false);
  const ordinaryCookie = ordinaryLogin.headers.get('Set-Cookie').split(';')[0];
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
