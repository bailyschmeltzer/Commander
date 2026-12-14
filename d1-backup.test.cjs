const { test } = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { spawnSync } = require('node:child_process');

const root = __dirname;
const cryptoScript = path.join(root, 'scripts', 'd1-backup-crypto.cjs');
const guardScript = path.join(root, 'scripts', 'validate-d1-restore.cjs');
const productionGuardScript = path.join(root, 'scripts', 'validate-d1-production-restore.cjs');
const timeTravelGuardScript = path.join(root, 'scripts', 'validate-d1-time-travel-restore.cjs');
const prepareProductionScript = path.join(root, 'scripts', 'prepare-d1-production-restore.cjs');
const verifyProductionScript = path.join(root, 'scripts', 'verify-d1-production-restore.cjs');
const wrangler = path.join(root, 'node_modules', 'wrangler', 'bin', 'wrangler.js');
const target = '11111111-2222-4333-8444-555555555555';
const production = 'bc42d6a1-f258-4d8e-92b7-bfba2f44dd23';

function run(args, options = {}) {
  return spawnSync(process.execPath, args, { cwd: root, encoding: 'utf8', ...options });
}

function success(result) {
  assert.equal(result.status, 0, `${result.stdout}\n${result.stderr}`);
}

test('backup reporting requires an HTTPS endpoint, secret and successful response', async () => {
  const { reportBackup } = require('./scripts/report-d1-backup.cjs');
  const args = { url: 'https://example.test/api/backup-status/report', secret: 'x'.repeat(32), runId: '123' };
  let sent;
  await reportBackup(args, async (url, options) => {
    sent = { url: url.href, ...options };
    return { ok: true };
  });
  assert.equal(sent.url, args.url);
  assert.equal(sent.redirect, 'error');
  assert.deepEqual(JSON.parse(sent.body), { runId: '123' });
  await assert.rejects(() => reportBackup({ ...args, url: 'http://example.test/api/backup-status/report' }), /HTTPS/);
  await assert.rejects(() => reportBackup(args, async () => ({ ok: false, status: 503 })), /HTTP 503/);
});

test('authenticated backup round trip rejects wrong keys and tampering', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-d1-test-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const sql = path.join(dir, 'source.sql');
  const encrypted = path.join(dir, 'backup.enc');
  const restored = path.join(dir, 'restored.sql');
  const key = crypto.randomBytes(32).toString('base64');
  const env = { ...process.env, D1_BACKUP_KEY: key };
  fs.writeFileSync(sql, "CREATE TABLE sample (value TEXT); INSERT INTO sample VALUES ('private');");
  success(run([cryptoScript, 'encrypt', sql, encrypted], { env }));
  assert.equal(fs.readFileSync(encrypted).includes(Buffer.from('private')), false);
  success(run([cryptoScript, 'decrypt', encrypted, restored], { env }));
  assert.deepEqual(fs.readFileSync(restored), fs.readFileSync(sql));
  fs.unlinkSync(restored);
  const wrongKey = { ...env, D1_BACKUP_KEY: crypto.randomBytes(32).toString('base64') };
  assert.notEqual(run([cryptoScript, 'decrypt', encrypted, restored], { env: wrongKey }).status, 0);
  assert.equal(fs.existsSync(restored), false);
  const bytes = fs.readFileSync(encrypted);
  bytes[bytes.length - 17] ^= 1;
  fs.writeFileSync(encrypted, bytes);
  assert.notEqual(run([cryptoScript, 'decrypt', encrypted, restored], { env }).status, 0);
  assert.equal(fs.existsSync(restored), false);
  assert.notEqual(run([cryptoScript, 'check-key'], { env: { ...env, D1_BACKUP_KEY: 'bad' } }).status, 0);
});

test('restore guard rejects production, missing confirmation and nonempty targets', (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-d1-guard-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const schema = path.join(dir, 'schema.json');
  const env = { ...process.env, TARGET_DATABASE_ID: target, CONFIRM_RESTORE: `RESTORE ${target}` };
  fs.writeFileSync(schema, JSON.stringify([{ success: true, results: [] }]));
  success(run([guardScript, schema], { env }));
  assert.notEqual(run([guardScript, schema], { env: { ...env, CONFIRM_RESTORE: 'RESTORE' } }).status, 0);
  assert.notEqual(run([guardScript, schema], {
    env: { ...env, TARGET_DATABASE_ID: production, CONFIRM_RESTORE: `RESTORE ${production}` }
  }).status, 0);
  fs.writeFileSync(schema, JSON.stringify([{ success: true, results: [{ name: 'games' }] }]));
  assert.notEqual(run([guardScript, schema], { env }).status, 0);
  fs.writeFileSync(schema, JSON.stringify([{ success: false, results: [] }]));
  assert.notEqual(run([guardScript, schema], { env }).status, 0);
});

test('production restore requires exact configured target confirmation', () => {
  const confirmation = `RESTORE PRODUCTION commander-production ${production}`;
  success(run([productionGuardScript], {
    env: { ...process.env, CONFIRM_PRODUCTION_RESTORE: confirmation }
  }));
  assert.notEqual(run([productionGuardScript], {
    env: { ...process.env, CONFIRM_PRODUCTION_RESTORE: 'RESTORE PRODUCTION' }
  }).status, 0);
});

test('Time Travel restore validates a target and requires an explicit production confirmation', () => {
  const confirmation = `RESTORE PRODUCTION commander-production ${production}`;
  const common = { ...process.env, CONFIRM_PRODUCTION_RESTORE: confirmation };
  success(run([timeTravelGuardScript], {
    env: { ...common, RESTORE_POINT_TYPE: 'timestamp', RESTORE_TIMESTAMP: '2026-12-01T04:05:06Z' }
  }));
  success(run([timeTravelGuardScript], {
    env: {
      ...common,
      RESTORE_POINT_TYPE: 'bookmark',
      RESTORE_BOOKMARK: '00000085-0000024c-00004c6d-8e61117bf38d7adb71b934ebbf891683'
    }
  }));
  assert.notEqual(run([timeTravelGuardScript], {
    env: { ...common, RESTORE_POINT_TYPE: 'timestamp', RESTORE_TIMESTAMP: 'not-a-date' }
  }).status, 0);
  assert.notEqual(run([timeTravelGuardScript], {
    env: { ...common, CONFIRM_PRODUCTION_RESTORE: '', RESTORE_POINT_TYPE: 'timestamp', RESTORE_TIMESTAMP: '2026-12-01T04:05:06Z' }
  }).status, 0);
});

test('encrypted D1 export safely replaces an existing isolated database', (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-d1-roundtrip-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const config = path.join(dir, 'wrangler.json');
  const sql = path.join(dir, 'source.sql');
  const encrypted = path.join(dir, 'backup.enc');
  const restored = path.join(dir, 'restored.sql');
  const combined = path.join(dir, 'combined.sql');
  const schema = path.join(dir, 'schema.json');
  const expected = path.join(dir, 'expected.json');
  const actual = path.join(dir, 'actual.json');
  const foreignKeysPath = path.join(dir, 'foreign-keys.json');
  const env = { ...process.env, D1_BACKUP_KEY: crypto.randomBytes(32).toString('base64') };
  fs.writeFileSync(config, JSON.stringify({
    name: 'commander-d1-test',
    compatibility_date: '2026-08-27',
    d1_databases: [
      { binding: 'SOURCE', database_name: 'source', database_id: 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa' },
      { binding: 'DEST', database_name: 'destination', database_id: target }
    ]
  }));
  const cli = (args) => run([wrangler, ...args, '--config', config], { cwd: dir, env });
  success(cli(['d1', 'execute', 'SOURCE', '--local', '--command',
    "CREATE TABLE games (id TEXT PRIMARY KEY, title TEXT); CREATE TABLE audit (id TEXT PRIMARY KEY, game_id TEXT REFERENCES games(id), action TEXT); CREATE INDEX audit_game ON audit(game_id); CREATE VIEW games_view AS SELECT id FROM games; INSERT INTO games VALUES ('1', 'synthetic'); INSERT INTO audit VALUES ('2', '1', 'created');"]));
  success(cli(['d1', 'execute', 'DEST', '--local', '--command',
    "CREATE TABLE games (id TEXT PRIMARY KEY, title TEXT); CREATE TABLE audit (id TEXT PRIMARY KEY, game_id TEXT REFERENCES games(id), action TEXT); CREATE TABLE old_data (id TEXT PRIMARY KEY); CREATE VIEW obsolete_view AS SELECT id FROM old_data; INSERT INTO games VALUES ('old', 'stale'); INSERT INTO audit VALUES ('stale-audit', 'old', 'old'); INSERT INTO old_data VALUES ('stale');"]));
  const schemaQuery = "SELECT type, name FROM sqlite_schema WHERE substr(name, 1, 7) != 'sqlite_' AND substr(name, 1, 4) != '_cf_' AND type IN ('table', 'view', 'index', 'trigger') ORDER BY type, name;";
  const before = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', schemaQuery]);
  success(before);
  fs.writeFileSync(schema, before.stdout);
  success(cli(['d1', 'export', 'SOURCE', '--local', '--output', sql]));
  success(run([cryptoScript, 'encrypt', sql, encrypted], { env }));
  success(run([cryptoScript, 'decrypt', encrypted, restored], { env }));
  success(run([prepareProductionScript, schema, restored, combined]));
  const restore = cli(['d1', 'execute', 'DEST', '--local', '--json', '--file', combined]);
  success(restore);
  const result = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', 'SELECT * FROM games']);
  success(result);
  assert.deepEqual(JSON.parse(result.stdout)[0].results, [{ id: '1', title: 'synthetic' }]);
  const obsolete = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', "SELECT name FROM sqlite_schema WHERE name IN ('old_data', 'obsolete_view')"]);
  success(obsolete);
  assert.deepEqual(JSON.parse(obsolete.stdout)[0].results, []);
  const audit = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', 'SELECT * FROM audit']);
  success(audit);
  assert.deepEqual(JSON.parse(audit.stdout)[0].results, [{ id: '2', game_id: '1', action: 'created' }]);
  const sourceSchema = cli(['d1', 'execute', 'SOURCE', '--local', '--json', '--command', schemaQuery]);
  success(sourceSchema);
  fs.writeFileSync(expected, sourceSchema.stdout);
  const actualSchema = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', schemaQuery]);
  success(actualSchema);
  fs.writeFileSync(actual, actualSchema.stdout);
  const foreignKeyResult = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', 'PRAGMA foreign_key_check']);
  success(foreignKeyResult);
  assert.deepEqual(JSON.parse(foreignKeyResult.stdout)[0].results, []);
  fs.writeFileSync(foreignKeysPath, foreignKeyResult.stdout);
  success(run([verifyProductionScript, expected, actual, foreignKeysPath]));
  fs.writeFileSync(foreignKeysPath, JSON.stringify([{ success: true, results: [{ table: 'audit' }] }]));
  assert.notEqual(run([verifyProductionScript, expected, actual, foreignKeysPath]).status, 0);
  fs.writeFileSync(actual, JSON.stringify([{ success: true, results: [{ type: 'table', name: 'wrong' }] }]));
  assert.notEqual(run([verifyProductionScript, expected, actual, foreignKeysPath]).status, 0);
});
