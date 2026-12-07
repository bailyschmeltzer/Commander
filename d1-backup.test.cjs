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
const wrangler = path.join(root, 'node_modules', 'wrangler', 'bin', 'wrangler.js');
const target = '11111111-2222-4333-8444-555555555555';

function run(args, options = {}) {
  return spawnSync(process.execPath, args, { cwd: root, encoding: 'utf8', ...options });
}

function success(result) {
  assert.equal(result.status, 0, `${result.stdout}\n${result.stderr}`);
}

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
  const production = JSON.parse(fs.readFileSync(path.join(root, 'wrangler.production.jsonc'))).d1_databases[0].database_id;
  assert.notEqual(run([guardScript, schema], {
    env: { ...env, TARGET_DATABASE_ID: production, CONFIRM_RESTORE: `RESTORE ${production}` }
  }).status, 0);
  fs.writeFileSync(schema, JSON.stringify([{ success: true, results: [{ name: 'games' }] }]));
  assert.notEqual(run([guardScript, schema], { env }).status, 0);
  fs.writeFileSync(schema, JSON.stringify([{ success: false, results: [] }]));
  assert.notEqual(run([guardScript, schema], { env }).status, 0);
});

test('local D1 export encrypts and imports into an isolated D1 database', (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-d1-roundtrip-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const config = path.join(dir, 'wrangler.json');
  const sql = path.join(dir, 'source.sql');
  const encrypted = path.join(dir, 'backup.enc');
  const restored = path.join(dir, 'restored.sql');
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
    "CREATE TABLE games (id TEXT PRIMARY KEY, title TEXT); CREATE TABLE audit (id TEXT PRIMARY KEY, game_id TEXT REFERENCES games(id), action TEXT); CREATE INDEX audit_game ON audit(game_id); INSERT INTO games VALUES ('1', 'synthetic'); INSERT INTO audit VALUES ('2', '1', 'created');"]));
  const query = "SELECT name FROM sqlite_schema WHERE substr(name, 1, 7) != 'sqlite_' AND name != '_cf_KV';";
  const guardEnv = { ...env, TARGET_DATABASE_ID: target, CONFIRM_RESTORE: `RESTORE ${target}` };
  const schema = path.join(dir, 'schema.json');
  const empty = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', query]);
  success(empty);
  fs.writeFileSync(schema, empty.stdout);
  success(run([guardScript, schema], { env: guardEnv }));
  success(cli(['d1', 'export', 'SOURCE', '--local', '--output', sql]));
  success(run([cryptoScript, 'encrypt', sql, encrypted], { env }));
  success(run([cryptoScript, 'decrypt', encrypted, restored], { env }));
  success(cli(['d1', 'execute', 'DEST', '--local', '--file', restored]));
  const result = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', 'SELECT * FROM games']);
  success(result);
  assert.deepEqual(JSON.parse(result.stdout)[0].results, [{ id: '1', title: 'synthetic' }]);
  const audit = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', 'SELECT * FROM audit']);
  success(audit);
  assert.deepEqual(JSON.parse(audit.stdout)[0].results, [{ id: '2', game_id: '1', action: 'created' }]);
  const foreignKeys = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', 'PRAGMA foreign_key_check']);
  success(foreignKeys);
  assert.deepEqual(JSON.parse(foreignKeys.stdout)[0].results, []);
  const nonempty = cli(['d1', 'execute', 'DEST', '--local', '--json', '--command', query]);
  success(nonempty);
  fs.writeFileSync(schema, nonempty.stdout);
  assert.notEqual(run([guardScript, schema], { env: guardEnv }).status, 0);
});
