const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { DatabaseSync } = require('node:sqlite');
const { pathToFileURL } = require('node:url');

const root = path.resolve(__dirname, '..');
const args = process.argv.slice(2);
const persistIndex = args.indexOf('--persist-to');
let persistTo = '';
if (persistIndex !== -1) {
  if (!args[persistIndex + 1]) throw new Error('--persist-to requires a directory.');
  persistTo = path.resolve(args[persistIndex + 1]);
  args.splice(persistIndex, 2);
}
const quote = (value) => `'${String(value).replace(/'/g, "''")}'`;

function readSnapshot() {
  if (args.length === 2 && args[0] === '--git-ref') {
    return execFileSync('git', ['show', `${args[1]}:backups/cloudflare-kv/latest.json`], {
      cwd: root, encoding: 'utf8', maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'pipe'],
    });
  }
  if (args.length <= 1) return fs.readFileSync(path.resolve(root, args[0] || 'backups/cloudflare-kv/latest.json'), 'utf8');
  throw new Error('Usage: node scripts/seed-drafts.cjs [snapshot-path | --git-ref ref]');
}

async function main() {
  const { saveDraftResult } = await import(pathToFileURL(path.join(root, 'drafts-service.mjs')).href);
  const snapshot = JSON.parse(readSnapshot());
  if (!Array.isArray(snapshot.draftResults)) throw new Error('Backup must contain a draftResults array.');
  if (!snapshot.draftResults.length) {
    console.log('The backup contains no draft results.');
    return;
  }

  const sqlite = new DatabaseSync(':memory:');
  sqlite.exec(fs.readFileSync(path.join(root, 'migrations', 'games.sql'), 'utf8'));
  const db = {
    prepare(sql) {
      return { bind: (...values) => ({ run: async () => sqlite.prepare(sql).run(...values) }) };
    },
  };
  for (const [index, entry] of snapshot.draftResults.entries()) {
    const number = (value) => value === '' || value == null ? NaN : Number(value);
    const result = {
      ...entry,
      setCode: entry.setCode || '',
      wins: number(entry.wins),
      losses: number(entry.losses),
      ties: number(entry.ties),
      placement: number(entry.placement),
    };
    const id = await saveDraftResult(db, result, { importId: String(entry.id || `draft-result-${index}`) });
    if (!id) throw new Error(`Draft result ${index + 1} is invalid; no results were imported.`);
  }

  const rows = sqlite.prepare('SELECT * FROM draft_results').all();
  const statements = rows.map((row) => `INSERT OR IGNORE INTO draft_results (id, date, player, set_code, set_name, wins, losses, ties, placement, colors) VALUES (${[
    quote(row.id), quote(row.date), quote(row.player), quote(row.set_code), quote(row.set_name),
    row.wins, row.losses, row.ties, row.placement, quote(row.colors),
  ].join(', ')});`);
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-drafts-'));
  const file = path.join(directory, 'seed.sql');
  try {
    fs.writeFileSync(file, `${statements.join('\n')}\n`, { encoding: 'utf8', mode: 0o600 });
    execFileSync(process.execPath, [
      path.join(root, 'node_modules', 'wrangler', 'bin', 'wrangler.js'),
      'd1', 'execute', 'GAMES_DB', '--local', '--config', 'wrangler.auth.jsonc', '--file', file,
      ...(persistTo ? ['--persist-to', persistTo] : []),
    ], { cwd: root, stdio: 'inherit' });
  } finally {
    if (fs.existsSync(file)) fs.unlinkSync(file);
    fs.rmdirSync(directory);
    sqlite.close();
  }
  console.log(`Processed ${snapshot.draftResults.length} draft results from the backup; existing imported results were left unchanged.`);
}

main().catch((error) => {
  console.error(error.message);
  process.exitCode = 1;
});
