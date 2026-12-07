const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { pathToFileURL } = require('node:url');

const root = path.resolve(__dirname, '..');
const args = process.argv.slice(2);
let remote = false;
let config = '';
let persistTo = '';
while (args.length) {
  const flag = args.shift();
  if (flag === '--remote') remote = true;
  else if (flag === '--config' || flag === '--persist-to') {
    const value = args.shift();
    if (!value || value.startsWith('--')) throw new Error(`${flag} requires a value.`);
    if (flag === '--config') config = value;
    else persistTo = path.resolve(value);
  } else throw new Error(`Unknown option: ${flag}`);
}
if (remote && (!config || persistTo)) throw new Error('Remote backfill requires --config and cannot use --persist-to.');
config ||= 'wrangler.auth.jsonc';

function literal(value) {
  if (value === null) return 'NULL';
  if (typeof value === 'number' && Number.isFinite(value)) return String(value);
  if (typeof value === 'string') return `'${value.replace(/'/g, "''")}'`;
  throw new Error('Invalid backfill SQL parameter.');
}

function statement(sql, values) {
  let index = 0;
  const result = sql.replace(/\?/g, () => {
    if (index >= values.length) throw new Error('Missing backfill SQL parameter.');
    return literal(values[index++]);
  });
  if (index !== values.length) throw new Error('Unexpected backfill SQL parameter.');
  return result;
}

function execute(sql) {
  const output = execFileSync(process.execPath, [
    path.join(root, 'node_modules', 'wrangler', 'bin', 'wrangler.js'),
    'd1', 'execute', 'GAMES_DB', remote ? '--remote' : '--local', '--config', config,
    ...(persistTo ? ['--persist-to', persistTo] : []), '--json', '--command', sql,
  ], { cwd: root, encoding: 'utf8', maxBuffer: 128 * 1024 * 1024, stdio: ['ignore', 'pipe', 'pipe'] });
  return JSON.parse(output);
}

const db = {
  prepare(sql) {
    return {
      bind(...values) {
        return {
          sql: statement(sql, values),
          async all() { return execute(this.sql)[0]; },
        };
      },
    };
  },
  async batch(statements) {
    const results = execute(statements.map((item) => `${item.sql};\nSELECT changes() AS changes`).join(';\n'));
    return statements.map((_, index) => ({ changes: results[index * 2 + 1].results[0].changes }));
  },
};

async function main() {
  const { backfillDeckReadiness } = await import(pathToFileURL(path.join(root, 'deck-readiness-backfill.mjs')).href);
  const result = await backfillDeckReadiness(db);
  console.log(`Deck readiness: ${result.updated} updated, ${result.unavailable} unavailable, ${result.changed} changed during backfill.`);
  if (result.changed) {
    console.error('Some decks changed while being checked. Run the backfill again.');
    process.exitCode = 1;
  }
}

main().catch((error) => {
  console.error(error.stderr?.toString().trim() || error.message);
  process.exitCode = 1;
});
