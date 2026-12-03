const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { pathToFileURL } = require('node:url');

const root = path.resolve(__dirname, '..');
const args = process.argv.slice(2);

function readSnapshot() {
  if (args.length === 2 && args[0] === '--git-ref') {
    return execFileSync('git', ['show', `${args[1]}:backups/cloudflare-kv/latest.json`], {
      cwd: root, encoding: 'utf8', maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'pipe'],
    });
  }
  if (args.length <= 1) return fs.readFileSync(path.resolve(root, args[0] || 'backups/cloudflare-kv/latest.json'), 'utf8');
  throw new Error('Usage: node scripts/seed-games.cjs [snapshot-path | --git-ref ref]');
}

const quote = (value) => `'${String(value).replace(/'/g, "''")}'`;

async function main() {
  const { buildGameRecord } = await import(pathToFileURL(path.join(root, 'games-service.mjs')).href);
  const { identityKey } = await import(pathToFileURL(path.join(root, 'rankings-service.mjs')).href);
  const snapshot = JSON.parse(readSnapshot());
  if (!Array.isArray(snapshot.games)) throw new Error('Backup must contain a games array.');
  const records = snapshot.games.map(buildGameRecord);
  const skipped = records.filter((record) => !record).length;
  const valid = records.filter(Boolean);
  if (!valid.length) throw new Error('Backup contains no valid games.');

  // Existing rows are left untouched so a later seed can never overwrite saved changes.
  const statements = ['PRAGMA foreign_keys = ON;'];
  for (const record of valid) {
    statements.push(`INSERT OR IGNORE INTO games (id, date, winner, player_count, total_kills, view, raw) VALUES (${[
      quote(record.id), quote(record.date), quote(record.winner), record.playerCount, record.totalKills,
      quote(JSON.stringify(record.view)), quote(JSON.stringify(record.raw)),
    ].join(', ')});`);
    record.rows.forEach((row, position) => {
      statements.push(`INSERT OR IGNORE INTO game_participants (game_id, position, player, commander) SELECT ${quote(record.id)}, ${position}, ${quote(row.player)}, ${quote(row.commander)} WHERE EXISTS (SELECT 1 FROM games WHERE id = ${quote(record.id)});`);
    });
  }

  Object.entries(snapshot.powerLevels && typeof snapshot.powerLevels === 'object' ? snapshot.powerLevels : {}).forEach(([commander, power]) => {
    const key = identityKey(commander);
    if (!key || typeof power !== 'number' || !Number.isFinite(power)) return;
    statements.push(`INSERT OR IGNORE INTO commander_power (commander_key, commander, power) VALUES (${quote(key)}, ${quote(commander)}, ${Math.min(10, Math.max(0, power))});`);
  });

  const { buildDeckRecord } = await import(pathToFileURL(path.join(root, 'decks-service.mjs')).href);
  (Array.isArray(snapshot.decks) ? snapshot.decks : []).map(buildDeckRecord).filter(Boolean).forEach((deck) => {
    statements.push(`INSERT OR IGNORE INTO decks (id, name, owner, commander_name, commander_oracle_id, color_identity, power_level, in_rotation,     updated_at, commander_count, total_cards, duplicate_count, banned_count) VALUES (${[
      quote(deck.id), quote(deck.name), quote(deck.owner), quote(deck.commanderName), quote(deck.commanderOracleId),
      quote(JSON.stringify(deck.colorIdentity)), deck.powerLevel === null ? 'NULL' : deck.powerLevel, deck.inRotation ? 1 : 0,
          quote(deck.updatedAt), deck.commanderCount, deck.totalCards, deck.duplicateCount, deck.bannedCount,
    ].join(', ')});`);
  });

  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-games-'));
  const file = path.join(directory, 'seed.sql');
  try {
    fs.writeFileSync(file, `${statements.join('\n')}\n`, { encoding: 'utf8', mode: 0o600 });
    execFileSync(process.execPath, [
      path.join(root, 'node_modules', 'wrangler', 'bin', 'wrangler.js'),
      'd1', 'execute', 'GAMES_DB', '--local', '--config', 'wrangler.auth.jsonc', '--file', file,
    ], { cwd: root, stdio: 'inherit' });
  } finally {
    fs.rmSync(directory, { recursive: true, force: true });
  }
  console.log(`Seeded ${valid.length} games into the isolated local database${skipped ? ` (${skipped} invalid skipped)` : ''}.`);
}

main().catch((error) => {
  console.error(error.message);
  process.exitCode = 1;
});
