const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { pathToFileURL } = require('node:url');
const { createHash } = require('node:crypto');

const root = path.resolve(__dirname, '..');
const args = process.argv.slice(2);
const persistIndex = args.indexOf('--persist-to');
let persistTo = '';
if (persistIndex !== -1) {
  if (!args[persistIndex + 1]) throw new Error('--persist-to requires a directory.');
  persistTo = path.resolve(args[persistIndex + 1]);
  args.splice(persistIndex, 2);
}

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
  const { splitDeckData } = await import(pathToFileURL(path.join(root, 'deck-storage-service.mjs')).href);
  let restoredDecks = 0;
  (Array.isArray(snapshot.decks) ? snapshot.decks : []).forEach((raw) => {
    const deck = buildDeckRecord(raw);
    if (!deck) return;
    statements.push(`INSERT OR IGNORE INTO decks (id, name, owner, commander_name, commander_oracle_id, color_identity, power_level, in_rotation,     updated_at, commander_count, total_cards, duplicate_count, banned_count) VALUES (${[
      quote(deck.id), quote(deck.name), quote(deck.owner), quote(deck.commanderName), quote(deck.commanderOracleId),
      quote(JSON.stringify(deck.colorIdentity)), deck.powerLevel === null ? 'NULL' : deck.powerLevel, deck.inRotation ? 1 : 0,
          quote(deck.updatedAt), deck.commanderCount, deck.totalCards, deck.duplicateCount, deck.bannedCount,
    ].join(', ')});`);
    if (!/^[a-zA-Z0-9_-]{1,100}$/.test(deck.id) || typeof raw.ownerUserId !== 'string'
      || !Array.isArray(raw.cards) || !Array.isArray(raw.maybeboard) || !Array.isArray(raw.tokens)) return;
    const serialized = JSON.stringify(raw);
    const hash = createHash('sha256').update(serialized).digest('hex').slice(0, 32);
    const revision = `${hash.slice(0, 8)}-${hash.slice(8, 12)}-${hash.slice(12, 16)}-${hash.slice(16, 20)}-${hash.slice(20)}`;
    const chunks = splitDeckData(serialized);
    const matchesSummary = `id = ${quote(deck.id)} AND name = ${quote(deck.name)} AND owner = ${quote(deck.owner)}
      AND commander_name = ${quote(deck.commanderName)} AND commander_oracle_id = ${quote(deck.commanderOracleId)}
      AND color_identity = ${quote(JSON.stringify(deck.colorIdentity))}
      AND power_level IS ${deck.powerLevel === null ? 'NULL' : deck.powerLevel} AND in_rotation = ${deck.inRotation ? 1 : 0}
      AND updated_at = ${quote(deck.updatedAt)} AND commander_count = ${deck.commanderCount}
      AND total_cards = ${deck.totalCards} AND duplicate_count = ${deck.duplicateCount} AND banned_count = ${deck.bannedCount}`;
    statements.push(`INSERT OR IGNORE INTO deck_details (id, owner_user_id, revision, chunk_count)
      SELECT ${quote(deck.id)}, ${quote(raw.ownerUserId)}, ${quote(revision)}, ${chunks.length}
      WHERE EXISTS (SELECT 1 FROM decks WHERE ${matchesSummary});`);
    chunks.forEach((chunk, position) => statements.push(`INSERT OR IGNORE INTO deck_detail_chunks (deck_id, position, data)
      SELECT ${quote(deck.id)}, ${position}, ${quote(chunk)}
      WHERE EXISTS (SELECT 1 FROM deck_details WHERE id = ${quote(deck.id)} AND revision = ${quote(revision)});`));
    restoredDecks += 1;
  });

  if (snapshot.deckLists != null && !Array.isArray(snapshot.deckLists)) throw new Error('Backup deck links must be an array.');
  const linkIds = new Set();
  for (const link of snapshot.deckLists || []) {
    if (!link || typeof link.id !== 'string' || !link.id || linkIds.has(link.id)
      || typeof link.url !== 'string' || !link.url) throw new Error('Backup contains an invalid or duplicate deck link.');
    let url;
    try {
      url = new URL(link.url);
    } catch (error) {
      if (error instanceof TypeError) throw new Error('Backup contains an invalid deck link URL.');
      throw error;
    }
    if (!['http:', 'https:'].includes(url.protocol)) throw new Error('Backup contains an unsupported deck link URL.');
    linkIds.add(link.id);
    statements.push(`INSERT OR IGNORE INTO legacy_deck_links (id, owner, commander, commander_oracle_id, deck_id, url) VALUES (${[
      link.id, link.owner || '', link.commander || '', link.commanderOracleId || '', link.deckId || '', link.url,
    ].map(quote).join(', ')});`);
  }

  if (snapshot.records != null && !Array.isArray(snapshot.records)) throw new Error('Backup records must be an array.');
  const { RECORD_DEFINITIONS } = await import(pathToFileURL(path.join(root, 'records-service.mjs')).href);
  const recordIds = new Set();
  for (const record of snapshot.records || []) {
    if (!record || typeof record.id !== 'string' || !record.id || recordIds.has(record.id)) {
      throw new Error('Backup contains an invalid or duplicate record.');
    }
    recordIds.add(record.id);
    const definition = RECORD_DEFINITIONS.find((item) => item.key === record.id);
    if (!definition && !record.isCustom) throw new Error('Backup contains an unknown core record.');
    const fields = definition
      ? [record.manualValue, record.manualHolder, record.manualCommander, record.manualDate, record.manualNotes]
      : [record.value, record.holder, record.commander, record.date, record.notes];
    if (fields.some((value) => value != null && typeof value !== 'string' && typeof value !== 'number')) {
      throw new Error('Backup contains an invalid record value.');
    }
    if (definition && !String(fields[0] ?? '').trim()) continue;
    const title = definition ? definition.title : record.title;
    const unit = definition ? definition.unit : record.unit;
    if (typeof title !== 'string' || !title.trim() || (unit != null && typeof unit !== 'string')) {
      throw new Error('Backup contains an invalid record title or unit.');
    }
    statements.push(`INSERT OR IGNORE INTO records (id, title, unit, value, holder, commander, date, notes) VALUES (${[
      record.id, title, unit || '', ...fields.map((value) => value ?? ''),
    ].map(quote).join(', ')});`);
  }

  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-games-'));
  const file = path.join(directory, 'seed.sql');
  try {
    fs.writeFileSync(file, `${statements.join('\n')}\n`, { encoding: 'utf8', mode: 0o600 });
    execFileSync(process.execPath, [
      path.join(root, 'node_modules', 'wrangler', 'bin', 'wrangler.js'),
      'd1', 'execute', 'GAMES_DB', '--local', '--config', 'wrangler.auth.jsonc', '--file', file,
      ...(persistTo ? ['--persist-to', persistTo] : []),
    ], { cwd: root, stdio: 'inherit' });
  } finally {
    fs.rmSync(directory, { recursive: true, force: true });
  }
  if (restoredDecks) {
    execFileSync(process.execPath, [
      path.join(root, 'scripts', 'backfill-deck-readiness.cjs'),
      ...(persistTo ? ['--persist-to', persistTo] : []),
    ], { cwd: root, stdio: 'inherit' });
  }
  console.log(`Seeded ${valid.length} games and attempted to restore ${restoredDecks} full decks into the local database${skipped ? ` (${skipped} invalid games skipped)` : ''}. Existing changed decks are left untouched.`);
}

main().catch((error) => {
  console.error(error.message);
  process.exitCode = 1;
});
