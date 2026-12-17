const fs = require('node:fs');
const { isDeepStrictEqual } = require('node:util');
const { DatabaseSync } = require('node:sqlite');
const { cardRow, records, verifiedSnapshot } = require('./import-scryfall-catalog.cjs');
const { argumentsFrom, createRemovalQueue, validateApproval, verifyRemovals } = require('./scryfall-removal-review.cjs');

function snapshotTime(snapshot, description) {
  if (!snapshot || snapshot.type !== 'all_cards' || !Number.isFinite(Date.parse(snapshot.updatedAt))) {
    throw new Error(`Invalid ${description} card snapshot provenance`);
  }
  return Date.parse(snapshot.updatedAt);
}

async function updateCards(config, now = new Date()) {
  if (!fs.statSync(config.database).isFile()) throw new Error('Catalog database must be an existing file');
  if (!(now instanceof Date) || !Number.isFinite(now.getTime())) throw new Error('Invalid refresh time');
  validateApproval(config);
  const snapshot = await verifiedSnapshot(config.snapshotDir);
  const source = snapshot.manifest.files.find((entry) => entry.type === 'all_cards');
  const db = new DatabaseSync(config.database);
  let transactionOpen = false;
  try {
    db.exec('PRAGMA foreign_keys = ON');
    db.exec('BEGIN IMMEDIATE');
    transactionOpen = true;
    const columns = db.prepare('PRAGMA table_info(scryfall_import)').all().map((column) => column.name);
    if (!columns.includes('cards_refreshed_at')) db.exec('ALTER TABLE scryfall_import ADD COLUMN cards_refreshed_at TEXT');
    if (!columns.includes('cards_snapshot')) db.exec('ALTER TABLE scryfall_import ADD COLUMN cards_snapshot TEXT');
    const state = db.prepare('SELECT * FROM scryfall_import WHERE id = 1').get();
    if (!state || !state.snapshots) throw new Error('Card updates require a verified initial import');
    const initial = JSON.parse(state.snapshots);
    const previous = state.cards_snapshot ? JSON.parse(state.cards_snapshot) :
      initial.files?.find((entry) => entry.type === 'all_cards');
    const sourceTime = snapshotTime(source, 'new');
    if (sourceTime <= snapshotTime(previous, 'previous')) throw new Error('Card snapshot is not newer than the previous snapshot');
    if (state.prices_snapshot && sourceTime < snapshotTime(JSON.parse(state.prices_snapshot), 'price')) {
      throw new Error('Card snapshot is older than the current price snapshot');
    }

    db.exec('CREATE TEMP TABLE card_refresh_seen (id TEXT PRIMARY KEY NOT NULL)');
    const enqueue = createRemovalQueue(db);
    const seen = db.prepare('INSERT INTO card_refresh_seen VALUES (?)');
    const lookup = db.prepare(`SELECT c.oracle_id, c.illustration_id, c.name, c.lang, c.set_code,
      c.collector_number, c.data, p.card_id AS price_id
      FROM scryfall_cards c LEFT JOIN scryfall_prices p ON p.card_id = c.id WHERE c.id = ?`);
    const insert = db.prepare('INSERT INTO scryfall_cards VALUES (?, ?, ?, ?, ?, ?, ?, ?)');
    const insertPrice = db.prepare('INSERT INTO scryfall_prices VALUES (?, ?)');
    const update = db.prepare(`UPDATE scryfall_cards SET oracle_id = ?, illustration_id = ?, name = ?,
      lang = ?, set_code = ?, collector_number = ?, data = ? WHERE id = ?`);
    const fields = ['oracle_id', 'illustration_id', 'name', 'lang', 'set_code', 'collector_number'];
    let examined = 0;
    let added = 0;
    let updated = 0;
    for await (const card of records(snapshot.files.cards, source)) {
      const row = cardRow(card);
      const id = row[0];
      seen.run(id);
      const existing = lookup.get(id);
      if (!existing) {
        insert.run(...row);
        insertPrice.run(id, card.prices === undefined ? null : JSON.stringify(card.prices));
        added += 1;
      } else {
        if (existing.price_id === null) throw new Error(`Existing printing ${id} has no price record`);
        const indexedChanged = fields.some((field, index) => existing[field] !== row[index + 1]);
        const dataChanged = existing.data !== row[7] &&
          !isDeepStrictEqual(JSON.parse(existing.data), JSON.parse(row[7]));
        if (indexedChanged || dataChanged) {
          update.run(...row.slice(1), id);
          updated += 1;
        }
      }
      examined += 1;
    }
    if (examined !== source.records) throw new Error('Card snapshot record count mismatch');
    let removed = 0;
    for (const card of db.prepare(`SELECT c.id, c.data, p.card_id, p.data AS price_data FROM scryfall_cards c
      LEFT JOIN scryfall_prices p ON p.card_id = c.id
      WHERE NOT EXISTS (SELECT 1 FROM card_refresh_seen s WHERE s.id = c.id)`).iterate()) {
      if (card.card_id === null) throw new Error(`Existing printing ${card.id} has no price record`);
      enqueue('card', card.id, { id: card.id, data: JSON.parse(card.data), price_data: card.price_data });
      removed += 1;
    }
    verifyRemovals(db, config);
    if (removed) {
      const deleteCard = db.prepare('DELETE FROM scryfall_cards WHERE id = ?');
      for (const row of db.prepare("SELECT identifier FROM catalog_removals WHERE kind = 'card'").iterate()) {
        deleteCard.run(row.identifier);
      }
    }
    if (db.prepare('SELECT count(*) AS count FROM scryfall_prices').get().count !== examined) {
      throw new Error('Catalog prices do not match its printings');
    }
    db.prepare('UPDATE scryfall_import SET cards_refreshed_at = ?, cards_snapshot = ? WHERE id = 1')
      .run(now.toISOString(), JSON.stringify(source));
    db.exec('COMMIT');
    transactionOpen = false;
    return { examined, added, updated, removed };
  } catch (error) {
    if (transactionOpen) db.exec('ROLLBACK');
    throw error;
  } finally {
    db.close();
  }
}

if (require.main === module) {
  Promise.resolve().then(() => updateCards(argumentsFrom(process.argv.slice(2))))
    .then((result) => console.log(`Card metadata refresh completed: ${JSON.stringify(result)}`))
    .catch((error) => { console.error(`Card metadata refresh failed: ${error.message}`); process.exitCode = 1; });
}

module.exports = { updateCards };
