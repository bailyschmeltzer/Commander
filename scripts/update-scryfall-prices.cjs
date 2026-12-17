const fs = require('node:fs');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');
const { records, verifiedSnapshot } = require('./import-scryfall-catalog.cjs');

const WEEK = 7 * 24 * 60 * 60 * 1000;
const usdFields = ['usd', 'usd_foil', 'usd_etched'];

function priceObject(value) {
  if (value === null || value === undefined) return null;
  if (typeof value !== 'object' || Array.isArray(value)) throw new Error('Invalid price object');
  for (const price of Object.values(value)) {
    if (price !== null && (typeof price !== 'string' || !/^\d+(?:\.\d+)?$/.test(price) || !Number.isFinite(Number(price)))) {
      throw new Error('Invalid price value');
    }
  }
  return value;
}

function shouldUpdatePrices(previousValue, nextValue) {
  const previous = priceObject(previousValue);
  const next = priceObject(nextValue);
  if (!previous && !next) return previousValue !== nextValue;
  if (!previous || !next) return true;
  const keys = new Set([...Object.keys(previous), ...Object.keys(next)]);
  if (![...keys].some((key) => previous[key] !== next[key] || Object.hasOwn(previous, key) !== Object.hasOwn(next, key))) {
    return false;
  }
  const availability = (value) => value === undefined ? 'unknown' : value === null ? 'unavailable' : 'available';
  for (const key of keys) {
    if (availability(previous[key]) !== availability(next[key])) return true;
  }
  return usdFields.some((key) => Number(previous[key]) > 1 || Number(next[key]) > 1);
}

async function updatePrices(config, now = new Date()) {
  if (!fs.statSync(config.database).isFile()) throw new Error('Catalog database must be an existing file');
  if (!(now instanceof Date) || !Number.isFinite(now.getTime())) throw new Error('Invalid refresh time');
  const snapshot = await verifiedSnapshot(config.snapshotDir);
  const source = snapshot.manifest.files.find((entry) => entry.type === 'all_cards');
  const db = new DatabaseSync(config.database);
  let transactionOpen = false;
  try {
    db.exec('PRAGMA foreign_keys = ON');
    db.exec('BEGIN IMMEDIATE');
    transactionOpen = true;
    const state = db.prepare('SELECT * FROM scryfall_import WHERE id = 1').get();
    if (!state || !Number.isFinite(Date.parse(state.prices_refreshed_at))) {
      throw new Error('Catalog has no completed initial import');
    }
    if (now.getTime() < Date.parse(state.prices_refreshed_at) + WEEK) {
      throw new Error('Price refresh is not due until seven days after the previous refresh');
    }
    if (state.prices_snapshot) {
      const previousSnapshot = JSON.parse(state.prices_snapshot);
      if (!Number.isFinite(Date.parse(previousSnapshot.updatedAt)) ||
          Date.parse(source.updatedAt) <= Date.parse(previousSnapshot.updatedAt)) {
        throw new Error('Price snapshot is not newer than the previous snapshot');
      }
    }
    if (state.cards_snapshot) {
      const cardSnapshot = JSON.parse(state.cards_snapshot);
      if (!Number.isFinite(Date.parse(cardSnapshot.updatedAt)) ||
          Date.parse(source.updatedAt) < Date.parse(cardSnapshot.updatedAt)) {
        throw new Error('Price snapshot is older than the current card metadata');
      }
    }
    db.exec('CREATE TEMP TABLE price_refresh_seen (id TEXT PRIMARY KEY NOT NULL)');
    const seen = db.prepare('INSERT INTO price_refresh_seen VALUES (?)');
    const lookup = db.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?');
    const update = db.prepare('UPDATE scryfall_prices SET data = ? WHERE card_id = ?');
    let examined = 0;
    let updated = 0;
    for await (const card of records(snapshot.files.cards, source)) {
      if (!card || card.object !== 'card' || typeof card.id !== 'string' || !card.id.trim()) {
        throw new Error('Invalid card in price snapshot');
      }
      seen.run(card.id);
      const row = lookup.get(card.id);
      if (!row) throw new Error('Snapshot includes a new printing; update the card catalog before refreshing prices');
      const previous = row.data === null ? undefined : JSON.parse(row.data);
      const next = card.prices;
      if (shouldUpdatePrices(previous, next)) {
        update.run(next === undefined ? null : JSON.stringify(next), card.id);
        updated += 1;
      }
      examined += 1;
    }
    if (examined !== source.records) throw new Error('Price snapshot record count mismatch');
    const existing = db.prepare('SELECT count(*) AS count FROM scryfall_prices').get().count;
    if (examined !== existing) throw new Error('Snapshot and catalog contain different printings; update the card catalog first');
    db.prepare('UPDATE scryfall_import SET prices_refreshed_at = ?, prices_snapshot = ? WHERE id = 1')
      .run(now.toISOString(), JSON.stringify(source));
    db.exec('COMMIT');
    transactionOpen = false;
    return { examined, updated };
  } catch (error) {
    if (transactionOpen) db.exec('ROLLBACK');
    throw error;
  } finally {
    db.close();
  }
}

if (require.main === module) {
  const args = process.argv.slice(2);
  if (args.length !== 4 || args[0] !== '--database' || args[2] !== '--snapshot-dir' ||
      !args[1] || !args[3] || args[1].startsWith('--') || args[3].startsWith('--')) {
    console.error('Expected: --database <existing-catalog.sqlite> --snapshot-dir <verified-directory>');
    process.exitCode = 1;
  } else {
    updatePrices({ database: path.resolve(args[1]), snapshotDir: path.resolve(args[3]) })
      .then((result) => console.log(`Price refresh completed: ${JSON.stringify(result)}`))
      .catch((error) => { console.error(`Price refresh failed: ${error.message}`); process.exitCode = 1; });
  }
}

module.exports = { shouldUpdatePrices, updatePrices };
