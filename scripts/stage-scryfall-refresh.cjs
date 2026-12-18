const fs = require('node:fs');
const path = require('node:path');
const { DatabaseSync, backup } = require('node:sqlite');
const { verifiedSnapshot } = require('./import-scryfall-catalog.cjs');
const { updateCards } = require('./update-scryfall-cards.cjs');
const { updatePrices } = require('./update-scryfall-prices.cjs');
const { updateAuxiliary } = require('./update-scryfall-auxiliary.cjs');

const WEEK = 7 * 24 * 60 * 60 * 1000;
const usage = 'Expected: --database <existing-catalog.sqlite> --snapshot-dir <verified-directory> --output <new-catalog.sqlite> '
  + '[--cards-review-file <new-file>] [--cards-approval <sha256>] '
  + '[--auxiliary-review-file <new-file>] [--auxiliary-approval <sha256>]';

function argumentsFrom(argv) {
  const keys = ['database', 'snapshot-dir', 'output', 'cards-review-file', 'cards-approval',
    'auxiliary-review-file', 'auxiliary-approval'];
  const options = {};
  for (let index = 0; index < argv.length; index += 2) {
    const key = argv[index]?.startsWith('--') ? argv[index].slice(2) : '';
    const value = argv[index + 1];
    if (!keys.includes(key) || Object.hasOwn(options, key) || !value || value.startsWith('--')) throw new Error(usage);
    options[key] = value;
  }
  if (!options.database || !options['snapshot-dir'] || !options.output) throw new Error(usage);
  for (const key of ['cards-approval', 'auxiliary-approval']) {
    if (options[key] && !/^[a-f0-9]{64}$/.test(options[key])) throw new Error(usage);
  }
  return {
    database: path.resolve(options.database),
    snapshotDir: path.resolve(options['snapshot-dir']),
    output: path.resolve(options.output),
    cardsReviewFile: options['cards-review-file'] ? path.resolve(options['cards-review-file']) : undefined,
    cardsApproval: options['cards-approval'],
    auxiliaryReviewFile: options['auxiliary-review-file'] ? path.resolve(options['auxiliary-review-file']) : undefined,
    auxiliaryApproval: options['auxiliary-approval'],
  };
}

function snapshotTime(snapshot, label) {
  const time = Date.parse(snapshot?.updatedAt);
  if (snapshot?.type !== 'all_cards' || !Number.isFinite(time) || !/^[a-f0-9]{64}$/.test(snapshot.sha256)) {
    throw new Error(`Invalid ${label} card snapshot provenance`);
  }
  return time;
}

async function stageRefresh(config, now = new Date()) {
  if (!(now instanceof Date) || !Number.isFinite(now.getTime())) throw new Error('Invalid refresh time');
  if (!fs.statSync(config.database).isFile()) throw new Error('Catalog database must be an existing file');
  const snapshot = await verifiedSnapshot(config.snapshotDir);
  const source = snapshot.manifest.files.find((entry) => entry.type === 'all_cards');
  const sourceTime = snapshotTime(source, 'new');
  const input = new DatabaseSync(config.database, { readOnly: true });
  let created = false;
  try {
    const descriptor = fs.openSync(config.output, 'wx');
    created = true;
    fs.closeSync(descriptor);
    await backup(input, config.output);
  } catch (error) {
    if (created) fs.unlinkSync(config.output);
    throw error;
  } finally {
    input.close();
  }

  try {
    const db = new DatabaseSync(config.output);
    let state;
    try {
      db.exec(`CREATE TABLE IF NOT EXISTS scryfall_lists (
        name TEXT PRIMARY KEY NOT NULL, data TEXT NOT NULL, refreshed_at TEXT NOT NULL
      )`);
      state = db.prepare('SELECT * FROM scryfall_import WHERE id = 1').get();
      if (!state?.snapshots) throw new Error('Refresh requires a verified initial import');
    } finally {
      db.close();
    }
    const initial = JSON.parse(state.snapshots);
    const previous = state.cards_snapshot ? JSON.parse(state.cards_snapshot) :
      initial.files?.find((entry) => entry.type === 'all_cards');
    const previousTime = snapshotTime(previous, 'previous');
    if (sourceTime < previousTime) throw new Error('Card snapshot is older than the previous snapshot');
    if (sourceTime === previousTime && (source.sha256 !== previous.sha256 ||
        source.bytes !== previous.bytes || source.records !== previous.records)) {
      throw new Error('Card snapshot changed without a newer timestamp');
    }
    const result = { cards: null, prices: null, auxiliary: null };
    if (sourceTime > previousTime) {
      result.cards = await updateCards({
        database: config.output, snapshotDir: config.snapshotDir,
        reviewFile: config.cardsReviewFile, approveRemovals: config.cardsApproval,
      }, now);
    } else if (config.cardsApproval) {
      throw new Error('There is no card refresh requiring removal approval');
    }
    result.auxiliary = await updateAuxiliary({
      database: config.output, snapshotDir: config.snapshotDir,
      reviewFile: config.auxiliaryReviewFile, approveRemovals: config.auxiliaryApproval,
    }, now);
    const lastPriceRefresh = Date.parse(state.prices_refreshed_at);
    if (!Number.isFinite(lastPriceRefresh)) throw new Error('Invalid price refresh time');
    const priceSnapshot = state.prices_snapshot ? JSON.parse(state.prices_snapshot) :
      initial.files?.find((entry) => entry.type === 'all_cards');
    const priceTime = snapshotTime(priceSnapshot, 'price');
    if (sourceTime < priceTime || (sourceTime === priceTime &&
        (source.sha256 !== priceSnapshot.sha256 || source.bytes !== priceSnapshot.bytes ||
          source.records !== priceSnapshot.records))) {
      throw new Error('Price snapshot is older than or inconsistent with the previous snapshot');
    }
    if (now.getTime() >= lastPriceRefresh + WEEK && sourceTime > priceTime) {
      result.prices = await updatePrices({ database: config.output, snapshotDir: config.snapshotDir }, now);
    }
    return result;
  } catch (error) {
    fs.unlinkSync(config.output);
    throw error;
  }
}

if (require.main === module) {
  Promise.resolve().then(() => stageRefresh(argumentsFrom(process.argv.slice(2))))
    .then((result) => console.log(`Catalog refresh staged: ${JSON.stringify(result)}`))
    .catch((error) => { console.error(`Catalog refresh failed: ${error.message}`); process.exitCode = 1; });
}

module.exports = { argumentsFrom, stageRefresh };
