const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');
const { DatabaseSync } = require('node:sqlite');
const { createGunzip } = require('node:zlib');

const schema = path.join(__dirname, '..', 'migrations', 'scryfall-catalog.sql');
const options = ['database', 'cards', 'art-tags', 'oracle-tags', 'rulings'];
const snapshotTypes = { cards: 'all_cards', 'art-tags': 'art_tags', 'oracle-tags': 'oracle_tags', rulings: 'rulings' };
const usage = 'Expected: --database <new-file> and either --snapshot-dir <directory> or --cards <path> --art-tags <path> --oracle-tags <path> --rulings <path>';

function argumentsFrom(argv) {
  const result = {};
  for (let i = 0; i < argv.length; i += 2) {
    const name = argv[i]?.startsWith('--') ? argv[i].slice(2) : '';
    const value = argv[i + 1];
    if (![...options, 'snapshot-dir'].includes(name) || result[name] || !value || value.startsWith('--')) {
      throw new Error(usage);
    }
    result[name] = path.resolve(value);
  }
  const manualPaths = options.slice(1).filter((name) => result[name]);
  if (!result.database || (result['snapshot-dir'] ? manualPaths.length !== 0 : manualPaths.length !== 4)) {
    throw new Error(usage);
  }
  return result;
}

async function verifiedSnapshot(directory) {
  const manifestPath = path.join(directory, 'manifest.json');
  if (fs.statSync(manifestPath).size > 128 * 1024) throw new Error('Snapshot manifest is too large');
  const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));
  if (manifest?.version !== 1 || typeof manifest.completedAt !== 'string' ||
      !Number.isFinite(Date.parse(manifest.completedAt)) || !Array.isArray(manifest.files) || manifest.files.length !== 4) {
    throw new Error('Invalid snapshot manifest');
  }
  const files = {};
  for (const [option, type] of Object.entries(snapshotTypes)) {
    const matches = manifest.files.filter((entry) => entry?.type === type);
    if (matches.length !== 1) throw new Error(`Snapshot manifest must contain exactly one ${type} file`);
    const entry = matches[0];
    if (entry.file !== `${type}.jsonl.gz` || !Number.isSafeInteger(entry.bytes) || entry.bytes <= 0 ||
        !Number.isSafeInteger(entry.records) || entry.records <= 0 || !/^[a-f0-9]{64}$/.test(entry.sha256) ||
        typeof entry.updatedAt !== 'string' || !Number.isFinite(Date.parse(entry.updatedAt))) {
      throw new Error(`Invalid snapshot manifest entry for ${type}`);
    }
    const file = path.join(directory, entry.file);
    const digest = createHash('sha256');
    let bytes = 0;
    for await (const chunk of fs.createReadStream(file)) {
      bytes += chunk.length;
      if (bytes > entry.bytes) throw new Error(`Snapshot size mismatch for ${type}`);
      digest.update(chunk);
    }
    if (bytes !== entry.bytes || digest.digest('hex') !== entry.sha256) {
      throw new Error(`Snapshot checksum or size mismatch for ${type}`);
    }
    files[option] = file;
  }
  return { files, manifest };
}

async function* records(file, expected = null) {
  const source = fs.createReadStream(file);
  const gzip = createGunzip();
  const digest = expected ? createHash('sha256') : null;
  let bytes = 0;
  if (digest) source.on('data', (chunk) => { bytes += chunk.length; digest.update(chunk); });
  source.on('error', (error) => gzip.destroy(error));
  source.pipe(gzip);
  gzip.setEncoding('utf8');
  let pending = '';
  let lineNumber = 0;
  const parse = (line) => {
    lineNumber += 1;
    try {
      return JSON.parse(line);
    } catch (error) {
      throw new Error(`Invalid JSON in ${file} at line ${lineNumber}: ${error.message}`);
    }
  };
  try {
    for await (const chunk of gzip) {
      pending += chunk;
      let end;
      while ((end = pending.indexOf('\n')) !== -1) {
        const line = pending.slice(0, end);
        pending = pending.slice(end + 1);
        yield parse(line);
      }
    }
    if (pending) yield parse(pending);
    if (expected && (bytes !== expected.bytes || digest.digest('hex') !== expected.sha256)) {
      throw new Error(`Snapshot changed while reading ${expected.type}`);
    }
  } finally {
    source.destroy();
    gzip.destroy();
  }
}

function requiredText(value, field) {
  if (typeof value !== 'string' || !value.trim()) throw new Error(`Missing or invalid ${field}`);
  return value;
}

function optionalText(value, field) {
  if (value === undefined || value === null) return null;
  return requiredText(value, field);
}

function cardRow(card) {
  if (!card || card.object !== 'card') throw new Error('Invalid card object');
  const { prices, ...data } = card;
  return [
    requiredText(card.id, 'card id'), optionalText(card.oracle_id, 'oracle id'),
    optionalText(card.illustration_id, 'illustration id'), requiredText(card.name, 'card name'),
    optionalText(card.lang, 'language'), optionalText(card.set, 'set'),
    optionalText(card.collector_number, 'collector number'), JSON.stringify(data),
  ];
}

function tagRow(tag, type) {
  if (!tag || tag.object !== 'tag' || tag.type !== type || !Array.isArray(tag.taggings)) {
    throw new Error(`Invalid ${type} tag object`);
  }
  const { taggings, ...data } = tag;
  return [requiredText(tag.id, 'tag id'), type, requiredText(tag.slug, 'tag slug'), JSON.stringify(data)];
}

function taggingRow(tagId, tagging, type, target) {
  if (!tagging || typeof tagging !== 'object' || Array.isArray(tagging) || !(target in tagging)) {
    throw new Error(`Invalid ${type} tagging`);
  }
  return [tagId, optionalText(tagging[target], target), JSON.stringify(tagging)];
}

function rulingRow(ruling) {
  if (!ruling || ruling.object !== 'ruling') throw new Error('Invalid ruling object');
  return [requiredText(ruling.oracle_id, 'ruling oracle id'), JSON.stringify(ruling)];
}

async function importCatalog(config) {
  const snapshot = config['snapshot-dir'] ? await verifiedSnapshot(config['snapshot-dir']) : null;
  if (snapshot) config = { ...config, ...snapshot.files };
  for (const name of options.slice(1)) {
    if (!fs.statSync(config[name]).isFile()) throw new Error(`${name} must be a file`);
  }
  const descriptor = fs.openSync(config.database, 'wx');
  fs.closeSync(descriptor);
  let db;
  let transactionOpen = false;
  try {
    db = new DatabaseSync(config.database);
    db.exec('PRAGMA foreign_keys = ON');
    db.exec('BEGIN');
    transactionOpen = true;
    db.exec(fs.readFileSync(schema, 'utf8'));
    const cardInsert = db.prepare('INSERT INTO scryfall_cards VALUES (?, ?, ?, ?, ?, ?, ?, ?)');
    const priceInsert = db.prepare('INSERT INTO scryfall_prices VALUES (?, ?)');
    const tagInsert = db.prepare('INSERT INTO scryfall_tags VALUES (?, ?, ?, ?)');
    const taggingInsert = db.prepare('INSERT INTO scryfall_taggings VALUES (?, ?, ?)');
    const rulingInsert = db.prepare('INSERT INTO scryfall_rulings VALUES (?, ?)');
    const counts = { cards: 0, artTags: 0, oracleTags: 0, taggings: 0, rulings: 0 };
    const expected = (type) => snapshot?.manifest.files.find((entry) => entry.type === type) || null;

    for await (const card of records(config.cards, expected('all_cards'))) {
      const row = cardRow(card);
      cardInsert.run(...row);
      priceInsert.run(row[0], card.prices === undefined ? null : JSON.stringify(card.prices));
      counts.cards += 1;
    }
    for (const [file, type, target, count, sourceType] of [
      [config['art-tags'], 'illustration', 'illustration_id', 'artTags', 'art_tags'],
      [config['oracle-tags'], 'oracle', 'oracle_id', 'oracleTags', 'oracle_tags'],
    ]) {
      for await (const tag of records(file, expected(sourceType))) {
        const row = tagRow(tag, type);
        tagInsert.run(...row);
        for (const tagging of tag.taggings) {
          taggingInsert.run(...taggingRow(row[0], tagging, type, target));
          counts.taggings += 1;
        }
        counts[count] += 1;
      }
    }
    for await (const ruling of records(config.rulings, expected('rulings'))) {
      rulingInsert.run(...rulingRow(ruling));
      counts.rulings += 1;
    }
    if (!counts.cards || !counts.artTags || !counts.oracleTags || !counts.rulings) {
      throw new Error('One or more snapshot files contain no records');
    }
    if (snapshot) {
      for (const [type, count] of [['all_cards', counts.cards], ['art_tags', counts.artTags],
        ['oracle_tags', counts.oracleTags], ['rulings', counts.rulings]]) {
        if (snapshot.manifest.files.find((entry) => entry.type === type).records !== count) {
          throw new Error(`Snapshot record count mismatch for ${type}`);
        }
      }
    }
    const integrity = db.prepare('PRAGMA quick_check').get();
    if (!integrity || Object.values(integrity)[0] !== 'ok') throw new Error('Catalog integrity check failed');
    const completedAt = new Date().toISOString();
    db.prepare('INSERT INTO scryfall_import VALUES (1, ?, ?, ?, ?, ?, ?, ?, ?, ?)').run(
      completedAt, JSON.stringify(counts), snapshot ? JSON.stringify(snapshot.manifest) : null,
      completedAt, snapshot ? JSON.stringify(expected('all_cards')) : null,
      completedAt, snapshot ? JSON.stringify(expected('all_cards')) : null,
      completedAt, snapshot ? JSON.stringify(Object.fromEntries(
        ['art_tags', 'oracle_tags', 'rulings'].map((type) => [type, expected(type)]))) : null,
    );
    db.exec('COMMIT');
    transactionOpen = false;
    return counts;
  } catch (error) {
    if (transactionOpen) db.exec('ROLLBACK');
    throw new Error(`Import failed; the new database at ${config.database} is incomplete: ${error.message}`, { cause: error });
  } finally {
    db?.close();
  }
}

if (require.main === module) {
  Promise.resolve().then(() => importCatalog(argumentsFrom(process.argv.slice(2))))
    .then((counts) => console.log(`Catalog imported: ${JSON.stringify(counts)}`))
    .catch((error) => { console.error(error.message); process.exitCode = 1; });
}

module.exports = { argumentsFrom, cardRow, tagRow, taggingRow, rulingRow, importCatalog, records, verifiedSnapshot };
