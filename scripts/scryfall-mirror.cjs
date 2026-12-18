const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');
const { DatabaseSync } = require('node:sqlite');
const { Transform } = require('node:stream');
const { pipeline } = require('node:stream/promises');
const { createGzip, createGunzip } = require('node:zlib');

function measured(hash, counter, limit = Infinity) {
  return new Transform({
    transform(chunk, encoding, callback) {
      counter.bytes += chunk.length;
      if (counter.bytes > limit) return callback(new Error('Mirror exceeds its expected size'));
      hash.update(chunk);
      callback(null, chunk);
    },
  });
}

function checkCatalog(db) {
  const check = db.prepare('PRAGMA quick_check').get();
  if (!check || Object.values(check)[0] !== 'ok') throw new Error('Catalog integrity check failed');
  if (db.prepare('PRAGMA foreign_key_check').get()) throw new Error('Catalog contains invalid foreign keys');
  const state = db.prepare('SELECT snapshots FROM scryfall_import WHERE id = 1').get();
  if (!state?.snapshots) throw new Error('Mirror requires verified initial catalog provenance');
  const counts = db.prepare(`SELECT (SELECT count(*) FROM scryfall_cards) AS cards,
    (SELECT count(*) FROM scryfall_prices) AS prices`).get();
  if (!counts.cards || counts.cards !== counts.prices) throw new Error('Catalog prices do not match its printings');
  return counts.cards;
}

async function packMirror({ database, archive, manifest }) {
  if (!fs.statSync(database).isFile()) throw new Error('Catalog database must be an existing file');
  const db = new DatabaseSync(database, { readOnly: true });
  let archiveFd;
  let manifestFd;
  let archiveCreated = false;
  let manifestCreated = false;
  let complete = false;
  try {
    const journal = db.prepare('PRAGMA journal_mode').get().journal_mode;
    if (journal !== 'delete') throw new Error('Mirror requires a catalog in DELETE journal mode');
    db.exec('BEGIN');
    const cards = checkCatalog(db);
    archiveFd = fs.openSync(archive, 'wx');
    archiveCreated = true;
    manifestFd = fs.openSync(manifest, 'wx');
    manifestCreated = true;
    const sourceHash = createHash('sha256');
    const archiveHash = createHash('sha256');
    const sourceSize = { bytes: 0 };
    const archiveSize = { bytes: 0 };
    const output = fs.createWriteStream(archive, { fd: archiveFd });
    archiveFd = undefined;
    await pipeline(fs.createReadStream(database), measured(sourceHash, sourceSize), createGzip(),
      measured(archiveHash, archiveSize), output);
    const result = {
      version: 1, cards, databaseBytes: sourceSize.bytes, archiveBytes: archiveSize.bytes,
      databaseSha256: sourceHash.digest('hex'), archiveSha256: archiveHash.digest('hex'),
    };
    fs.writeFileSync(manifestFd, JSON.stringify(result, null, 2) + '\n');
    fs.closeSync(manifestFd);
    manifestFd = undefined;
    db.exec('COMMIT');
    complete = true;
    return result;
  } finally {
    if (archiveFd !== undefined) fs.closeSync(archiveFd);
    if (manifestFd !== undefined) fs.closeSync(manifestFd);
    db.close();
    if (!complete) {
      if (archiveCreated) fs.unlinkSync(archive);
      if (manifestCreated) fs.unlinkSync(manifest);
    }
  }
}

async function unpackMirror({ archive, manifest, database }) {
  if (fs.statSync(manifest).size > 4096) throw new Error('Mirror manifest is too large');
  const expected = JSON.parse(fs.readFileSync(manifest, 'utf8'));
  if (expected?.version !== 1 || !Number.isSafeInteger(expected.cards) || expected.cards <= 0 ||
      !Number.isSafeInteger(expected.databaseBytes) || expected.databaseBytes <= 0 ||
      !Number.isSafeInteger(expected.archiveBytes) || expected.archiveBytes <= 0 ||
      !/^[a-f0-9]{64}$/.test(expected.databaseSha256) || !/^[a-f0-9]{64}$/.test(expected.archiveSha256)) {
    throw new Error('Invalid mirror manifest');
  }
  const descriptor = fs.openSync(database, 'wx');
  let complete = false;
  try {
    const sourceHash = createHash('sha256');
    const archiveHash = createHash('sha256');
    const sourceSize = { bytes: 0 };
    const archiveSize = { bytes: 0 };
    await pipeline(fs.createReadStream(archive), measured(archiveHash, archiveSize, expected.archiveBytes),
      createGunzip(), measured(sourceHash, sourceSize, expected.databaseBytes),
      fs.createWriteStream(database, { fd: descriptor }));
    if (sourceSize.bytes !== expected.databaseBytes || archiveSize.bytes !== expected.archiveBytes ||
        sourceHash.digest('hex') !== expected.databaseSha256 || archiveHash.digest('hex') !== expected.archiveSha256) {
      throw new Error('Mirror checksum or size mismatch');
    }
    const db = new DatabaseSync(database, { readOnly: true });
    try {
      if (checkCatalog(db) !== expected.cards) throw new Error('Mirror card count mismatch');
    } finally {
      db.close();
    }
    complete = true;
    return expected;
  } finally {
    if (!complete) fs.unlinkSync(database);
  }
}

if (require.main === module) {
  const [mode, database, archive, manifest] = process.argv.slice(2);
  if (!['pack', 'unpack'].includes(mode) || !database || !archive || !manifest || process.argv.length !== 6) {
    console.error('Expected: node scripts/scryfall-mirror.cjs <pack|unpack> <database.sqlite> <archive.gz> <manifest.json>');
    process.exitCode = 1;
  } else {
    const options = { database: path.resolve(database), archive: path.resolve(archive), manifest: path.resolve(manifest) };
    (mode === 'pack' ? packMirror(options) : unpackMirror(options))
      .then((result) => console.log(`Catalog mirror ${mode} complete: ${JSON.stringify(result)}`))
      .catch((error) => { console.error(`Catalog mirror ${mode} failed: ${error.message}`); process.exitCode = 1; });
  }
}

module.exports = { packMirror, unpackMirror };
