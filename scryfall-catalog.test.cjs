const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');
const { test } = require('node:test');
const { gzipSync } = require('node:zlib');
const { createHash } = require('node:crypto');
const { argumentsFrom, importCatalog } = require('./scripts/import-scryfall-catalog.cjs');
const { downloadSnapshots } = require('./scripts/download-scryfall-catalog.cjs');
const { shouldUpdatePrices, updatePrices } = require('./scripts/update-scryfall-prices.cjs');
const { updateCards } = require('./scripts/update-scryfall-cards.cjs');
const { argumentsFrom: auxiliaryArguments, updateAuxiliary } = require('./scripts/update-scryfall-auxiliary.cjs');
const { exportCatalog } = require('./scripts/export-scryfall-d1.cjs');

function fixture(t) {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-catalog-'));
  t.after(() => fs.rmSync(directory, { recursive: true, force: true }));
  const config = {
    database: path.join(directory, 'catalog.sqlite'),
    cards: path.join(directory, 'cards.gz'),
    'art-tags': path.join(directory, 'art.gz'),
    'oracle-tags': path.join(directory, 'oracle.gz'),
    rulings: path.join(directory, 'rulings.gz'),
  };
  const card = {
    object: 'card', id: 'card-1', oracle_id: 'oracle-1', illustration_id: 'art-1', name: 'Example',
    lang: 'en', set: 'set', collector_number: '1', prices: { usd: '1.23', eur: null },
    card_faces: [{ name: 'First', image_uris: { normal: 'https://example.test/first.jpg' } }],
  };
  const tag = (id, type, target, targetId) => ({
    object: 'tag', id, type, slug: id, parent_ids: ['parent'],
    taggings: [{ [target]: targetId, weight: 'strong', annotation: 'example' }],
  });
  const ruling = { object: 'ruling', oracle_id: 'oracle-1', source: 'wotc', published_at: '2025-01-01', comment: 'Example ruling.' };
  const write = (file, values) => fs.writeFileSync(file, gzipSync(values.map((value) => JSON.stringify(value)).join('\n') + '\n'));
  write(config.cards, [card, { object: 'card', id: 'card-2', name: 'Other', prices: null }]);
  write(config['art-tags'], [tag('art-tag', 'illustration', 'illustration_id', 'art-1')]);
  write(config['oracle-tags'], [tag('oracle-tag', 'oracle', 'oracle_id', 'oracle-1')]);
  write(config.rulings, [ruling]);
  return { config, card, ruling };
}

test('local catalog import preserves printings, separated prices, tags, artwork links, and rulings', async (t) => {
  const { config, card, ruling } = fixture(t);
  const counts = await importCatalog(config);
  assert.deepEqual(counts, { cards: 2, artTags: 1, oracleTags: 1, taggings: 2, rulings: 1 });
  const db = new DatabaseSync(config.database, { readOnly: true });
  try {
    const stored = JSON.parse(db.prepare('SELECT data FROM scryfall_cards WHERE id = ?').get(card.id).data);
    const prices = JSON.parse(db.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get(card.id).data);
    assert.equal(Object.hasOwn(stored, 'prices'), false);
    assert.deepEqual({ ...stored, prices }, card);
    assert.equal(db.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get('card-2').data, 'null');
    const tagging = db.prepare('SELECT data FROM scryfall_taggings WHERE target_id = ?').get('art-1');
    assert.deepEqual(JSON.parse(tagging.data), { illustration_id: 'art-1', weight: 'strong', annotation: 'example' });
    assert.deepEqual(JSON.parse(db.prepare('SELECT data FROM scryfall_rulings WHERE oracle_id = ?').get('oracle-1').data), ruling);
    assert.deepEqual(JSON.parse(db.prepare('SELECT counts FROM scryfall_import').get().counts), counts);
  } finally {
    db.close();
  }
});

test('local import refuses an existing database and never overwrites it', async (t) => {
  const { config } = fixture(t);
  fs.writeFileSync(config.database, 'existing file');
  await assert.rejects(importCatalog(config), /exist/i);
  assert.equal(fs.readFileSync(config.database, 'utf8'), 'existing file');
});

test('corrupt or empty snapshots do not produce a completed catalog', async (t) => {
  for (const kind of ['corrupt', 'empty']) {
    const { config } = fixture(t);
    if (kind === 'corrupt') {
      const data = fs.readFileSync(config.rulings);
      fs.writeFileSync(config.rulings, data.subarray(0, data.length - 4));
    } else {
      fs.writeFileSync(config.rulings, gzipSync(''));
    }
    await assert.rejects(importCatalog(config), /incomplete/i);
    const db = new DatabaseSync(config.database, { readOnly: true });
    try {
      assert.equal(db.prepare("SELECT count(*) AS count FROM sqlite_schema WHERE name = 'scryfall_import'").get().count, 0);
    } finally {
      db.close();
    }
  }
});

test('import command requires all paths and rejects duplicate or unknown options', () => {
  assert.throws(() => argumentsFrom(['--database', 'catalog.sqlite']), /expected/i);
  assert.throws(() => argumentsFrom(['--remote', 'yes']), /expected/i);
  assert.throws(() => argumentsFrom(['--database', 'a', '--database', 'b']), /expected/i);
  assert.throws(() => argumentsFrom(['--database', 'a', '--snapshot-dir', 'b', '--cards', 'c']), /expected/i);
  assert.equal(argumentsFrom(['--database', 'a', '--snapshot-dir', 'b'])['snapshot-dir'], path.resolve('b'));
});

function fakeScryfall(config, alterMetadata = (value) => value) {
  const files = {
    all_cards: fs.readFileSync(config.cards),
    art_tags: fs.readFileSync(config['art-tags']),
    oracle_tags: fs.readFileSync(config['oracle-tags']),
    rulings: fs.readFileSync(config.rulings),
  };
  const data = Object.entries(files).map(([type, contents]) => ({
    type, jsonl_download_uri: `https://data.scryfall.io/${type}.jsonl.gz`,
    compressed_size: contents.length, updated_at: '2026-01-01T00:00:00Z',
  }));
  return async (url, options) => {
    assert.equal(options.headers['User-Agent'], 'CommanderApp/1.0');
    assert.equal(options.redirect, 'error');
    if (url === 'https://api.scryfall.com/bulk-data') {
      return Response.json(alterMetadata({ object: 'list', has_more: false, data }));
    }
    const type = path.basename(new URL(url).pathname).replace('.jsonl.gz', '');
    assert.ok(files[type], `Unexpected request ${url}`);
    return new Response(files[type]);
  };
}

test('downloaded snapshots are verified before import and preserve provenance', async (t) => {
  const { config } = fixture(t);
  const directory = path.join(path.dirname(config.database), 'download');
  const manifest = await downloadSnapshots(directory, fakeScryfall(config));
  assert.equal(manifest.files.length, 4);
  assert.equal(manifest.files.find((entry) => entry.type === 'all_cards').records, 2);
  const counts = await importCatalog({ database: config.database, 'snapshot-dir': directory });
  assert.equal(counts.cards, 2);
  const db = new DatabaseSync(config.database, { readOnly: true });
  try {
    const provenance = JSON.parse(db.prepare('SELECT snapshots FROM scryfall_import').get().snapshots);
    assert.equal(provenance.files.find((entry) => entry.type === 'all_cards').sha256,
      manifest.files.find((entry) => entry.type === 'all_cards').sha256);
  } finally {
    db.close();
  }
  const manifestPath = path.join(directory, 'manifest.json');
  const editedManifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));
  editedManifest.files.find((entry) => entry.type === 'rulings').records += 1;
  fs.writeFileSync(manifestPath, JSON.stringify(editedManifest));
  const mismatchDatabase = path.join(path.dirname(config.database), 'mismatch.sqlite');
  await assert.rejects(importCatalog({ database: mismatchDatabase, 'snapshot-dir': directory }), /record count mismatch/i);
  const incomplete = new DatabaseSync(mismatchDatabase, { readOnly: true });
  try {
    assert.equal(incomplete.prepare("SELECT count(*) AS count FROM sqlite_schema WHERE name = 'scryfall_import'").get().count, 0);
  } finally {
    incomplete.close();
  }
  fs.writeFileSync(manifestPath, JSON.stringify(manifest));
  fs.appendFileSync(path.join(directory, 'all_cards.jsonl.gz'), 'changed');
  const otherDatabase = path.join(path.dirname(config.database), 'other.sqlite');
  await assert.rejects(importCatalog({ database: otherDatabase, 'snapshot-dir': directory }), /size mismatch/i);
  assert.equal(fs.existsSync(otherDatabase), false);
  await assert.rejects(downloadSnapshots(directory, fakeScryfall(config)), /exist/i);
});

test('download failures and invalid metadata never create a verified manifest', async (t) => {
  const { config } = fixture(t);
  const parent = path.dirname(config.database);
  let requests = 0;
  const limited = async () => {
    requests += 1;
    return new Response('', { status: 429, headers: { 'Retry-After': '30' } });
  };
  const rateDirectory = path.join(parent, 'rate-limited');
  await assert.rejects(downloadSnapshots(rateDirectory, limited), /HTTP 429.*Retry-After: 30/);
  assert.equal(requests, 1);
  assert.equal(fs.existsSync(path.join(rateDirectory, 'manifest.json')), false);
  const invalidDirectory = path.join(parent, 'invalid');
  const badHost = fakeScryfall(config, (body) => {
    body.data[0].jsonl_download_uri = 'https://example.test/other.gz';
    return body;
  });
  await assert.rejects(downloadSnapshots(invalidDirectory, badHost), /unexpected download host/i);
  assert.equal(fs.existsSync(path.join(invalidDirectory, 'manifest.json')), false);
  const partialDirectory = path.join(parent, 'partial');
  const wrongSize = fakeScryfall(config, (body) => {
    body.data[0].compressed_size += 1;
    return body;
  });
  await assert.rejects(downloadSnapshots(partialDirectory, wrongSize), /size does not match/i);
  assert.equal(fs.existsSync(path.join(partialDirectory, 'manifest.json')), false);
  const corruptDirectory = path.join(parent, 'corrupt');
  fs.writeFileSync(config['art-tags'], Buffer.from('not a gzip file'));
  await assert.rejects(downloadSnapshots(corruptDirectory, fakeScryfall(config)), /incomplete/i);
  assert.equal(fs.existsSync(path.join(corruptDirectory, 'manifest.json')), false);
});

test('weekly price policy honors USD variants, threshold crossings, and availability', () => {
  assert.equal(shouldUpdatePrices({ usd: '0.40' }, { usd: '0.90' }), false);
  assert.equal(shouldUpdatePrices({ usd: '0.90' }, { usd: '1.00' }), false);
  assert.equal(shouldUpdatePrices({ usd: '0.90' }, { usd: '1.01' }), true);
  assert.equal(shouldUpdatePrices({ usd: '1.01' }, { usd: '0.90' }), true);
  assert.equal(shouldUpdatePrices({ usd: '0.20', usd_foil: '2.00', eur: '0.30' },
    { usd: '0.20', usd_foil: '2.00', eur: '0.40' }), true);
  assert.equal(shouldUpdatePrices({ usd: '0.20', usd_etched: '1.01' }, { usd: '0.30', usd_etched: '1.01' }), true);
  assert.equal(shouldUpdatePrices({ usd: null }, { usd: '0.10' }), true);
  assert.equal(shouldUpdatePrices({ eur: '0.10' }, { eur: null }), true);
  assert.equal(shouldUpdatePrices(undefined, null), true);
  assert.equal(shouldUpdatePrices({ usd: '2.00', eur: '1.00' }, { eur: '1.00', usd: '2.00' }), false);
  assert.throws(() => shouldUpdatePrices({ usd: '2.00' }, { usd: 'invalid' }), /invalid price/i);
});

test('verified weekly price refresh updates only qualifying prices and rolls back on unmatched cards', async (t) => {
  const { config, card } = fixture(t);
  const parent = path.dirname(config.database);
  const cheap = { object: 'card', id: 'cheap-card', name: 'Cheap', prices: { usd: '0.20', eur: '0.10' } };
  const initialOther = { object: 'card', id: 'card-2', name: 'Other', prices: null };
  const writeCards = (cards) => fs.writeFileSync(config.cards,
    gzipSync(cards.map((value) => JSON.stringify(value)).join('\n') + '\n'));
  writeCards([card, initialOther, cheap]);
  const initial = path.join(parent, 'initial');
  await downloadSnapshots(initial, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': initial });
  let db = new DatabaseSync(config.database, { readOnly: true });
  let refreshedAt;
  try {
    refreshedAt = db.prepare('SELECT prices_refreshed_at FROM scryfall_import').get().prices_refreshed_at;
  } finally {
    db.close();
  }
  const nextCard = { ...card, prices: { usd: '0.90', eur: null } };
  const other = { object: 'card', id: 'card-2', name: 'Other', prices: { usd: null } };
  const cheapNext = { ...cheap, prices: { usd: '0.30', eur: '0.10' } };
  writeCards([nextCard, other, cheapNext]);
  const newer = (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-02T00:00:00Z'; });
    return body;
  };
  const next = path.join(parent, 'next');
  await downloadSnapshots(next, fakeScryfall(config, newer));
  const due = new Date(Date.parse(refreshedAt) + 7 * 24 * 60 * 60 * 1000);
  await assert.rejects(updatePrices({ database: config.database, snapshotDir: next }, new Date(due.getTime() - 1)), /not due/i);
  assert.deepEqual(await updatePrices({ database: config.database, snapshotDir: next }, due), { examined: 3, updated: 2 });
  db = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.deepEqual(JSON.parse(db.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get(card.id).data), nextCard.prices);
    assert.deepEqual(JSON.parse(db.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get('card-2').data), other.prices);
    assert.deepEqual(JSON.parse(db.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get('cheap-card').data), cheap.prices);
    assert.equal(db.prepare('SELECT prices_refreshed_at FROM scryfall_import').get().prices_refreshed_at, due.toISOString());
  } finally {
    db.close();
  }
  await assert.rejects(updatePrices({ database: config.database, snapshotDir: next },
    new Date(due.getTime() + 7 * 24 * 60 * 60 * 1000)), /not newer/i);

  writeCards([{ ...nextCard, prices: { usd: '3.00', eur: null } }, { ...other, id: 'new-card' }, cheapNext]);
  const changed = path.join(parent, 'changed');
  await downloadSnapshots(changed, fakeScryfall(config, (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-03T00:00:00Z'; });
    return body;
  }));
  await assert.rejects(updatePrices({ database: config.database, snapshotDir: changed },
    new Date(due.getTime() + 7 * 24 * 60 * 60 * 1000)), /new printing/i);
  db = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.deepEqual(JSON.parse(db.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get(card.id).data), nextCard.prices);
    assert.equal(db.prepare('SELECT prices_refreshed_at FROM scryfall_import').get().prices_refreshed_at, due.toISOString());
  } finally {
    db.close();
  }
});

test('card refresh changes only metadata and adds printings without refreshing existing prices', async (t) => {
  const { config, card } = fixture(t);
  const parent = path.dirname(config.database);
  const initial = path.join(parent, 'initial');
  await downloadSnapshots(initial, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': initial });
  const writeCards = (cards) => fs.writeFileSync(config.cards,
    gzipSync(cards.map((value) => JSON.stringify(value)).join('\n') + '\n'));
  const revised = { ...card, name: 'Updated', prices: { usd: '3.50', eur: null } };
  const unchanged = { name: 'Other', id: 'card-2', object: 'card', prices: { usd: '0.50' } };
  const added = { object: 'card', id: 'card-3', name: 'New', prices: { usd: '0.20' } };
  writeCards([revised, unchanged, added]);
  const next = path.join(parent, 'next');
  await downloadSnapshots(next, fakeScryfall(config, (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-03T00:00:00Z'; });
    return body;
  }));
  const configUpdate = { database: config.database, snapshotDir: next };
  let db = new DatabaseSync(config.database);
  let due;
  try {
    due = new Date(Date.parse(db.prepare('SELECT prices_refreshed_at FROM scryfall_import').get().prices_refreshed_at) +
      7 * 24 * 60 * 60 * 1000);
    db.exec(`CREATE TABLE changed_cards (id TEXT);
      CREATE TRIGGER record_card_updates AFTER UPDATE ON scryfall_cards
      BEGIN INSERT INTO changed_cards VALUES (new.id); END;`);
  } finally {
    db.close();
  }
  assert.deepEqual(await updateCards(configUpdate), { examined: 3, added: 1, updated: 1, removed: 0 });
  db = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.deepEqual(db.prepare('SELECT id FROM changed_cards').all().map((row) => row.id), ['card-1']);
    assert.equal(db.prepare('SELECT name FROM scryfall_cards WHERE id = ?').get(card.id).name, 'Updated');
    assert.deepEqual(JSON.parse(db.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get(card.id).data), card.prices);
    assert.equal(db.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get('card-2').data, 'null');
    assert.deepEqual(JSON.parse(db.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get(added.id).data), added.prices);
    const state = db.prepare('SELECT cards_snapshot, prices_snapshot FROM scryfall_import').get();
    assert.equal(JSON.parse(state.cards_snapshot).updatedAt, '2026-01-03T00:00:00Z');
    assert.equal(JSON.parse(state.prices_snapshot).updatedAt, '2026-01-01T00:00:00Z');
  } finally {
    db.close();
  }
  await assert.rejects(updateCards(configUpdate), /not newer/i);
  const older = path.join(parent, 'older');
  await downloadSnapshots(older, fakeScryfall(config, (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-02T00:00:00Z'; });
    return body;
  }));
  await assert.rejects(updatePrices({ database: config.database, snapshotDir: older }, due), /older than the current card metadata/i);
  assert.deepEqual(await updatePrices(configUpdate, due), { examined: 3, updated: 2 });
});

test('card refresh rolls back additions and edits for missing or duplicate printings and incorrect counts', async (t) => {
  const { config, card } = fixture(t);
  const parent = path.dirname(config.database);
  const initial = path.join(parent, 'initial');
  await downloadSnapshots(initial, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': initial });
  const writeCards = (cards) => fs.writeFileSync(config.cards,
    gzipSync(cards.map((value) => JSON.stringify(value)).join('\n') + '\n'));
  const newer = (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-02T00:00:00Z'; });
    return body;
  };
  const revised = { ...card, name: 'Changed' };
  const added = { object: 'card', id: 'new-card', name: 'New', prices: null };
  writeCards([revised, added]);
  const missing = path.join(parent, 'missing');
  await downloadSnapshots(missing, fakeScryfall(config, newer));
  const report = path.join(parent, 'card-removals.jsonl');
  let digest;
  await assert.rejects(updateCards({ database: config.database, snapshotDir: missing, reviewFile: report }), (error) => {
    assert.match(error.message, /removals require review: 1 record/i);
    digest = error.removalDigest;
    return true;
  });
  assert.equal(createHash('sha256').update(fs.readFileSync(report)).digest('hex'), digest);
  assert.equal(JSON.parse(fs.readFileSync(report, 'utf8')).id, 'card-2');

  writeCards([revised, revised, added]);
  const duplicate = path.join(parent, 'duplicate');
  await downloadSnapshots(duplicate, fakeScryfall(config, newer));
  await assert.rejects(updateCards({ database: config.database, snapshotDir: duplicate }), /unique constraint/i);

  writeCards([revised, { object: 'card', id: 'card-2', name: 'Other', prices: null }, added]);
  const badCount = path.join(parent, 'bad-count');
  await downloadSnapshots(badCount, fakeScryfall(config, newer));
  const manifestPath = path.join(badCount, 'manifest.json');
  const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));
  manifest.files.find((entry) => entry.type === 'all_cards').records += 1;
  fs.writeFileSync(manifestPath, JSON.stringify(manifest));
  await assert.rejects(updateCards({ database: config.database, snapshotDir: badCount }), /record count mismatch/i);

  const db = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.equal(db.prepare('SELECT name FROM scryfall_cards WHERE id = ?').get(card.id).name, card.name);
    assert.equal(db.prepare('SELECT count(*) AS count FROM scryfall_cards').get().count, 2);
    assert.equal(db.prepare('SELECT count(*) AS count FROM scryfall_prices').get().count, 2);
    assert.equal(JSON.parse(db.prepare('SELECT cards_snapshot FROM scryfall_import').get().cards_snapshot).updatedAt,
      '2026-01-01T00:00:00Z');
  } finally {
    db.close();
  }
  await assert.rejects(updateCards({ database: config.database, snapshotDir: missing, approveRemovals: '0'.repeat(64) }),
    /removals require review/i);
  const changedPrice = new DatabaseSync(config.database);
  try {
    changedPrice.prepare('UPDATE scryfall_prices SET data = ? WHERE card_id = ?').run('{"usd":"2.00"}', 'card-2');
  } finally {
    changedPrice.close();
  }
  await assert.rejects(updateCards({ database: config.database, snapshotDir: missing, approveRemovals: digest }),
    /removals require review/i);
  const restoredPrice = new DatabaseSync(config.database);
  try {
    restoredPrice.prepare('UPDATE scryfall_prices SET data = ? WHERE card_id = ?').run('null', 'card-2');
  } finally {
    restoredPrice.close();
  }
  assert.deepEqual(await updateCards({ database: config.database, snapshotDir: missing, approveRemovals: digest }),
    { examined: 2, added: 1, updated: 1, removed: 1 });
  const updated = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.equal(updated.prepare('SELECT count(*) AS count FROM scryfall_cards WHERE id = ?').get('card-2').count, 0);
    assert.equal(updated.prepare('SELECT count(*) AS count FROM scryfall_prices WHERE card_id = ?').get('card-2').count, 0);
    assert.equal(updated.prepare('SELECT name FROM scryfall_cards WHERE id = ?').get(card.id).name, 'Changed');
  } finally {
    updated.close();
  }
});

test('card refresh upgrades an earlier verified catalog but rejects one without verified provenance', async (t) => {
  const { config } = fixture(t);
  const parent = path.dirname(config.database);
  const initial = path.join(parent, 'initial');
  await downloadSnapshots(initial, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': initial });
  let db = new DatabaseSync(config.database);
  try {
    db.exec('ALTER TABLE scryfall_import DROP COLUMN cards_refreshed_at');
    db.exec('ALTER TABLE scryfall_import DROP COLUMN cards_snapshot');
  } finally {
    db.close();
  }
  const next = path.join(parent, 'next');
  await downloadSnapshots(next, fakeScryfall(config, (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-02T00:00:00Z'; });
    return body;
  }));
  assert.deepEqual(await updateCards({ database: config.database, snapshotDir: next }), { examined: 2, added: 0, updated: 0, removed: 0 });
  db = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.equal(JSON.parse(db.prepare('SELECT cards_snapshot FROM scryfall_import').get().cards_snapshot).updatedAt,
      '2026-01-02T00:00:00Z');
  } finally {
    db.close();
  }

  const manual = { ...config, database: path.join(parent, 'manual.sqlite') };
  await importCatalog(manual);
  await assert.rejects(updateCards({ database: manual.database, snapshotDir: next }), /verified initial import/i);
});

test('card refresh rejects metadata older than a completed price refresh', async (t) => {
  const { config } = fixture(t);
  const parent = path.dirname(config.database);
  const initial = path.join(parent, 'initial');
  await downloadSnapshots(initial, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': initial });
  const db = new DatabaseSync(config.database, { readOnly: true });
  let due;
  try {
    due = new Date(Date.parse(db.prepare('SELECT prices_refreshed_at FROM scryfall_import').get().prices_refreshed_at) +
      7 * 24 * 60 * 60 * 1000);
  } finally {
    db.close();
  }
  const makeSnapshot = async (name, date) => {
    const directory = path.join(parent, name);
    await downloadSnapshots(directory, fakeScryfall(config, (body) => {
      body.data.forEach((entry) => { entry.updated_at = date; });
      return body;
    }));
    return directory;
  };
  const newest = await makeSnapshot('newest', '2026-01-03T00:00:00Z');
  await updatePrices({ database: config.database, snapshotDir: newest }, due);
  const older = await makeSnapshot('older', '2026-01-02T00:00:00Z');
  await assert.rejects(updateCards({ database: config.database, snapshotDir: older }), /older than the current price snapshot/i);
});

test('auxiliary refresh changes only affected tags, taggings and ruling occurrences', async (t) => {
  const { config, ruling } = fixture(t);
  const parent = path.dirname(config.database);
  const write = (file, values) => fs.writeFileSync(file, gzipSync(values.map((value) => JSON.stringify(value)).join('\n') + '\n'));
  const art = { object: 'tag', id: 'art-tag', type: 'illustration', slug: 'art-tag', parent_ids: ['parent'],
    taggings: [{ illustration_id: 'art-1', weight: 'strong', annotation: 'example' }] };
  write(config.rulings, [ruling, ruling]);
  const initial = path.join(parent, 'initial');
  await downloadSnapshots(initial, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': initial });
  let db = new DatabaseSync(config.database);
  try {
    db.exec(`CREATE TABLE changed_auxiliary (kind TEXT);
      CREATE TRIGGER tag_updates AFTER UPDATE ON scryfall_tags BEGIN INSERT INTO changed_auxiliary VALUES ('tag'); END;
      CREATE TRIGGER tagging_updates AFTER UPDATE ON scryfall_taggings BEGIN INSERT INTO changed_auxiliary VALUES ('tagging'); END;
      CREATE TRIGGER ruling_deletes AFTER DELETE ON scryfall_rulings BEGIN INSERT INTO changed_auxiliary VALUES ('ruling-delete'); END;
      CREATE TRIGGER state_updates AFTER UPDATE ON scryfall_import BEGIN INSERT INTO changed_auxiliary VALUES ('state'); END;`);
  } finally {
    db.close();
  }
  const addedTag = { object: 'tag', id: 'new-tag', type: 'illustration', slug: 'new', taggings: [
    { illustration_id: 'art-2', weight: 'median' },
  ] };
  write(config['art-tags'], [{ ...art, slug: 'renamed', taggings: [
    { annotation: 'example', weight: 'weak', illustration_id: 'art-1' },
  ] }, addedTag]);
  write(config.rulings, [{ comment: ruling.comment, published_at: ruling.published_at, source: ruling.source,
    oracle_id: ruling.oracle_id, object: 'ruling' }, ruling, { ...ruling, comment: 'New ruling.' }]);
  const next = path.join(parent, 'next');
  await downloadSnapshots(next, fakeScryfall(config, (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-02T00:00:00Z'; });
    return body;
  }));
  const args = { database: config.database, snapshotDir: next };
  assert.deepEqual(await updateAuxiliary(args), {
    tags: { examined: 2, added: 1, updated: 1, removed: 0 },
    taggings: { added: 1, updated: 1, removed: 0 },
    rulings: { examined: 3, added: 1, removed: 0 },
  });
  assert.deepEqual(await updateAuxiliary(args), {
    tags: { examined: 0, added: 0, updated: 0, removed: 0 },
    taggings: { added: 0, updated: 0, removed: 0 },
    rulings: { examined: 0, added: 0, removed: 0 },
  });
  db = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.deepEqual(db.prepare('SELECT kind FROM changed_auxiliary ORDER BY rowid').all().map((row) => row.kind),
      ['tag', 'tagging', 'state']);
    assert.equal(db.prepare('SELECT count(*) AS count FROM scryfall_rulings WHERE data = ?').get(JSON.stringify(ruling)).count, 2);
    assert.equal(db.prepare('SELECT count(*) AS count FROM scryfall_cards').get().count, 2);
    assert.equal(JSON.parse(db.prepare('SELECT auxiliary_snapshots FROM scryfall_import').get().auxiliary_snapshots).art_tags.updatedAt,
      '2026-01-02T00:00:00Z');
  } finally {
    db.close();
  }
});

test('auxiliary removals require a review report and approval for the exact changes', async (t) => {
  const { config, ruling } = fixture(t);
  const parent = path.dirname(config.database);
  const write = (file, values) => fs.writeFileSync(file, gzipSync(values.map((value) => JSON.stringify(value)).join('\n') + '\n'));
  const tag = { object: 'tag', id: 'art-tag', type: 'illustration', slug: 'art-tag', taggings: [
    { illustration_id: 'art-1', weight: 'strong' }, { illustration_id: 'art-2', weight: 'weak' },
  ] };
  const removedTag = { object: 'tag', id: 'removed-tag', type: 'illustration', slug: 'removed', taggings: [
    { illustration_id: 'art-3', weight: 'median' },
  ] };
  write(config['art-tags'], [tag, removedTag]);
  write(config.rulings, [ruling, ruling]);
  const initial = path.join(parent, 'initial');
  await downloadSnapshots(initial, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': initial });
  write(config['art-tags'], [{ ...tag, slug: 'updated', taggings: [tag.taggings[0]] }]);
  write(config.rulings, [ruling]);
  const next = path.join(parent, 'next');
  await downloadSnapshots(next, fakeScryfall(config, (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-02T00:00:00Z'; });
    return body;
  }));
  const report = path.join(parent, 'review.jsonl');
  let digest;
  await assert.rejects(updateAuxiliary({ database: config.database, snapshotDir: next, reviewFile: report }), (error) => {
    assert.match(error.message, /removals require review: 4 record/i);
    digest = error.removalDigest;
    return true;
  });
  const reportData = fs.readFileSync(report);
  assert.equal(createHash('sha256').update(reportData).digest('hex'), digest);
  await assert.rejects(updateAuxiliary({ database: config.database, snapshotDir: next, reviewFile: report }), /exist/i);
  assert.deepEqual(fs.readFileSync(report), reportData);
  const entries = reportData.toString('utf8').trim().split('\n').map((line) => JSON.parse(line));
  assert.deepEqual(entries.map((entry) => entry.kind).sort(), ['ruling', 'tag', 'tagging', 'tagging']);
  let db = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.equal(db.prepare('SELECT slug FROM scryfall_tags WHERE id = ?').get(tag.id).slug, 'art-tag');
    assert.equal(db.prepare('SELECT count(*) AS count FROM scryfall_rulings').get().count, 2);
    assert.equal(db.prepare('SELECT count(*) AS count FROM scryfall_taggings').get().count, 4);
  } finally {
    db.close();
  }
  await assert.rejects(updateAuxiliary({ database: config.database, snapshotDir: next, approveRemovals: '0'.repeat(64) }),
    /removals require review/i);
  const result = await updateAuxiliary({ database: config.database, snapshotDir: next, approveRemovals: digest });
  assert.equal(result.tags.removed, 1);
  assert.equal(result.taggings.removed, 2);
  assert.equal(result.rulings.removed, 1);
  db = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.equal(db.prepare('SELECT slug FROM scryfall_tags WHERE id = ?').get(tag.id).slug, 'updated');
    assert.equal(db.prepare('SELECT count(*) AS count FROM scryfall_rulings').get().count, 1);
    assert.equal(db.prepare('SELECT count(*) AS count FROM scryfall_taggings').get().count, 2);
    assert.equal(db.prepare('SELECT count(*) AS count FROM scryfall_tags WHERE id = ?').get(removedTag.id).count, 0);
  } finally {
    db.close();
  }
});

test('auxiliary refresh rejects invalid snapshots and upgrades old verified catalogs', async (t) => {
  const { config } = fixture(t);
  const parent = path.dirname(config.database);
  const initial = path.join(parent, 'initial');
  await downloadSnapshots(initial, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': initial });
  let db = new DatabaseSync(config.database);
  try {
    db.exec('ALTER TABLE scryfall_import DROP COLUMN auxiliary_refreshed_at');
    db.exec('ALTER TABLE scryfall_import DROP COLUMN auxiliary_snapshots');
  } finally {
    db.close();
  }
  const next = path.join(parent, 'next');
  await downloadSnapshots(next, fakeScryfall(config, (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-02T00:00:00Z'; });
    return body;
  }));
  const manifestPath = path.join(next, 'manifest.json');
  const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));
  manifest.files.find((entry) => entry.type === 'art_tags').records += 1;
  fs.writeFileSync(manifestPath, JSON.stringify(manifest));
  await assert.rejects(updateAuxiliary({ database: config.database, snapshotDir: next }), /record count mismatch/i);
  db = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.equal(db.prepare('PRAGMA table_info(scryfall_import)').all().some((column) => column.name === 'auxiliary_snapshots'), false);
  } finally {
    db.close();
  }
  manifest.files.find((entry) => entry.type === 'art_tags').records -= 1;
  fs.writeFileSync(manifestPath, JSON.stringify(manifest));
  await updateAuxiliary({ database: config.database, snapshotDir: next });
  await assert.rejects(updateAuxiliary({ database: config.database, snapshotDir: initial }), /older than the previous snapshot/i);
  const manual = { ...config, database: path.join(parent, 'manual.sqlite') };
  await importCatalog(manual);
  await assert.rejects(updateAuxiliary({ database: manual.database, snapshotDir: next }), /verified initial import/i);
  assert.throws(() => auxiliaryArguments(['--database', 'x', '--snapshot-dir', 'y', '--approve-removals', 'bad']), /expected/i);
  assert.throws(() => auxiliaryArguments(['--database', 'x', '--database', 'y']), /expected/i);
});

test('D1 SQL export preserves catalog data and splits oversized statements', async (t) => {
  const { config, ruling } = fixture(t);
  await importCatalog(config);
  const parent = path.dirname(config.database);
  const source = new DatabaseSync(config.database);
  try {
    source.prepare('UPDATE scryfall_cards SET name = ? WHERE id = ?').run("O'Brien\nCard", 'card-1');
    const large = { object: 'tag', description: "O'Brien 世界🎴\n".repeat(9000) };
    source.prepare('UPDATE scryfall_tags SET data = ? WHERE id = ?').run(JSON.stringify(large), 'art-tag');
    source.prepare('INSERT INTO scryfall_rulings VALUES (?, ?)').run(ruling.oracle_id, JSON.stringify(ruling));
  } finally {
    source.close();
  }
  const output = path.join(parent, 'catalog.sql');
  const result = exportCatalog({ database: config.database, output });
  assert.equal(result.counts.scryfall_cards, 2);
  assert.equal(result.counts.scryfall_rulings, 2);
  const sql = fs.readFileSync(output, 'utf8');
  assert.match(sql, /UPDATE scryfall_tags SET data = data \|\|/);
  assert.ok(sql.includes('),\n('), 'Multiple rows should share a bounded SQL statement');
  const exported = new DatabaseSync(path.join(parent, 'restored.sqlite'));
  const original = new DatabaseSync(config.database, { readOnly: true });
  try {
    exported.exec('PRAGMA foreign_keys = ON');
    exported.exec(sql);
    for (const table of ['scryfall_cards', 'scryfall_prices', 'scryfall_tags', 'scryfall_taggings', 'scryfall_rulings', 'scryfall_import']) {
      assert.deepEqual(exported.prepare(`SELECT * FROM ${table} ORDER BY rowid`).all(),
        original.prepare(`SELECT * FROM ${table} ORDER BY rowid`).all());
    }
  } finally {
    exported.close();
    original.close();
  }
  assert.throws(() => exportCatalog({ database: config.database, output }), /exist/i);
});

test('D1 SQL export fails without leaving a partial file for invalid source data', async (t) => {
  const { config } = fixture(t);
  await importCatalog(config);
  const db = new DatabaseSync(config.database);
  try {
    db.prepare('UPDATE scryfall_cards SET name = ? WHERE id = ?').run('invalid\0name', 'card-2');
  } finally {
    db.close();
  }
  const output = path.join(path.dirname(config.database), 'incomplete.sql');
  assert.throws(() => exportCatalog({ database: config.database, output }), /NUL character/i);
  assert.equal(fs.existsSync(output), false);
  const oversized = new DatabaseSync(config.database);
  try {
    oversized.prepare('UPDATE scryfall_cards SET name = ? WHERE id = ?').run('Other', 'card-2');
    oversized.prepare('UPDATE scryfall_tags SET data = ? WHERE id = ?').run(JSON.stringify({ value: 'x'.repeat(2000000) }), 'art-tag');
  } finally {
    oversized.close();
  }
  assert.throws(() => exportCatalog({ database: config.database, output }), /row size limit/i);
  assert.equal(fs.existsSync(output), false);
  const largeKey = new DatabaseSync(config.database);
  try {
    largeKey.prepare('UPDATE scryfall_tags SET data = ? WHERE id = ?').run('{}', 'art-tag');
    const id = 'x'.repeat(100000);
    largeKey.prepare('INSERT INTO scryfall_cards VALUES (?, NULL, NULL, ?, NULL, NULL, NULL, ?)')
      .run(id, 'Large key', '{}');
    largeKey.prepare('INSERT INTO scryfall_prices VALUES (?, ?)').run(id, null);
  } finally {
    largeKey.close();
  }
  assert.throws(() => exportCatalog({ database: config.database, output }), /statement limit/i);
  assert.equal(fs.existsSync(output), false);
});
