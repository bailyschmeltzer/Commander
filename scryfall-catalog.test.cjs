const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');
const { test } = require('node:test');
const { gzipSync } = require('node:zlib');
const { argumentsFrom, importCatalog } = require('./scripts/import-scryfall-catalog.cjs');
const { downloadSnapshots } = require('./scripts/download-scryfall-catalog.cjs');
const { shouldUpdatePrices, updatePrices } = require('./scripts/update-scryfall-prices.cjs');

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
