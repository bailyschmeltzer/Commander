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
const { importExport } = require('./scripts/import-scryfall-export.cjs');
const { argumentsFrom: stageArguments, stageRefresh } = require('./scripts/stage-scryfall-refresh.cjs');
const { planRefresh } = require('./scripts/plan-scryfall-d1-refresh.cjs');
const { verifyPlan } = require('./scripts/verify-scryfall-d1-plan.cjs');
const { argumentsFrom: candidateArguments, prepareCandidate } = require('./scripts/prepare-scryfall-candidate.cjs');
const { checkFlickerParity } = require('./scripts/check-scryfall-search-parity.cjs');
const { refreshCatalogLists } = require('./scripts/refresh-scryfall-lists.cjs');
const { packMirror, unpackMirror } = require('./scripts/scryfall-mirror.cjs');
const { validateBucket } = require('./scripts/validate-scryfall-r2.cjs');
const { argumentsFrom: stagingArguments, createConfig: createStagingConfig } = require('./scripts/create-scryfall-staging-config.cjs');

function d1FromSQLite(sqlite) {
  return {
    prepare(sql) {
      return {
        bind(...values) {
          return {
            async all() {
              return { success: true, results: sqlite.prepare(sql).all(...values) };
            },
          };
        },
      };
    },
  };
}

test('staging config isolates databases and rate limits without adding routes or schedules', () => {
  const production = JSON.parse(fs.readFileSync(path.join(__dirname, 'wrangler.production.jsonc'), 'utf8'));
  const args = [
    '--worker', 'commander-catalog-staging',
    '--games-name', 'commander-staging-games', '--games-id', '11111111-1111-4111-8111-111111111111',
    '--catalog-name', 'commander-staging-catalog', '--catalog-id', '22222222-2222-4222-8222-222222222222',
    '--login-namespace', '500001', '--reset-namespace', '500002', '--output', 'staging.json',
  ];
  const options = stagingArguments(args);
  const config = createStagingConfig(options, production);
  assert.deepEqual(config.d1_databases.map((db) => db.database_id), [
    options['--games-id'], options['--games-id'], options['--catalog-id'],
  ]);
  assert.equal(config.workers_dev, false);
  assert.equal(Object.hasOwn(config, 'routes'), false);
  assert.equal(Object.hasOwn(config, 'triggers'), false);
  assert.deepEqual(config.ratelimits.map((limit) => limit.namespace_id), ['500001', '500002']);
  assert.throws(() => stagingArguments([...args, '--worker', 'other-staging']), /exactly once/);
  assert.throws(() => createStagingConfig({ ...options, '--games-id': production.d1_databases[0].database_id }, production), /not match production/);
  assert.throws(() => createStagingConfig({ ...options, '--catalog-id': options['--games-id'] }, production), /distinct/);
  assert.throws(() => createStagingConfig({ ...options, '--login-namespace': production.ratelimits[0].namespace_id }, production), /not match production/);
  assert.throws(() => createStagingConfig({ ...options, '--worker': production.name }, production), /distinct from production/);
});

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

test('catalog queries serve exact cards, token printings, collection lookups and rulings', async () => {
  const { catalogCardName, catalogCardRulings, catalogDeckArts, catalogDeckCard,
    catalogDeckCollection, catalogTokenCard } = await import('./scryfall-catalog-service.mjs');
  const sqlite = new DatabaseSync(':memory:');
  try {
    sqlite.exec(fs.readFileSync(path.join(__dirname, 'migrations', 'scryfall-catalog.sql'), 'utf8'));
    sqlite.exec(fs.readFileSync(path.join(__dirname, 'migrations', 'scryfall-catalog.sql'), 'utf8'));
    const insertCard = sqlite.prepare('INSERT INTO scryfall_cards VALUES (?, ?, ?, ?, ?, ?, ?, ?)');
    const insertPrice = sqlite.prepare('INSERT INTO scryfall_prices VALUES (?, ?)');
    const oracleId = '123e4567-e89b-12d3-a456-426614174000';
    const addCard = ({ id, lang, release, art, price }) => {
      const card = {
        object: 'card', id, oracle_id: oracleId, illustration_id: art, name: 'Example Card', lang,
        released_at: release, color_identity: ['W'], type_line: 'Legendary Creature',
        legalities: { commander: 'legal' }, game_changer: false,
      };
      insertCard.run(id, card.oracle_id, art, card.name, lang, 'set', id, JSON.stringify(card));
      insertPrice.run(id, JSON.stringify(price));
    };
    addCard({ id: 'en-old', lang: 'en', release: '2024-01-01', art: 'art-old', price: { usd: '1.00' } });
    addCard({ id: 'en-new', lang: 'en', release: '2025-01-01', art: 'art-new', price: { usd: '2.00' } });
    addCard({ id: 'ja-new', lang: 'ja', release: '2026-01-01', art: 'art-ja', price: { usd: null } });
    const token = { object: 'card', id: 'token', name: 'Example Card', lang: 'en',
      type_line: 'Token Creature — Example', color_identity: [], released_at: '2023-01-01' };
    insertCard.run(token.id, null, null, token.name, token.lang, 'set', token.id, JSON.stringify(token));
    sqlite.prepare('INSERT INTO scryfall_rulings VALUES (?, ?)').run(oracleId, JSON.stringify({
      object: 'ruling', oracle_id: oracleId, published_at: '2025-05-01', comment: 'Example ruling.',
    }));
    const db = d1FromSQLite(sqlite);

    const exact = await catalogDeckCard(db, 'example card');
    assert.equal(exact.card.id, 'en-new');
    assert.deepEqual(await catalogCardName(db, 'example card'), { name: 'Example Card', suggestion: '' });
    assert.equal(await catalogCardName(db, 'Missing Card'), null);
    assert.equal((await catalogTokenCard(db, 'example card')).card.id, 'token');
    assert.equal(await catalogTokenCard(db, 'Missing Card'), null);
    const plan = sqlite.prepare(`EXPLAIN QUERY PLAN SELECT data FROM scryfall_cards
      WHERE name = ? COLLATE NOCASE AND instr(lower(coalesce(json_extract(data, '$.type_line'), '')), 'token') > 0
      ORDER BY lang = 'en' DESC, json_extract(data, '$.released_at') DESC, id LIMIT 1`).all('Example Card');
    assert.ok(plan.some((row) => row.detail.includes('scryfall_cards_name')));
    const collection = await catalogDeckCollection(db, ['Example Card', 'Missing Card']);
    assert.deepEqual(collection.cards.map((card) => card.id), ['en-new']);
    assert.deepEqual(collection.missing, ['Missing Card']);
    const bulk = await catalogDeckCollection(db, [
      ...Array.from({ length: 100 }, (_, index) => `Missing ${index}`), 'Example Card',
    ]);
    assert.equal(bulk.cards[0].id, 'en-new');
    assert.equal(bulk.missing.length, 100);
    assert.deepEqual((await catalogDeckArts(db, '', oracleId)).prints.map((card) => card.id),
      ['ja-new', 'en-new', 'en-old']);
    assert.deepEqual((await catalogCardRulings(db, 'Example Card')).rulings, [
      { publishedAt: '2025-05-01', comment: 'Example ruling.' },
    ]);
    assert.equal(await catalogDeckCard(db, 'Missing Card'), null);
  } finally {
    sqlite.close();
  }
});

test('supplemental lists refresh atomically and serve only fresh complete data', async (t) => {
  const { config } = fixture(t);
  await importCatalog(config);
  const sqlite = new DatabaseSync(config.database);
  sqlite.prepare('UPDATE scryfall_import SET snapshots = ? WHERE id = 1').run('{}');
  sqlite.close();
  const time = new Date('2026-01-01T00:00:00Z');
  const sets = [
    { code: 'abc', name: 'Example', set_type: 'expansion', released_at: '2025-01-01', digital: false },
    { code: 'zzz', name: 'Future', set_type: 'expansion', released_at: '2027-01-01', digital: false },
  ];
  const fake = async (url) => {
    if (url.endsWith('/sets')) return Response.json({ object: 'list', has_more: false, data: sets });
    const data = url.endsWith('keyword-abilities') ? ['Flying', 'Flying'] :
      url.endsWith('keyword-actions') ? ['Scry'] : ['Landfall'];
    return Response.json({ object: 'catalog', total_values: data.length, data });
  };
  await refreshCatalogLists(config.database, fake, time);
  const db = new DatabaseSync(config.database);
  const { catalogDraftSets, catalogKeywordCatalog, catalogListStatus } = await import('./scryfall-catalog-service.mjs');
  try {
    const binding = d1FromSQLite(db);
    assert.deepEqual(await catalogKeywordCatalog(binding, time.getTime()), {
      keywordAbilities: ['Flying'], keywordActions: ['Scry'], abilityWords: ['Landfall'],
    });
    assert.deepEqual(await catalogDraftSets(binding, time.getTime()), [
      { code: 'abc', name: 'Example', releasedAt: '2025-01-01' },
    ]);
    assert.equal(await catalogListStatus(binding), time.toISOString());
    assert.equal(await catalogKeywordCatalog(binding, time.getTime() + 86400000), null);
    assert.equal(await catalogDraftSets(binding, time.getTime() - 1), null);
    await assert.rejects(refreshCatalogLists(config.database, async (url) =>
      url.endsWith('keyword-actions') ? Response.json({ error: 'unavailable' }, { status: 503 }) : fake(url),
    new Date(time.getTime() + 1000)), /503/);
    assert.equal(db.prepare('SELECT DISTINCT refreshed_at FROM scryfall_lists').get().refreshed_at, time.toISOString());
    db.prepare('DELETE FROM scryfall_lists WHERE name = ?').run('ability-words');
    assert.equal(await catalogKeywordCatalog(binding, time.getTime()), null);
    assert.equal(await catalogListStatus(binding), null);
    db.exec('DROP TABLE scryfall_lists');
    assert.equal(await catalogDraftSets(binding, time.getTime()), null);
  } finally {
    db.close();
  }
});

test('catalog ban list requires an import and includes unique card and face names', async () => {
  const { catalogCommanderBanList } = await import('./scryfall-catalog-service.mjs');
  const sqlite = new DatabaseSync(':memory:');
  try {
    sqlite.exec(fs.readFileSync(path.join(__dirname, 'migrations', 'scryfall-catalog.sql'), 'utf8'));
    const insert = sqlite.prepare('INSERT INTO scryfall_cards VALUES (?, ?, ?, ?, ?, ?, ?, ?)');
    const banned = { name: 'Front // Back', card_faces: [{ name: 'Front' }, { name: 'Back' }],
      legalities: { commander: 'banned' } };
    for (const id of ['one', 'two']) {
      insert.run(id, 'oracle', null, banned.name, 'en', 'set', id, JSON.stringify(banned));
    }
    const db = d1FromSQLite(sqlite);
    assert.equal(await catalogCommanderBanList(db), null);
    sqlite.prepare(`INSERT INTO scryfall_import (id, completed_at, counts, prices_refreshed_at)
      VALUES (1, '2026-01-01', '{}', '2026-01-01')`).run();
    assert.deepEqual((await catalogCommanderBanList(db)).names, ['Front // Back', 'Front', 'Back']);
    const plan = sqlite.prepare(`EXPLAIN QUERY PLAN SELECT data FROM scryfall_cards
      WHERE json_extract(data, '$.legalities.commander') = 'banned'
      ORDER BY name COLLATE NOCASE`).all();
    assert.ok(plan.some((row) => row.detail.includes('scryfall_cards_banned')));
    sqlite.exec('DELETE FROM scryfall_cards');
    assert.equal(await catalogCommanderBanList(db), null);
  } finally {
    sqlite.close();
  }
});

test('catalog flicker recommendations include child tags, colors, prices and pagination', async () => {
  const { catalogFlickerRecommendations } = await import('./scryfall-catalog-service.mjs');
  const { searchDeckRecommendations } = await import('./deck-cards-service.mjs');
  const sqlite = new DatabaseSync(':memory:');
  try {
    sqlite.exec(fs.readFileSync(path.join(__dirname, 'migrations', 'scryfall-catalog.sql'), 'utf8'));
    sqlite.prepare(`INSERT INTO scryfall_import (id, completed_at, counts, prices_refreshed_at)
      VALUES (1, ?, '{}', ?)`).run('2026-01-01', '2026-01-01');
    const tag = sqlite.prepare('INSERT INTO scryfall_tags VALUES (?, ?, ?, ?)');
    tag.run('parent', 'oracle', 'flicker', JSON.stringify({ child_ids: ['child'] }));
    tag.run('child', 'oracle', 'flicker-child', JSON.stringify({ child_ids: [] }));
    const tagging = sqlite.prepare('INSERT INTO scryfall_taggings VALUES (?, ?, ?)');
    const insert = sqlite.prepare('INSERT INTO scryfall_cards VALUES (?, ?, ?, ?, ?, ?, ?, ?)');
    const price = sqlite.prepare('INSERT INTO scryfall_prices VALUES (?, ?)');
    const add = (card) => {
      insert.run(card.id, card.oracle_id, null, card.name, card.lang, 'set', card.id, JSON.stringify(card));
      price.run(card.id, JSON.stringify({ usd: card.id.endsWith('-new') ? '3.25' : '1.50' }));
    };
    for (let index = 0; index < 177; index += 1) {
      const number = String(index).padStart(3, '0');
      const card = { object: 'card', id: `card-${number}`, oracle_id: `oracle-${number}`, name: `Card ${number}`,
        lang: 'en', released_at: '2025-01-01', games: ['paper'], color_identity: [index === 0 ? 'U' : 'W'],
        type_line: 'Creature', legalities: { commander: 'legal' }, edhrec_rank: index + 1,
        cmc: index % 5, game_changer: index === 0, rarity: index === 0 ? 'common' : 'uncommon' };
      add(card);
      if (index === 0) add({ ...card, id: 'card-000-new', released_at: '2026-01-01', rarity: 'mythic' });
      tagging.run(index === 0 ? 'parent' : 'child', card.oracle_id, '{}');
    }
    const db = d1FromSQLite(sqlite);
    const catalogSearch = (options) => catalogFlickerRecommendations(db, options);
    const noNetwork = async () => { throw new Error('Unexpected Scryfall request'); };
    const first = await searchDeckRecommendations('custom', 'wu', 1, { ability: 'blink' }, noNetwork, { catalogSearch });
    assert.equal(first.cards.length, 175);
    assert.equal(first.hasMore, true);
    assert.equal(first.cards[0].id, 'card-000-new');
    assert.equal(first.cards[0].priceUsd, '3.25');
    const lookup = sqlite.prepare('SELECT data FROM scryfall_cards WHERE id = ?');
    const remoteCards = first.cards.map((card) => JSON.parse(lookup.get(card.id).data));
    const comparison = { cases: [{ identity: 'wu', page: 1 }], pause: async () => {},
      fetchImpl: async () => Response.json({ data: remoteCards, has_more: true }) };
    assert.equal((await checkFlickerParity(sqlite, comparison))[0].cards, 175);
    await assert.rejects(checkFlickerParity(sqlite, { ...comparison,
      fetchImpl: async () => Response.json({ data: remoteCards.slice().reverse(), has_more: true }) }), /differs/);
    const second = await searchDeckRecommendations('custom', 'wu', 2, { ability: 'flicker' }, noNetwork, { catalogSearch });
    assert.deepEqual(second.cards.map((card) => card.name), ['Card 175', 'Card 176']);
    assert.equal(second.hasMore, false);
    const white = await searchDeckRecommendations('custom', 'w', 1, { ability: 'blink' }, noNetwork, { catalogSearch });
    assert.equal(white.cards[0].name, 'Card 001');
    assert.equal(white.hasMore, true);
    const withoutGameChangers = await searchDeckRecommendations('custom', 'wu', 1,
      { ability: 'blink', excludeGameChangers: '1' }, noNetwork, { catalogSearch });
    assert.equal(withoutGameChangers.cards[0].name, 'Card 001');
    const filtered = await searchDeckRecommendations('custom', 'wu', 1,
      { ability: 'blink', minManaValue: '2', maxManaValue: '3', excludeGameChangers: '1' }, noNetwork, { catalogSearch });
    assert.ok(filtered.cards.length > 0);
    assert.ok(filtered.cards.every((card) => card.manaValue >= 2 && card.manaValue <= 3 && !card.isGameChanger));
    const common = await searchDeckRecommendations('custom', 'wu', 1,
      { ability: 'blink', rarity: 'common' }, noNetwork, { catalogSearch });
    assert.deepEqual(common.cards.map((card) => card.id), ['card-000']);
    const mythic = await searchDeckRecommendations('custom', 'wu', 1,
      { ability: 'blink', rarity: 'mythic' }, noNetwork, { catalogSearch });
    assert.deepEqual(mythic.cards.map((card) => card.id), ['card-000-new']);
    const reversible = { object: 'card', id: 'reversible', oracle_id: null, name: 'Card 000 // Card 000',
      lang: 'en', released_at: '2026-01-01', games: ['paper'], color_identity: ['U'],
      type_line: 'Creature', legalities: { commander: 'legal' }, edhrec_rank: 1,
      rarity: 'rare', card_faces: [{ name: 'Card 000', oracle_id: 'oracle-000', cmc: 1 }] };
    add(reversible);
    add({ ...reversible, id: 'reversible-old', released_at: '2025-01-01' });
    const rare = await searchDeckRecommendations('custom', 'wu', 1,
      { ability: 'blink', rarity: 'rare', maxManaValue: '1' }, noNetwork, { catalogSearch });
    assert.deepEqual(rare.cards.map((card) => card.id), ['reversible']);
    let remoteCalls = 0;
    const fallback = await searchDeckRecommendations('custom', 'wu', 1, { ability: 'blink', cardType: 'creature' },
      async () => { remoteCalls += 1; return Response.json({ data: [], has_more: false }); }, { catalogSearch });
    assert.deepEqual(fallback, { cards: [], hasMore: false });
    assert.equal(remoteCalls, 1);
    sqlite.prepare('DELETE FROM scryfall_prices WHERE card_id = ?').run('card-000-new');
    await assert.rejects(searchDeckRecommendations('custom', 'wu', 1, { ability: 'blink' }, noNetwork, { catalogSearch }),
      /missing its price/);
  } finally {
    sqlite.close();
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

test('staged refresh updates a copy and leaves the original intact if a later step fails', async (t) => {
  const { config, card } = fixture(t);
  const parent = path.dirname(config.database);
  const initial = path.join(parent, 'initial-stage');
  await downloadSnapshots(initial, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': initial });
  const legacy = new DatabaseSync(config.database);
  legacy.exec('DROP TABLE scryfall_lists');
  legacy.close();
  let base = new DatabaseSync(config.database, { readOnly: true });
  const due = new Date(Date.parse(base.prepare('SELECT prices_refreshed_at FROM scryfall_import').get().prices_refreshed_at) +
    7 * 24 * 60 * 60 * 1000);
  base.close();
  const noChange = path.join(parent, 'no-change.sqlite');
  const noChangeResult = await stageRefresh({ database: config.database, snapshotDir: initial, output: noChange }, due);
  assert.equal(noChangeResult.cards, null);
  assert.equal(noChangeResult.prices, null);
  const noChangePlan = planRefresh({
    database: config.database, staged: noChange, output: path.join(parent, 'no-change.jsonl'),
  });
  assert.ok(Object.values(noChangePlan.counts).every((count) => count.added + count.updated + count.removed === 0));
  const manifestPath = path.join(initial, 'manifest.json');
  const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));
  manifest.files.find((entry) => entry.type === 'all_cards').records += 1;
  fs.writeFileSync(manifestPath, JSON.stringify(manifest));
  const mismatch = path.join(parent, 'mismatched-stage.sqlite');
  await assert.rejects(stageRefresh({ database: config.database, snapshotDir: initial, output: mismatch }, due),
    /changed without a newer timestamp/i);
  assert.equal(fs.existsSync(mismatch), false);
  const write = (file, values) => fs.writeFileSync(file, gzipSync(values.map((value) => JSON.stringify(value)).join('\n') + '\n'));
  write(config.cards, [
    { ...card, name: 'Updated', prices: { usd: '3.50', eur: null } },
    { object: 'card', id: 'card-2', name: 'Other', prices: null },
    { object: 'card', id: 'card-3', name: 'New', prices: { usd: '0.50' } },
  ]);
  const next = path.join(parent, 'next-stage');
  await downloadSnapshots(next, fakeScryfall(config, (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-02T00:00:00Z'; });
    return body;
  }));
  const output = path.join(parent, 'staged.sqlite');
  const result = await stageRefresh({ database: config.database, snapshotDir: next, output }, due);
  assert.deepEqual(result.cards, { examined: 3, added: 1, updated: 1, removed: 0 });
  assert.equal(result.prices.updated, 1);
  const planPath = path.join(parent, 'refresh-plan.jsonl');
  const plan = planRefresh({ database: config.database, staged: output, output: planPath });
  assert.equal((await verifyPlan(planPath)).sha256, plan.sha256);
  const corruptPlan = path.join(parent, 'corrupt-plan.jsonl');
  const planContents = fs.readFileSync(planPath, 'utf8');
  fs.writeFileSync(corruptPlan, planContents.replace('Updated', 'Tampered'));
  await assert.rejects(verifyPlan(corruptPlan), /checksum mismatch/);
  fs.writeFileSync(corruptPlan, planContents.slice(0, -1));
  await assert.rejects(verifyPlan(corruptPlan), /incomplete/);
  const candidate = path.join(parent, 'candidate.sqlite');
  const candidateSql = path.join(parent, 'candidate.sql');
  const listFetch = async (url) => url.endsWith('/sets')
    ? Response.json({ object: 'list', has_more: false, data: [
      { code: 'abc', name: 'Example', set_type: 'expansion', digital: false, released_at: '2025-01-01' },
    ] })
    : Response.json({ object: 'catalog', total_values: 1, data: ['Example'] });
  const prepared = await prepareCandidate({ database: config.database, snapshotDir: next,
    output: candidate, sqlOutput: candidateSql, refreshLists: true }, due, listFetch);
  assert.equal(prepared.refresh.cards.added, 1);
  assert.equal(prepared.lists.counts.sets, 1);
  const listsPlanPath = path.join(parent, 'lists-plan.jsonl');
  const listsPlan = planRefresh({ database: config.database, staged: candidate, output: listsPlanPath });
  assert.equal(listsPlan.counts.scryfall_lists.added, 4);
  assert.equal((await verifyPlan(listsPlanPath)).sha256, listsPlan.sha256);
  const verifiedCandidate = path.join(parent, 'verified-candidate.sqlite');
  await importExport({ input: candidateSql, output: verifiedCandidate, sha256: prepared.sql.sha256 });
  const candidateDb = new DatabaseSync(verifiedCandidate, { readOnly: true });
  try {
    assert.equal(candidateDb.prepare('SELECT name FROM scryfall_cards WHERE id = ?').get(card.id).name, 'Updated');
    assert.equal(candidateDb.prepare('SELECT count(*) AS count FROM scryfall_lists').get().count, 4);
  } finally {
    candidateDb.close();
  }
  await assert.rejects(prepareCandidate({ database: config.database, snapshotDir: next,
    output: path.join(parent, 'unused-candidate.sqlite'), sqlOutput: candidateSql }, due), /already exists/);
  const failedCandidate = path.join(parent, 'failed-lists.sqlite');
  const failedSql = path.join(parent, 'failed-lists.sql');
  await assert.rejects(prepareCandidate({ database: config.database, snapshotDir: next,
    output: failedCandidate, sqlOutput: failedSql, refreshLists: true }, due,
  async () => Response.json({}, { status: 503 })), /503/);
  assert.equal(fs.existsSync(failedCandidate), false);
  assert.equal(fs.existsSync(failedSql), false);
  assert.throws(() => candidateArguments(['--database', 'a', '--snapshot-dir', 'b', '--output', 'c',
    '--sql-output', 'c']), /separate/i);
  assert.deepEqual(plan.counts.scryfall_cards, { added: 1, updated: 1, removed: 0 });
  assert.deepEqual(plan.counts.scryfall_prices, { added: 1, updated: 1, removed: 0 });
  const lines = fs.readFileSync(planPath, 'utf8').trimEnd().split('\n');
  const summary = JSON.parse(lines.pop());
  assert.equal(summary.sha256, createHash('sha256').update(`${lines.join('\n')}\n`).digest('hex'));
  const changes = lines.slice(1).map((line) => JSON.parse(line));
  assert.ok(changes.some((change) => change.table === 'scryfall_cards' && change.type === 'update'
    && change.before[3] === 'Example' && change.after[3] === 'Updated'));
  assert.throws(() => planRefresh({ database: config.database, staged: output, output: planPath }), /exist/i);
  assert.throws(() => planRefresh({ database: config.database, staged: config.database,
    output: path.join(parent, 'invalid-plan.jsonl') }), /separate/i);
  const staged = new DatabaseSync(output, { readOnly: true });
  base = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.equal(staged.prepare('SELECT name FROM scryfall_cards WHERE id = ?').get(card.id).name, 'Updated');
    assert.equal(JSON.parse(staged.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get(card.id).data).usd, '3.50');
    assert.equal(base.prepare('SELECT name FROM scryfall_cards WHERE id = ?').get(card.id).name, card.name);
    assert.equal(JSON.parse(base.prepare('SELECT data FROM scryfall_prices WHERE card_id = ?').get(card.id).data).usd, '1.23');
  } finally {
    staged.close();
    base.close();
  }
  await assert.rejects(stageRefresh({ database: config.database, snapshotDir: next, output }, due), /exist/i);
  assert.ok(fs.existsSync(output));

  write(config.rulings, [{ object: 'ruling', oracle_id: 'oracle-1', comment: 'Changed.' }]);
  const removal = path.join(parent, 'removal-stage');
  await downloadSnapshots(removal, fakeScryfall(config, (body) => {
    body.data.forEach((entry) => { entry.updated_at = '2026-01-03T00:00:00Z'; });
    return body;
  }));
  const failed = path.join(parent, 'failed-stage.sqlite');
  let approval;
  await assert.rejects(stageRefresh({ database: config.database, snapshotDir: removal, output: failed }, due), (error) => {
    assert.match(error.message, /removals require review/i);
    approval = error.removalDigest;
    return true;
  });
  assert.equal(fs.existsSync(failed), false);
  const approved = await stageRefresh({
    database: config.database, snapshotDir: removal, output: failed, auxiliaryApproval: approval,
  }, due);
  assert.equal(approved.auxiliary.rulings.removed, 1);
  const approvedPlan = planRefresh({ database: config.database, staged: failed, output: path.join(parent, 'approved.jsonl') });
  assert.equal(approvedPlan.counts.scryfall_rulings.removed, 1);
  assert.equal(approvedPlan.counts.scryfall_rulings.added, 1);
  base = new DatabaseSync(config.database, { readOnly: true });
  try {
    assert.equal(base.prepare('SELECT name FROM scryfall_cards WHERE id = ?').get(card.id).name, card.name);
    assert.equal(base.prepare('SELECT count(*) AS count FROM scryfall_rulings').get().count, 1);
  } finally {
    base.close();
  }
  assert.throws(() => stageArguments(['--database', 'a', '--snapshot-dir', 'b', '--output', 'c', '--cards-approval', 'bad']), /expected/i);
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

test('R2 candidate guard refuses pending objects, incomplete listings, and excess storage', (t) => {
  const { config } = fixture(t);
  const files = [config.cards, config['art-tags'], config['oracle-tags'], config.rulings];
  assert.ok(validateBucket({ Contents: [{ Key: 'scryfall/active/mirror.gz', Size: 100 }] }, files).candidateBytes > 0);
  assert.throws(() => validateBucket({ Contents: [{ Key: 'scryfall/pending/mirror.gz', Size: 10 }] }, files), /pending/);
  assert.throws(() => validateBucket({ IsTruncated: true }, files), /incomplete/);
  assert.throws(() => validateBucket({ Contents: [{ Key: 'other', Size: 9_000_000_000 }] }, files), /storage guard/);
  assert.throws(() => validateBucket({ Contents: [{ Key: 'other', Size: -1 }] }, files), /invalid/i);
});

test('catalog mirror round trips and rejects tampering or existing outputs', async (t) => {
  const { config } = fixture(t);
  const parent = path.dirname(config.database);
  const snapshots = path.join(parent, 'mirror-snapshots');
  await downloadSnapshots(snapshots, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': snapshots });
  const archive = path.join(parent, 'mirror.gz');
  const manifest = path.join(parent, 'mirror.json');
  const restored = path.join(parent, 'mirror.sqlite');
  const result = await packMirror({ database: config.database, archive, manifest });
  assert.equal(result.cards, 2);
  await unpackMirror({ database: restored, archive, manifest });
  assert.equal(createHash('sha256').update(fs.readFileSync(restored)).digest('hex'), result.databaseSha256);
  await assert.rejects(packMirror({ database: config.database, archive, manifest }), /exist/i);
  await assert.rejects(unpackMirror({ database: restored, archive, manifest }), /exist/i);
  const altered = path.join(parent, 'altered-mirror.gz');
  const bytes = fs.readFileSync(archive);
  bytes[10] ^= 1;
  fs.writeFileSync(altered, bytes);
  const invalid = path.join(parent, 'invalid-mirror.sqlite');
  await assert.rejects(unpackMirror({ database: invalid, archive: altered, manifest }));
  assert.equal(fs.existsSync(invalid), false);
  const badManifest = path.join(parent, 'bad-mirror.json');
  fs.writeFileSync(badManifest, JSON.stringify({ ...result, cards: 3 }));
  await assert.rejects(unpackMirror({ database: invalid, archive, manifest: badManifest }), /card count/);
  assert.equal(fs.existsSync(invalid), false);
});

test('D1 SQL export preserves catalog data and splits oversized statements', async (t) => {
  const { config, ruling } = fixture(t);
  const parent = path.dirname(config.database);
  const snapshots = path.join(parent, 'snapshots');
  await downloadSnapshots(snapshots, fakeScryfall(config));
  await importCatalog({ database: config.database, 'snapshot-dir': snapshots });
  const source = new DatabaseSync(config.database);
  try {
    source.prepare('UPDATE scryfall_cards SET name = ? WHERE id = ?').run("O'Brien\nCard", 'card-1');
    const large = { object: 'tag', description: "O'Brien 世界🎴\n".repeat(9000) };
    source.prepare('UPDATE scryfall_tags SET data = ? WHERE id = ?').run(JSON.stringify(large), 'art-tag');
    source.prepare('INSERT INTO scryfall_rulings VALUES (?, ?)').run(ruling.oracle_id, JSON.stringify(ruling));
    source.prepare('INSERT INTO scryfall_lists VALUES (?, ?, ?)').run('sets', '[{"name":"Example"}]', '2026-01-01');
  } finally {
    source.close();
  }
  const output = path.join(parent, 'catalog.sql');
  const result = exportCatalog({ database: config.database, output });
  assert.equal(result.counts.scryfall_cards, 2);
  assert.equal(result.counts.scryfall_rulings, 2);
  const sql = fs.readFileSync(output, 'utf8');
  assert.equal(result.sha256, createHash('sha256').update(sql).digest('hex'));
  assert.match(sql, /UPDATE scryfall_tags SET data = data \|\|/);
  assert.ok(sql.includes('),\n('), 'Multiple rows should share a bounded SQL statement');
  const restored = path.join(parent, 'restored.sqlite');
  await importExport({ input: output, output: restored, sha256: result.sha256 });
  const exported = new DatabaseSync(restored);
  const original = new DatabaseSync(config.database, { readOnly: true });
  try {
    exported.exec('PRAGMA foreign_keys = ON');
    for (const table of ['scryfall_cards', 'scryfall_prices', 'scryfall_tags', 'scryfall_taggings', 'scryfall_rulings', 'scryfall_lists', 'scryfall_import']) {
      assert.deepEqual(exported.prepare(`SELECT * FROM ${table} ORDER BY rowid`).all(),
        original.prepare(`SELECT * FROM ${table} ORDER BY rowid`).all());
    }
  } finally {
    exported.close();
    original.close();
  }
  const invalid = path.join(parent, 'invalid.sqlite');
  await assert.rejects(importExport({ input: output, output: invalid, sha256: '0'.repeat(64) }), /checksum mismatch/);
  assert.equal(fs.existsSync(invalid), false);
  const altered = path.join(parent, 'altered.sql');
  fs.writeFileSync(altered, `${sql}\nDELETE FROM scryfall_cards;\n`);
  const alteredHash = createHash('sha256').update(fs.readFileSync(altered)).digest('hex');
  await assert.rejects(importExport({ input: altered, output: invalid, sha256: alteredHash }), /unsupported/);
  assert.equal(fs.existsSync(invalid), false);
  await assert.rejects(importExport({ input: output, output: restored, sha256: result.sha256 }), /exist/i);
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
