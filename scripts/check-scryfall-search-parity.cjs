const fs = require('node:fs');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');

async function checkFlickerParity(sqlite, { fetchImpl = fetch, cases = [
  { identity: 'wubrg', page: 1 }, { identity: 'wubrg', page: 2 },
  { identity: 'w', page: 1 }, { identity: 'wu', page: 1 }, { identity: 'c', page: 1 },
  { identity: 'wubrg', page: 1, filters: { maxManaValue: '2' } },
  { identity: 'wubrg', page: 1, filters: { minManaValue: '4' } },
  { identity: 'wubrg', page: 1, filters: { excludeGameChangers: '1' } },
  { identity: 'wu', page: 1, filters: { minManaValue: '2', maxManaValue: '3', excludeGameChangers: '1' } },
  { identity: 'wubrg', page: 1, filters: { rarity: 'common' } },
  { identity: 'wubrg', page: 1, filters: { rarity: 'uncommon' } },
  { identity: 'wubrg', page: 1, filters: { rarity: 'rare' } },
  { identity: 'wubrg', page: 1, filters: { rarity: 'mythic' } },
  { identity: 'wubrg', page: 1, filters: { rarity: 'special' } },
  { identity: 'wubrg', page: 1, filters: { rarity: 'bonus' } },
  { identity: 'wu', page: 1, filters: { rarity: 'rare', maxManaValue: '3' } },
  { identity: 'wu', page: 1, filters: { rarity: 'rare', minManaValue: '2' } },
  { identity: 'w', page: 1, filters: { rarity: 'common', excludeGameChangers: '1' } },
], pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms)) } = {}) {
  const { catalogFlickerRecommendations } = await import('../scryfall-catalog-service.mjs');
  const { searchDeckRecommendations } = await import('../deck-cards-service.mjs');
  const db = { prepare(sql) { return { bind(...values) { return {
    async all() { return { success: true, results: sqlite.prepare(sql).all(...values) }; },
  }; } }; } };
  const reports = [];
  for (const { identity, page, filters = {} } of cases) {
    const start = performance.now();
    const local = await searchDeckRecommendations('custom', identity, page, { ability: 'blink', ...filters },
      async () => { throw new Error('Catalog did not support the parity test'); },
      { catalogSearch: (options) => catalogFlickerRecommendations(db, options) });
    const elapsedMs = Math.round(performance.now() - start);
    const remote = await searchDeckRecommendations('custom', identity, page, { ability: 'blink', ...filters }, fetchImpl);
    const mismatch = local.cards.findIndex((card, index) =>
      (card.oracleId || card.name) !== (remote.cards[index]?.oracleId || remote.cards[index]?.name));
    if (local.cards.length !== remote.cards.length || local.hasMore !== remote.hasMore || mismatch !== -1) {
      throw new Error(`Flicker search differs from Scryfall for ${identity}, page ${page}, filters ${JSON.stringify(filters)}`);
    }
    reports.push({
      identity, page, filters, cards: local.cards.length, hasMore: local.hasMore, elapsedMs,
      differentPrintings: local.cards.filter((card, index) => card.id !== remote.cards[index].id).length,
    });
    await pause(150);
  }
  return reports;
}

if (require.main === module) {
  if (process.argv.length !== 4 || process.argv[2] !== '--database' || !process.argv[3] || process.argv[3].startsWith('--')) {
    console.error('Expected: --database <existing-catalog.sqlite>');
    process.exitCode = 1;
  } else {
    Promise.resolve().then(async () => {
      const database = path.resolve(process.argv[3]);
      if (!fs.statSync(database).isFile()) throw new Error('Catalog database must be an existing file');
      const db = new DatabaseSync(database, { readOnly: true });
      try { return await checkFlickerParity(db); } finally { db.close(); }
    }).then((reports) => console.log(`Flicker search parity: ${JSON.stringify(reports)}`))
      .catch((error) => { console.error(`Flicker search parity failed: ${error.message}`); process.exitCode = 1; });
  }
}

module.exports = { checkFlickerParity };
