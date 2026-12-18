const fs = require('node:fs');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');

const sources = [
  ['sets', 'https://api.scryfall.com/sets'],
  ['keyword-abilities', 'https://api.scryfall.com/catalog/keyword-abilities'],
  ['keyword-actions', 'https://api.scryfall.com/catalog/keyword-actions'],
  ['ability-words', 'https://api.scryfall.com/catalog/ability-words'],
];
const maxBytes = 5 * 1024 * 1024;

async function loadList(name, url, fetchImpl) {
  const response = await fetchImpl(url, {
    headers: { Accept: 'application/json', 'User-Agent': 'CommanderTracker/1.0 (+https://github.com/bailyschmeltzer/Commander)' },
    redirect: 'error',
    signal: AbortSignal.timeout(30000),
  });
  if (!response.ok || !response.body) throw new Error(`${name} request failed (HTTP ${response.status})`);
  const chunks = [];
  let size = 0;
  for await (const chunk of response.body) {
    size += chunk.length;
    if (size > maxBytes) throw new Error(`${name} response is too large`);
    chunks.push(chunk);
  }
  const body = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(Buffer.concat(chunks)));
  if (!Array.isArray(body.data) || !body.data.length ||
      (name === 'sets' ? body.object !== 'list' || body.has_more !== false
        : body.object !== 'catalog' || body.total_values !== body.data.length)) {
    throw new Error(`Invalid or incomplete ${name} response`);
  }
  if (name !== 'sets') {
    if (body.data.some((value) => typeof value !== 'string' || !value.trim())) {
      throw new Error(`Invalid ${name} entry`);
    }
    return body.data;
  }
  return body.data.map((set) => {
    if (!set || typeof set.code !== 'string' || !set.code.trim() ||
        typeof set.name !== 'string' || !set.name.trim() ||
        typeof set.set_type !== 'string' || typeof set.digital !== 'boolean' ||
        (set.released_at != null && typeof set.released_at !== 'string')) {
      throw new Error('Invalid set entry');
    }
    return { code: set.code, name: set.name, set_type: set.set_type, digital: set.digital,
      released_at: set.released_at ?? null };
  });
}

async function refreshCatalogLists(database, fetchImpl = fetch, now = new Date()) {
  if (!fs.statSync(database).isFile()) throw new Error('Catalog database must be an existing file');
  if (!(now instanceof Date) || !Number.isFinite(now.getTime())) throw new Error('Invalid refresh time');
  const lists = [];
  for (const [name, url] of sources) {
    if (lists.length) await new Promise((resolve) => setTimeout(resolve, 150));
    lists.push([name, JSON.stringify(await loadList(name, url, fetchImpl))]);
  }
  const db = new DatabaseSync(database);
  let transaction = false;
  try {
    db.exec('BEGIN IMMEDIATE');
    transaction = true;
    if (!db.prepare('SELECT snapshots FROM scryfall_import WHERE id = 1').get()?.snapshots) {
      throw new Error('List refresh requires a verified initial import');
    }
    db.exec(`CREATE TABLE IF NOT EXISTS scryfall_lists (
      name TEXT PRIMARY KEY NOT NULL, data TEXT NOT NULL, refreshed_at TEXT NOT NULL
    )`);
    const previous = db.prepare('SELECT refreshed_at FROM scryfall_lists').all();
    if (previous.some((row) => !Number.isFinite(Date.parse(row.refreshed_at)) || Date.parse(row.refreshed_at) > now.getTime())) {
      throw new Error('List refresh time is older than stored data');
    }
    const put = db.prepare(`INSERT INTO scryfall_lists (name, data, refreshed_at) VALUES (?, ?, ?)
      ON CONFLICT(name) DO UPDATE SET data = excluded.data, refreshed_at = excluded.refreshed_at`);
    for (const [name, data] of lists) put.run(name, data, now.toISOString());
    db.exec('COMMIT');
    transaction = false;
    return { refreshedAt: now.toISOString(), counts: Object.fromEntries(lists.map(([name, data]) => [name, JSON.parse(data).length])) };
  } catch (error) {
    if (transaction) db.exec('ROLLBACK');
    throw error;
  } finally {
    db.close();
  }
}

if (require.main === module) {
  if (process.argv.length !== 4 || process.argv[2] !== '--database' || !process.argv[3] || process.argv[3].startsWith('--')) {
    console.error('Expected: --database <existing-catalog.sqlite>');
    process.exitCode = 1;
  } else {
    refreshCatalogLists(path.resolve(process.argv[3]))
      .then((result) => console.log(`Catalog lists refreshed: ${JSON.stringify(result)}`))
      .catch((error) => { console.error(`Catalog list refresh failed: ${error.message}`); process.exitCode = 1; });
  }
}

module.exports = { refreshCatalogLists };
