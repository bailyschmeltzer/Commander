const fs = require('node:fs');
const { isDeepStrictEqual } = require('node:util');
const { DatabaseSync } = require('node:sqlite');
const { tagRow, taggingRow, rulingRow, records, verifiedSnapshot } = require('./import-scryfall-catalog.cjs');
const { argumentsFrom, canonical, createRemovalQueue, validateApproval, verifyRemovals } = require('./scryfall-removal-review.cjs');

const types = ['art_tags', 'oracle_tags', 'rulings'];

function snapshotTime(entry, type) {
  if (!entry || entry.type !== type || !Number.isFinite(Date.parse(entry.updatedAt)) ||
      !/^[a-f0-9]{64}$/.test(entry.sha256) || !Number.isSafeInteger(entry.records) ||
      !Number.isSafeInteger(entry.bytes)) throw new Error(`Invalid ${type} snapshot provenance`);
  return Date.parse(entry.updatedAt);
}

async function updateAuxiliary(config, now = new Date()) {
  if (!fs.statSync(config.database).isFile()) throw new Error('Catalog database must be an existing file');
  if (!(now instanceof Date) || !Number.isFinite(now.getTime())) throw new Error('Invalid refresh time');
  validateApproval(config);
  const snapshot = await verifiedSnapshot(config.snapshotDir);
  const sources = Object.fromEntries(types.map((type) => [type, snapshot.manifest.files.find((entry) => entry.type === type)]));
  const db = new DatabaseSync(config.database);
  let transactionOpen = false;
  try {
    db.exec('PRAGMA foreign_keys = ON');
    db.exec('BEGIN IMMEDIATE');
    transactionOpen = true;
    const columns = db.prepare('PRAGMA table_info(scryfall_import)').all().map((column) => column.name);
    if (!columns.includes('auxiliary_refreshed_at')) db.exec('ALTER TABLE scryfall_import ADD COLUMN auxiliary_refreshed_at TEXT');
    if (!columns.includes('auxiliary_snapshots')) db.exec('ALTER TABLE scryfall_import ADD COLUMN auxiliary_snapshots TEXT');
    const state = db.prepare('SELECT * FROM scryfall_import WHERE id = 1').get();
    if (!state || !state.snapshots) throw new Error('Auxiliary updates require a verified initial import');
    const initial = JSON.parse(state.snapshots);
    const previous = state.auxiliary_snapshots ? JSON.parse(state.auxiliary_snapshots) :
      Object.fromEntries(types.map((type) => [type, initial.files?.find((entry) => entry.type === type)]));
    const changed = {};
    for (const type of types) {
      const source = sources[type];
      const old = previous[type];
      const currentTime = snapshotTime(source, type);
      const previousTime = snapshotTime(old, type);
      if (currentTime < previousTime) throw new Error(`${type} snapshot is older than the previous snapshot`);
      changed[type] = source.sha256 !== old.sha256 || source.bytes !== old.bytes || source.records !== old.records;
      if (currentTime === previousTime && changed[type]) throw new Error(`${type} snapshot changed without a newer timestamp`);
    }

    db.exec(`CREATE TEMP TABLE auxiliary_seen_tags (id TEXT PRIMARY KEY NOT NULL);
      CREATE TEMP TABLE auxiliary_incoming_rulings (
        oracle_id TEXT NOT NULL, normalized TEXT NOT NULL, data TEXT NOT NULL, remaining INTEGER NOT NULL,
        PRIMARY KEY (oracle_id, normalized)
      ) WITHOUT ROWID`);
    const enqueue = createRemovalQueue(db);
    const seenTag = db.prepare('INSERT INTO auxiliary_seen_tags VALUES (?)');
    const findTag = db.prepare('SELECT rowid AS row_id, type, slug, data FROM scryfall_tags WHERE id = ?');
    const insertTag = db.prepare('INSERT INTO scryfall_tags VALUES (?, ?, ?, ?)');
    const updateTag = db.prepare('UPDATE scryfall_tags SET slug = ?, data = ? WHERE id = ?');
    const existingTaggings = db.prepare('SELECT rowid AS row_id, target_id, data FROM scryfall_taggings WHERE tag_id = ?');
    const insertTagging = db.prepare('INSERT INTO scryfall_taggings VALUES (?, ?, ?)');
    const updateTagging = db.prepare('UPDATE scryfall_taggings SET data = ? WHERE rowid = ?');
    const result = {
      tags: { examined: 0, added: 0, updated: 0, removed: 0 },
      taggings: { added: 0, updated: 0, removed: 0 },
      rulings: { examined: 0, added: 0, removed: 0 },
    };

    for (const [sourceType, file, tagType, target] of [
      ['art_tags', snapshot.files['art-tags'], 'illustration', 'illustration_id'],
      ['oracle_tags', snapshot.files['oracle-tags'], 'oracle', 'oracle_id'],
    ]) {
      if (!changed[sourceType]) continue;
      let examined = 0;
      for await (const tag of records(file, sources[sourceType])) {
        const row = tagRow(tag, tagType);
        const id = row[0];
        seenTag.run(id);
        const existing = findTag.get(id);
        if (existing && existing.type !== tagType) throw new Error(`Tag ${id} changed type`);
        if (!existing) {
          insertTag.run(...row);
          result.tags.added += 1;
        } else if (existing.slug !== row[2] ||
            (existing.data !== row[3] && !isDeepStrictEqual(JSON.parse(existing.data), JSON.parse(row[3])))) {
          updateTag.run(row[2], row[3], id);
          result.tags.updated += 1;
        }

        const groups = new Map();
        const groupFor = (targetId) => {
          if (!groups.has(targetId)) groups.set(targetId, { old: [], incoming: [] });
          return groups.get(targetId);
        };
        for (const old of existingTaggings.all(id)) {
          groupFor(old.target_id).old.push({ ...old, normalized: canonical(JSON.parse(old.data)) });
        }
        for (const tagging of tag.taggings) {
          const entry = taggingRow(id, tagging, tagType, target);
          groupFor(entry[1]).incoming.push({ data: entry[2], normalized: canonical(JSON.parse(entry[2])) });
        }
        for (const [targetId, group] of groups) {
          const remaining = [];
          for (const incoming of group.incoming) {
            const index = group.old.findIndex((old) => old.normalized === incoming.normalized);
            if (index >= 0) group.old.splice(index, 1);
            else remaining.push(incoming);
          }
          while (remaining.length && group.old.length) {
            const incoming = remaining.pop();
            const old = group.old.pop();
            updateTagging.run(incoming.data, old.row_id);
            result.taggings.updated += 1;
          }
          for (const incoming of remaining) {
            insertTagging.run(id, targetId, incoming.data);
            result.taggings.added += 1;
          }
          for (const old of group.old) {
            enqueue('tagging', old.row_id, { tag_id: id, target_id: targetId, data: JSON.parse(old.data) });
            result.taggings.removed += 1;
          }
        }
        examined += 1;
      }
      if (examined !== sources[sourceType].records) throw new Error(`${sourceType} snapshot record count mismatch`);
      result.tags.examined += examined;
      const missingTags = db.prepare(`SELECT t.rowid AS row_id, t.id, t.type, t.slug, t.data FROM scryfall_tags t
        WHERE t.type = ? AND NOT EXISTS (SELECT 1 FROM auxiliary_seen_tags s WHERE s.id = t.id)`).all(tagType);
      for (const tag of missingTags) {
        enqueue('tag', tag.row_id, { id: tag.id, type: tag.type, slug: tag.slug, data: JSON.parse(tag.data) });
        result.tags.removed += 1;
        for (const old of existingTaggings.all(tag.id)) {
          enqueue('tagging', old.row_id, { tag_id: tag.id, target_id: old.target_id, data: JSON.parse(old.data) });
          result.taggings.removed += 1;
        }
      }
    }

    if (changed.rulings) {
      const incoming = db.prepare(`INSERT INTO auxiliary_incoming_rulings VALUES (?, ?, ?, 1)
        ON CONFLICT (oracle_id, normalized) DO UPDATE SET remaining = remaining + 1`);
      let examined = 0;
      for await (const ruling of records(snapshot.files.rulings, sources.rulings)) {
        const row = rulingRow(ruling);
        incoming.run(row[0], canonical(ruling), row[1]);
        examined += 1;
      }
      if (examined !== sources.rulings.records) throw new Error('rulings snapshot record count mismatch');
      result.rulings.examined = examined;
      const match = db.prepare(`UPDATE auxiliary_incoming_rulings SET remaining = remaining - 1
        WHERE oracle_id = ? AND normalized = ? AND remaining > 0`);
      for (const old of db.prepare('SELECT rowid AS row_id, oracle_id, data FROM scryfall_rulings').iterate()) {
        const data = JSON.parse(old.data);
        if (!match.run(old.oracle_id, canonical(data)).changes) {
          enqueue('ruling', old.row_id, { oracle_id: old.oracle_id, data });
          result.rulings.removed += 1;
        }
      }
      const insert = db.prepare('INSERT INTO scryfall_rulings VALUES (?, ?)');
      for (const row of db.prepare('SELECT oracle_id, data, remaining FROM auxiliary_incoming_rulings WHERE remaining > 0').iterate()) {
        for (let i = 0; i < row.remaining; i += 1) insert.run(row.oracle_id, row.data);
        result.rulings.added += row.remaining;
      }
    }

    verifyRemovals(db, config);
    if (result.tags.removed + result.taggings.removed + result.rulings.removed) {
      const deletes = {
        tagging: db.prepare('DELETE FROM scryfall_taggings WHERE rowid = ?'),
        ruling: db.prepare('DELETE FROM scryfall_rulings WHERE rowid = ?'),
        tag: db.prepare('DELETE FROM scryfall_tags WHERE rowid = ?'),
      };
      for (const kind of ['tagging', 'ruling', 'tag']) {
        for (const row of db.prepare('SELECT identifier FROM catalog_removals WHERE kind = ?').iterate(kind)) {
          deletes[kind].run(row.identifier);
        }
      }
    }
    if (!state.auxiliary_snapshots || !isDeepStrictEqual(previous, sources)) {
      db.prepare('UPDATE scryfall_import SET auxiliary_refreshed_at = ?, auxiliary_snapshots = ? WHERE id = 1')
        .run(now.toISOString(), JSON.stringify(sources));
    }
    db.exec('COMMIT');
    transactionOpen = false;
    return result;
  } catch (error) {
    if (transactionOpen) db.exec('ROLLBACK');
    throw error;
  } finally {
    db.close();
  }
}

if (require.main === module) {
  Promise.resolve().then(() => updateAuxiliary(argumentsFrom(process.argv.slice(2))))
    .then((result) => console.log(`Tag and ruling refresh completed: ${JSON.stringify(result)}`))
    .catch((error) => { console.error(`Tag and ruling refresh failed: ${error.message}`); process.exitCode = 1; });
}

module.exports = { argumentsFrom, updateAuxiliary };
