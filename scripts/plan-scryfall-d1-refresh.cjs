const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');
const { DatabaseSync } = require('node:sqlite');
const { tables } = require('./export-scryfall-d1.cjs');

const usage = 'Expected: --database <existing-catalog.sqlite> --staged <staged-catalog.sqlite> --output <new-plan.jsonl>';

function argumentsFrom(argv) {
  const options = {};
  for (let index = 0; index < argv.length; index += 2) {
    const key = argv[index];
    const value = argv[index + 1];
    if (!['--database', '--staged', '--output'].includes(key) ||
        Object.hasOwn(options, key) || !value || value.startsWith('--')) throw new Error(usage);
    options[key] = path.resolve(value);
  }
  if (!options['--database'] || !options['--staged'] || !options['--output']) throw new Error(usage);
  return { database: options['--database'], staged: options['--staged'], output: options['--output'] };
}

function validateCatalog(db) {
  for (const [table, columns] of tables) {
    const actual = db.prepare(`PRAGMA table_info(${table})`).all().map((column) => column.name);
    if (table === 'scryfall_lists' && actual.length === 0) continue;
    if (actual.length !== columns.length || actual.some((name, index) => name !== columns[index])) {
      throw new Error(`Catalog schema does not match ${table}`);
    }
  }
  const state = db.prepare('SELECT * FROM scryfall_import WHERE id = 1').get();
  if (!state?.snapshots) throw new Error('Catalog requires a verified initial import');
  if (db.prepare('PRAGMA foreign_key_check').get()) throw new Error('Catalog contains invalid foreign keys');
  const counts = db.prepare(`SELECT (SELECT COUNT(*) FROM scryfall_cards) AS cards,
    (SELECT COUNT(*) FROM scryfall_prices) AS prices`).get();
  if (!counts.cards || counts.cards !== counts.prices) throw new Error('Catalog prices do not match its printings');
  return state;
}

function stringify(value) {
  return JSON.stringify(value, (key, entry) => typeof entry === 'bigint' ? entry.toString() : entry);
}

function planRefresh(config) {
  if (!fs.statSync(config.database).isFile() || !fs.statSync(config.staged).isFile()) {
    throw new Error('Both catalog databases must be existing files');
  }
  if (fs.realpathSync(config.database) === fs.realpathSync(config.staged)) {
    throw new Error('Staged catalog must be a separate database');
  }
  const base = new DatabaseSync(config.database, { readOnly: true });
  let staged;
  let descriptor;
  let created = false;
  try {
    staged = new DatabaseSync(config.staged, { readOnly: true });
    base.exec('BEGIN');
    staged.exec('BEGIN');
    const before = validateCatalog(base);
    const after = validateCatalog(staged);
    if (before.completed_at !== after.completed_at || before.snapshots !== after.snapshots) {
      throw new Error('Catalogs do not share the same initial import');
    }
    descriptor = fs.openSync(config.output, 'wx');
    created = true;
    const digest = createHash('sha256');
    let bytes = 0;
    function write(value, hash = true) {
      const line = `${stringify(value)}\n`;
      if (hash) digest.update(line);
      const buffer = Buffer.from(line);
      for (let offset = 0; offset < buffer.length;) {
        const written = fs.writeSync(descriptor, buffer, offset, buffer.length - offset);
        if (!written) throw new Error('Could not write complete change plan');
        offset += written;
      }
      bytes += buffer.length;
    }
    write({ type: 'catalog-d1-refresh-plan', version: 1, before, after });
    const counts = {};
    for (const [table, columns] of tables) {
      counts[table] = { added: 0, updated: 0, removed: 0 };
      const query = `SELECT rowid AS catalog_rowid, ${columns.join(', ')} FROM ${table} ORDER BY rowid`;
      const oldQuery = table === 'scryfall_lists' && !base.prepare('PRAGMA table_info(scryfall_lists)').all().length
        ? `SELECT NULL AS catalog_rowid, ${columns.map((column) => `NULL AS ${column}`).join(', ')} WHERE 0`
        : query;
      const oldStatement = base.prepare(oldQuery);
      const newStatement = staged.prepare(query);
      oldStatement.setReadBigInts(true);
      newStatement.setReadBigInts(true);
      const oldRows = oldStatement.iterate();
      const newRows = newStatement.iterate();
      let oldRow = oldRows.next();
      let newRow = newRows.next();
      while (!oldRow.done || !newRow.done) {
        const oldValue = oldRow.done ? null : oldRow.value;
        const newValue = newRow.done ? null : newRow.value;
        let operation;
        if (!oldValue || (newValue && newValue.catalog_rowid < oldValue.catalog_rowid)) {
          operation = { type: 'insert', table, rowid: newValue.catalog_rowid, after: columns.map((column) => newValue[column]) };
          counts[table].added += 1;
          newRow = newRows.next();
        } else if (!newValue || oldValue.catalog_rowid < newValue.catalog_rowid) {
          operation = { type: 'delete', table, rowid: oldValue.catalog_rowid, before: columns.map((column) => oldValue[column]) };
          counts[table].removed += 1;
          oldRow = oldRows.next();
        } else {
          const oldValues = columns.map((column) => oldValue[column]);
          const newValues = columns.map((column) => newValue[column]);
          if (oldValues.some((value, index) => value !== newValues[index])) {
            operation = { type: 'update', table, rowid: oldValue.catalog_rowid, before: oldValues, after: newValues };
            counts[table].updated += 1;
          }
          oldRow = oldRows.next();
          newRow = newRows.next();
        }
        if (operation) write(operation);
      }
    }
    const sha256 = digest.digest('hex');
    write({ type: 'summary', counts, sha256 }, false);
    fs.closeSync(descriptor);
    descriptor = undefined;
    base.exec('COMMIT');
    staged.exec('COMMIT');
    return { counts, sha256, bytes };
  } catch (error) {
    if (descriptor !== undefined) fs.closeSync(descriptor);
    if (created) fs.unlinkSync(config.output);
    throw error;
  } finally {
    staged?.close();
    base.close();
  }
}

if (require.main === module) {
  try {
    console.log(`Catalog change plan created: ${JSON.stringify(planRefresh(argumentsFrom(process.argv.slice(2))))}`);
  } catch (error) {
    console.error(`Catalog change plan failed: ${error.message}`);
    process.exitCode = 1;
  }
}

module.exports = { argumentsFrom, planRefresh };
