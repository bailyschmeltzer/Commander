const fs = require('node:fs');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');
const { createHash } = require('node:crypto');

const schema = path.join(__dirname, '..', 'migrations', 'scryfall-catalog.sql');
const tables = [
  ['scryfall_cards', ['id', 'oracle_id', 'illustration_id', 'name', 'lang', 'set_code', 'collector_number', 'data']],
  ['scryfall_prices', ['card_id', 'data']],
  ['scryfall_tags', ['id', 'type', 'slug', 'data']],
  ['scryfall_taggings', ['tag_id', 'target_id', 'data']],
  ['scryfall_rulings', ['oracle_id', 'data']],
  ['scryfall_lists', ['name', 'data', 'refreshed_at']],
  ['scryfall_import', ['id', 'completed_at', 'counts', 'snapshots', 'prices_refreshed_at', 'prices_snapshot',
    'cards_refreshed_at', 'cards_snapshot', 'auxiliary_refreshed_at', 'auxiliary_snapshots']],
];
const maxStatementBytes = 100000;
const maxFileBytes = 5 * 1024 * 1024 * 1024;
const maxRowBytes = 2000000;
const chunkBytes = 48000;

function literal(value) {
  if (value === null) return 'NULL';
  if (typeof value === 'string') {
    if (value.includes('\0')) throw new Error('D1 SQL export cannot represent text containing a NUL character');
    return `'${value.replace(/'/g, "''")}'`;
  }
  if (typeof value === 'number' && Number.isSafeInteger(value)) return String(value);
  if (typeof value === 'bigint') return value.toString();
  throw new Error('Catalog contains an unsupported SQL value');
}

function* chunks(value) {
  let chunk = '';
  let bytes = 0;
  for (const character of value) {
    const size = Buffer.byteLength(character) + (character === "'" ? 1 : 0);
    if (bytes + size > chunkBytes) {
      yield chunk;
      chunk = '';
      bytes = 0;
    }
    chunk += character;
    bytes += size;
  }
  if (chunk) yield chunk;
}

function exportCatalog(config) {
  if (!fs.statSync(config.database).isFile()) throw new Error('Catalog database must be an existing file');
  const db = new DatabaseSync(config.database, { readOnly: true });
  let descriptor;
  let created = false;
  try {
    db.exec('BEGIN');
    for (const [table, columns] of tables) {
      const actual = db.prepare(`PRAGMA table_info(${table})`).all().map((column) => column.name);
      if (actual.length !== columns.length || actual.some((name, index) => name !== columns[index])) {
        throw new Error(`Catalog schema does not match the current ${table} schema`);
      }
    }
    if (!db.prepare('SELECT id FROM scryfall_import WHERE id = 1').get()) {
      throw new Error('Catalog has no completed initial import');
    }
    if (db.prepare('PRAGMA foreign_key_check').get()) throw new Error('Catalog contains invalid foreign keys');
    const counts = db.prepare(`SELECT
      (SELECT count(*) FROM scryfall_cards) AS cards,
      (SELECT count(*) FROM scryfall_prices) AS prices`).get();
    if (!counts.cards || counts.cards !== counts.prices) throw new Error('Catalog prices do not match its printings');

    descriptor = fs.openSync(config.output, 'wx');
    created = true;
    let bytes = 0;
    const digest = createHash('sha256');
    let bufferedBytes = 0;
    let buffer = [];
    function flush() {
      if (!bufferedBytes) return;
      const data = Buffer.from(buffer.join(''));
      for (let offset = 0; offset < data.length;) {
        const written = fs.writeSync(descriptor, data, offset, data.length - offset);
        if (!written) throw new Error('Could not write the complete SQL export');
        offset += written;
      }
      buffer = [];
      bufferedBytes = 0;
    }
    function append(text, statement = true) {
      const size = Buffer.byteLength(text);
      if (statement && size > maxStatementBytes) throw new Error('Catalog row exceeds D1 SQL statement limit');
      if (bytes + size > maxFileBytes) throw new Error('SQL export exceeds the D1 import file size limit');
      bytes += size;
      digest.update(text);
      bufferedBytes += size;
      buffer.push(text);
      if (bufferedBytes >= 1024 * 1024) flush();
    }
    append(`${fs.readFileSync(schema, 'utf8')}\n`, false);
    const exported = {};
    for (const [table, columns] of tables) {
      exported[table] = 0;
      const prefix = `INSERT INTO ${table} (rowid, ${columns.join(', ')}) VALUES `;
      let batch = prefix;
      let batchBytes = Buffer.byteLength(prefix);
      let batchRows = 0;
      function flushRows() {
        if (batchRows) append(`${batch};\n`);
        batch = prefix;
        batchBytes = Buffer.byteLength(prefix);
        batchRows = 0;
      }
      const select = db.prepare(`SELECT rowid AS export_rowid, ${columns.join(', ')} FROM ${table} ORDER BY rowid`);
      select.setReadBigInts(true);
      for (const row of select.iterate()) {
        const rowBytes = columns.reduce((total, column) => total +
          (typeof row[column] === 'string' ? Buffer.byteLength(row[column]) : row[column] === null ? 0 : 8),
        9 * (columns.length + 1));
        if (rowBytes > maxRowBytes) throw new Error(`${table} row may exceed the D1 row size limit`);
        const rowid = literal(row.export_rowid);
        const values = columns.map((column) => literal(row[column]));
        const tuple = () => `(${rowid}, ${values.join(', ')})`;
        const deferred = [];
        let rowValues = tuple();
        while (Buffer.byteLength(prefix) + Buffer.byteLength(rowValues) + 2 > maxStatementBytes) {
          let longest = -1;
          for (let i = 0; i < columns.length; i += 1) {
            if (!['id', 'card_id', 'tag_id'].includes(columns[i]) &&
                typeof row[columns[i]] === 'string' && values[i] !== "''" &&
                (longest < 0 || Buffer.byteLength(values[i]) > Buffer.byteLength(values[longest]))) longest = i;
          }
          if (longest < 0) throw new Error(`Cannot export ${table} row within the D1 statement limit`);
          deferred.push(longest);
          values[longest] = "''";
          rowValues = tuple();
        }
        const rowBytesWithDelimiter = Buffer.byteLength(rowValues) + (batchRows ? 2 : 0);
        if (batchBytes + rowBytesWithDelimiter + 2 > maxStatementBytes) flushRows();
        if (batchRows) {
          batch += ',\n';
          batchBytes += 2;
        }
        batch += rowValues;
        batchBytes += Buffer.byteLength(rowValues);
        batchRows += 1;
        if (deferred.length) flushRows();
        for (const index of deferred) {
          for (const chunk of chunks(row[columns[index]])) {
            append(`UPDATE ${table} SET ${columns[index]} = ${columns[index]} || ${literal(chunk)} WHERE rowid = ${rowid};\n`);
          }
        }
        exported[table] += 1;
      }
      flushRows();
    }
    flush();
    fs.closeSync(descriptor);
    descriptor = undefined;
    db.exec('COMMIT');
    return { bytes, counts: exported, sha256: digest.digest('hex') };
  } catch (error) {
    if (descriptor !== undefined) fs.closeSync(descriptor);
    if (created) fs.unlinkSync(config.output);
    throw error;
  } finally {
    db.close();
  }
}

if (require.main === module) {
  const args = process.argv.slice(2);
  if (args.length !== 4 || args[0] !== '--database' || args[2] !== '--output' ||
      !args[1] || !args[3] || args[1].startsWith('--') || args[3].startsWith('--')) {
    console.error('Expected: --database <existing-catalog.sqlite> --output <new-file.sql>');
    process.exitCode = 1;
  } else {
    try {
      const result = exportCatalog({ database: path.resolve(args[1]), output: path.resolve(args[3]) });
      console.log(`D1 SQL export completed: ${JSON.stringify(result)}`);
    } catch (error) {
      console.error(`D1 SQL export failed: ${error.message}`);
      process.exitCode = 1;
    }
  }
}

module.exports = { exportCatalog, tables };
