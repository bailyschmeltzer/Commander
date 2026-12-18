const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');
const { DatabaseSync } = require('node:sqlite');
const { tables } = require('./export-scryfall-d1.cjs');

const tableNames = tables.map(([name]) => name).join('|');
const allowed = [
  new RegExp(`^CREATE TABLE IF NOT EXISTS (?:${tableNames})\\s*\\(`, 'i'),
  new RegExp(`^CREATE INDEX IF NOT EXISTS scryfall_[a-z_]+ ON (?:${tableNames})\\s*\\(`, 'i'),
  new RegExp(`^INSERT INTO (?:${tableNames})\\s*\\(rowid, `, 'i'),
  new RegExp(`^UPDATE (?:${tableNames}) SET [a-z_]+ = [a-z_]+ \\|\\| `, 'i'),
];
const maxStatementBytes = 100000;

async function importExport({ input, output, sha256 }) {
  if (!/^[a-f0-9]{64}$/.test(sha256 || '')) throw new Error('A valid expected SHA-256 digest is required');
  if (!fs.statSync(input).isFile()) throw new Error('SQL export must be an existing file');
  const descriptor = fs.openSync(output, 'wx');
  fs.closeSync(descriptor);
  let db;
  let complete = false;
  try {
    db = new DatabaseSync(output);
    db.exec('PRAGMA foreign_keys = ON');
    db.exec('BEGIN');
    const hash = createHash('sha256');
    const decoder = new TextDecoder('utf-8', { fatal: true });
    let buffer = '';
    let position = 0;
    let quoted = false;
    let statements = 0;

    function consume() {
      for (; position < buffer.length; position += 1) {
        const character = buffer[position];
        if (character === "'") {
          if (quoted) {
            if (position + 1 === buffer.length) break;
            if (buffer[position + 1] === "'") {
              position += 1;
            } else {
              quoted = false;
            }
          } else {
            quoted = true;
          }
        } else if (character === ';' && !quoted) {
          const statement = buffer.slice(0, position + 1).trim();
          if (Buffer.byteLength(statement) > maxStatementBytes ||
              !allowed.some((pattern) => pattern.test(statement))) {
            throw new Error('SQL export contains an unsupported or oversized statement');
          }
          db.exec(statement);
          statements += 1;
          buffer = buffer.slice(position + 1);
          position = -1;
        }
      }
      if (Buffer.byteLength(buffer) > maxStatementBytes) throw new Error('SQL export contains an oversized statement');
    }

    for await (const chunk of fs.createReadStream(input)) {
      hash.update(chunk);
      buffer += decoder.decode(chunk, { stream: true });
      consume();
    }
    buffer += `${decoder.decode()}\n`;
    consume();
    if (quoted || buffer.trim()) throw new Error('SQL export is incomplete');
    if (hash.digest('hex') !== sha256) throw new Error('SQL export checksum mismatch');
    const state = db.prepare('SELECT snapshots FROM scryfall_import WHERE id = 1').get();
    if (!state?.snapshots) throw new Error('SQL export has no verified catalog provenance');
    if (db.prepare('PRAGMA foreign_key_check').get()) throw new Error('SQL export contains invalid foreign keys');
    const counts = db.prepare(`SELECT (SELECT count(*) FROM scryfall_cards) AS cards,
      (SELECT count(*) FROM scryfall_prices) AS prices`).get();
    if (!counts.cards || counts.cards !== counts.prices) throw new Error('SQL export has mismatched cards and prices');
    db.exec('COMMIT');
    complete = true;
    return { statements, cards: counts.cards, sha256 };
  } finally {
    if (db) db.close();
    if (!complete) fs.unlinkSync(output);
  }
}

if (require.main === module) {
  const args = process.argv.slice(2);
  if (args.length !== 6 || args[0] !== '--input' || args[2] !== '--output' || args[4] !== '--sha256' ||
      !args[1] || !args[3] || !args[5] || args.some((value, index) => index % 2 === 1 && value.startsWith('--'))) {
    console.error('Expected: --input <catalog.sql> --output <new-catalog.sqlite> --sha256 <digest>');
    process.exitCode = 1;
  } else {
    importExport({ input: path.resolve(args[1]), output: path.resolve(args[3]), sha256: args[5] })
      .then((result) => console.log(`Catalog export restored locally: ${JSON.stringify(result)}`))
      .catch((error) => { console.error(`Catalog export restore failed: ${error.message}`); process.exitCode = 1; });
  }
}

module.exports = { importExport };
