const fs = require('node:fs');
const { createHash } = require('node:crypto');
const { tables } = require('./export-scryfall-d1.cjs');

const maxLineBytes = 16 * 1024 * 1024;
const columnsByTable = new Map(tables);

async function verifyPlan(file) {
  const hash = createHash('sha256');
  const counts = Object.fromEntries(tables.map(([table]) => [table, { added: 0, updated: 0, removed: 0 }]));
  const lastRow = new Map();
  let header = null;
  let summary = null;
  let lastTable = -1;
  let pending = [];
  let pendingBytes = 0;
  const decoder = new TextDecoder('utf-8', { fatal: true });

  function readLine(line) {
    if (summary) throw new Error('Unexpected data after plan summary');
    let value;
    try {
      value = JSON.parse(decoder.decode(line));
    } catch (error) {
      throw new Error('Plan contains invalid JSON or UTF-8', { cause: error });
    }
    if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('Invalid plan entry');
    if (!header) {
      if (value.type !== 'catalog-d1-refresh-plan' || value.version !== 1 ||
          !value.before || !value.after || typeof value.before.snapshots !== 'string' ||
          value.before.snapshots !== value.after.snapshots ||
          typeof value.before.completed_at !== 'string' || value.before.completed_at !== value.after.completed_at) {
        throw new Error('Invalid plan header or catalog lineage');
      }
      header = value;
    } else if (value.type === 'summary') {
      if (!/^[a-f0-9]{64}$/.test(value.sha256) || !value.counts || typeof value.counts !== 'object' ||
          Object.keys(value.counts).length !== tables.length) throw new Error('Invalid plan summary');
      for (const [table] of tables) {
        const actual = value.counts[table];
        if (!actual || Object.keys(actual).length !== 3 ||
            ['added', 'updated', 'removed'].some((key) => actual[key] !== counts[table][key])) {
          throw new Error(`Plan count mismatch for ${table}`);
        }
      }
      if (hash.digest('hex') !== value.sha256) throw new Error('Plan checksum mismatch');
      summary = value;
      return;
    } else {
      const columns = columnsByTable.get(value.table);
      const index = tables.findIndex(([table]) => table === value.table);
      if (!columns || index < lastTable || !['insert', 'update', 'delete'].includes(value.type) ||
          typeof value.rowid !== 'string' || !/^[1-9]\d{0,18}$/.test(value.rowid)) {
        throw new Error('Invalid plan operation');
      }
      const rowid = BigInt(value.rowid);
      if (rowid > 9223372036854775807n || rowid <= (lastRow.get(value.table) || 0n)) {
        throw new Error('Plan row IDs are not strictly increasing');
      }
      const validValues = (values) => Array.isArray(values) && values.length === columns.length &&
        values.every((entry) => entry === null || typeof entry === 'string');
      if ((value.type === 'insert' && (value.before !== undefined || !validValues(value.after))) ||
          (value.type === 'delete' && (!validValues(value.before) || value.after !== undefined)) ||
          (value.type === 'update' && (!validValues(value.before) || !validValues(value.after)))) {
        throw new Error('Invalid plan row values');
      }
      counts[value.table][{ insert: 'added', update: 'updated', delete: 'removed' }[value.type]] += 1;
      lastTable = index;
      lastRow.set(value.table, rowid);
    }
    hash.update(line);
    hash.update('\n');
  }

  for await (const chunk of fs.createReadStream(file)) {
    let start = 0;
    for (let index = 0; index < chunk.length; index += 1) {
      if (chunk[index] !== 10) continue;
      const part = chunk.subarray(start, index);
      pendingBytes += part.length;
      if (pendingBytes > maxLineBytes) throw new Error('Plan entry exceeds the size limit');
      pending.push(part);
      readLine(Buffer.concat(pending, pendingBytes));
      pending = [];
      pendingBytes = 0;
      start = index + 1;
    }
    const tail = chunk.subarray(start);
    pendingBytes += tail.length;
    if (pendingBytes > maxLineBytes) throw new Error('Plan entry exceeds the size limit');
    if (tail.length) pending.push(tail);
  }
  if (pendingBytes || !header || !summary) throw new Error('Plan is incomplete');
  return { sha256: summary.sha256, counts, before: header.before, after: header.after };
}

if (require.main === module) {
  if (process.argv.length !== 3) {
    console.error('Expected: node scripts/verify-scryfall-d1-plan.cjs <plan.jsonl>');
    process.exitCode = 1;
  } else {
    verifyPlan(process.argv[2])
      .then(({ sha256, counts }) => console.log(`Catalog change plan verified: ${JSON.stringify({ sha256, counts })}`))
      .catch((error) => { console.error(`Catalog change plan verification failed: ${error.message}`); process.exitCode = 1; });
  }
}

module.exports = { verifyPlan };
