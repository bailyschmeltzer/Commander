const fs = require('node:fs');

function readQueryResults(path) {
  const response = JSON.parse(fs.readFileSync(path, 'utf8'));
  if (!Array.isArray(response) || response.length !== 1 || response[0].success !== true ||
      !Array.isArray(response[0].results)) {
    throw new Error('Production schema query did not return valid results.');
  }
  return response[0].results;
}

function quoteIdentifier(value) {
  return `"${value.replace(/"/g, '""')}"`;
}

try {
  const [schemaPath, backupPath, outputPath] = process.argv.slice(2);
  if (!schemaPath || !backupPath || !outputPath) {
    throw new Error('Usage: node scripts/prepare-d1-production-restore.cjs <schema.json> <backup.sql> <restore.sql>');
  }
  const objects = readQueryResults(schemaPath);
  const views = [];
  const tables = [];
  const names = new Set();
  for (const object of objects) {
    if (!object || typeof object.name !== 'string' ||
        !['table', 'view', 'index', 'trigger'].includes(object.type) ||
        object.name.startsWith('sqlite_') || object.name.startsWith('_cf_') || names.has(object.name)) {
      throw new Error('Production schema contains an invalid or unsupported object.');
    }
    names.add(object.name);
    if (object.type === 'view') views.push(object.name);
    if (object.type === 'table') tables.push(object.name);
  }
  const backup = fs.readFileSync(backupPath);
  if (backup.length === 0) throw new Error('Decrypted backup is empty.');
  const drops = [
    'PRAGMA defer_foreign_keys = TRUE;',
    ...views.sort().map((name) => `DROP VIEW IF EXISTS ${quoteIdentifier(name)};`),
    ...tables.sort().map((name) => `DROP TABLE IF EXISTS ${quoteIdentifier(name)};`),
    ''
  ].join('\n');
  fs.writeFileSync(outputPath, Buffer.concat([Buffer.from(drops, 'utf8'), backup]), {
    flag: 'wx',
    mode: 0o600
  });
} catch (error) {
  console.error(`Production restore preparation error: ${error.message}`);
  process.exitCode = 1;
}
