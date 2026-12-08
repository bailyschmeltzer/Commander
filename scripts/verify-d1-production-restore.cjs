const fs = require('node:fs');

function readQueryResults(path) {
  const response = JSON.parse(fs.readFileSync(path, 'utf8'));
  if (!Array.isArray(response) || response.length !== 1 || response[0].success !== true ||
      !Array.isArray(response[0].results)) {
    throw new Error('Schema or foreign-key query did not return valid results.');
  }
  return response[0].results;
}

function normalizeObjects(objects) {
  return objects.map(({ type, name }) => {
    if (!['table', 'view', 'index', 'trigger'].includes(type) || typeof name !== 'string') {
      throw new Error('Restored database contains an invalid schema object.');
    }
    return { type, name };
  }).sort((a, b) => a.type.localeCompare(b.type) || a.name.localeCompare(b.name));
}

try {
  const [expectedPath, actualPath, foreignKeysPath] = process.argv.slice(2);
  if (!expectedPath || !actualPath || !foreignKeysPath) {
    throw new Error('Usage: node scripts/verify-d1-production-restore.cjs <expected-schema.json> <actual-schema.json> <foreign-keys.json>');
  }
  const expected = normalizeObjects(readQueryResults(expectedPath));
  const actual = normalizeObjects(readQueryResults(actualPath));
  if (!expected.length || JSON.stringify(actual) !== JSON.stringify(expected)) {
    throw new Error('Restored schema does not match the selected backup.');
  }
  if (readQueryResults(foreignKeysPath).length !== 0) {
    throw new Error('Restored database contains foreign-key violations.');
  }
} catch (error) {
  console.error(`Production restore verification failed: ${error.message}`);
  process.exitCode = 1;
}
