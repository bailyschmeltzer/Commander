const fs = require('node:fs');

function fail(message) {
  throw new Error(`Production restore aborted: ${message}`);
}

try {
  const config = JSON.parse(fs.readFileSync('wrangler.production.jsonc', 'utf8'));
  if (!Array.isArray(config.d1_databases)) fail('production D1 configuration is missing.');
  const games = config.d1_databases.filter((db) => db.binding === 'GAMES_DB');
  const audit = config.d1_databases.filter((db) => db.binding === 'AUDIT_DB');
  if (games.length !== 1 || audit.length !== 1 ||
      games[0].database_name !== 'commander-production' ||
      !games[0].database_id || games[0].database_id !== audit[0].database_id) {
    fail('GAMES_DB and AUDIT_DB must match the configured commander-production database.');
  }
  const confirmation = `RESTORE PRODUCTION commander-production ${games[0].database_id}`;
  if (process.env.CONFIRM_PRODUCTION_RESTORE !== confirmation) {
    fail(`confirmation must exactly match: ${confirmation}`);
  }
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}
