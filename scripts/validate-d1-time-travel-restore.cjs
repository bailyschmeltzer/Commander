const fs = require('node:fs');

function fail(message) {
  throw new Error(`Time Travel restore aborted: ${message}`);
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
  if (process.env.RESTORE_POINT_TYPE === 'bookmark') {
    if (!/^[0-9a-f]{8}-[0-9a-f]{8}-[0-9a-f]{8}-[0-9a-f]{32}$/.test(process.env.RESTORE_BOOKMARK || '')) {
      fail('bookmark must be a lowercase D1 Time Travel bookmark.');
    }
  } else if (process.env.RESTORE_POINT_TYPE === 'timestamp') {
    const value = process.env.RESTORE_TIMESTAMP || '';
    const numeric = /^\d{10}$/.test(value);
    const iso = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,9})?)?(?:Z|[+-]\d{2}:\d{2})$/.test(value);
    if (!numeric && (!iso || Number.isNaN(Date.parse(value)))) {
      fail('timestamp must be Unix seconds or an RFC3339 timestamp with timezone.');
    }
  } else {
    fail('restore point type must be timestamp or bookmark.');
  }
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}
