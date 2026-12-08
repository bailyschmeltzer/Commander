const fs = require('node:fs');

function fail(message) {
  throw new Error(`Restore aborted: ${message}`);
}

try {
  const target = process.env.TARGET_DATABASE_ID || '';
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/.test(target)) {
    fail('target must be a lowercase D1 database UUID.');
  }
  if (process.env.CONFIRM_RESTORE !== `RESTORE ${target}`) {
    fail('confirmation must be RESTORE followed by the target UUID.');
  }
  const config = JSON.parse(fs.readFileSync('wrangler.production.jsonc', 'utf8'));
  if (!Array.isArray(config.d1_databases) || !config.d1_databases.length ||
      config.d1_databases.some((db) => !db.database_id)) {
    fail('could not establish production D1 database IDs.');
  }
  if (config.d1_databases.some((db) => db.database_id.toLowerCase() === target)) {
    fail('target is a configured production database.');
  }
  if (process.argv[2]) {
    const result = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
    if (!Array.isArray(result) || result.length !== 1 || result[0].success !== true ||
        !Array.isArray(result[0].results) || result[0].results.length !== 0) {
      fail('target is not empty or its schema could not be verified.');
    }
  }
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}
