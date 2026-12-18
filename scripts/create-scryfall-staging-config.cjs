const fs = require('node:fs');
const path = require('node:path');

const root = path.resolve(__dirname, '..');

function argumentsFrom(argv) {
  const allowed = new Set([
    '--worker', '--games-name', '--games-id', '--catalog-name', '--catalog-id',
    '--login-namespace', '--reset-namespace', '--output',
  ]);
  const options = {};
  for (let index = 0; index < argv.length; index += 2) {
    const key = argv[index];
    const value = argv[index + 1];
    if (!allowed.has(key) || !value || value.startsWith('--') || Object.hasOwn(options, key)) {
      throw new Error('Expected each staging option exactly once, with a value');
    }
    options[key] = value;
  }
  if ([...allowed].some((key) => !options[key])) throw new Error('All staging options are required');
  return options;
}

function createConfig(options, production) {
  const productionDatabases = production.d1_databases;
  const productionLimits = production.ratelimits;
  if (!production.name || !production.main || !production.compatibility_date ||
      !production.assets?.directory || !production.assets.binding ||
      !production.vars?.D1_DATABASE_LIMIT_BYTES || !Array.isArray(production.secrets?.required) ||
      !Array.isArray(productionDatabases) || !productionDatabases.length ||
      productionDatabases.some((db) => !db.database_id || !db.database_name) ||
      !Array.isArray(productionLimits) ||
      !['LOGIN_RATE_LIMITER', 'RESET_RATE_LIMITER'].every((name) =>
        productionLimits.some((limit) => limit.name === name && limit.namespace_id && limit.simple))) {
    throw new Error('Could not establish production configuration and isolation boundaries');
  }
  const worker = options['--worker'];
  const names = [options['--games-name'], options['--catalog-name']];
  const ids = [options['--games-id'], options['--catalog-id']];
  const namespaces = [options['--login-namespace'], options['--reset-namespace']];
  if (!/^[a-z0-9]+(?:-[a-z0-9]+)*-staging$/.test(worker) ||
      worker.toLowerCase() === production.name.toLowerCase()) {
    throw new Error('Worker name must be distinct from production and end in -staging');
  }
  if (names.some((name) => !/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(name)) ||
      names[0] === names[1] ||
      names.some((name) => productionDatabases.some((db) => db.database_name.toLowerCase() === name))) {
    throw new Error('Database names must be distinct and not match production');
  }
  if (ids.some((id) => !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/.test(id)) ||
      ids[0] === ids[1] ||
      ids.some((id) => productionDatabases.some((db) => db.database_id.toLowerCase() === id))) {
    throw new Error('Database IDs must be distinct lowercase UUIDs and not match production');
  }
  if (namespaces.some((id) => !/^[1-9][0-9]*$/.test(id)) || namespaces[0] === namespaces[1] ||
      namespaces.some((id) => productionLimits.some((limit) => limit.namespace_id === id))) {
    throw new Error('Rate-limit namespace IDs must be distinct positive integers and not match production');
  }
  const limit = (name, id) => ({ ...productionLimits.find((item) => item.name === name), namespace_id: id });
  return {
    name: worker,
    main: path.resolve(root, production.main),
    compatibility_date: production.compatibility_date,
    workers_dev: false,
    vars: { D1_DATABASE_LIMIT_BYTES: production.vars.D1_DATABASE_LIMIT_BYTES },
    assets: { ...production.assets, directory: path.resolve(root, production.assets.directory) },
    ratelimits: [limit('LOGIN_RATE_LIMITER', namespaces[0]), limit('RESET_RATE_LIMITER', namespaces[1])],
    d1_databases: [
      { binding: 'AUDIT_DB', database_name: names[0], database_id: ids[0] },
      { binding: 'GAMES_DB', database_name: names[0], database_id: ids[0] },
      { binding: 'SCRYFALL_DB', database_name: names[1], database_id: ids[1] },
    ],
    secrets: production.secrets,
    observability: production.observability,
  };
}

if (require.main === module) {
  try {
    const options = argumentsFrom(process.argv.slice(2));
    const production = JSON.parse(fs.readFileSync(path.join(root, 'wrangler.production.jsonc'), 'utf8'));
    const config = createConfig(options, production);
    fs.writeFileSync(path.resolve(options['--output']), `${JSON.stringify(config, null, 2)}\n`, { flag: 'wx' });
    console.log('Created staging config without a route, workers.dev URL, cron, or secret values. Verify all IDs and names against the account before use.');
  } catch (error) {
    console.error(`Staging configuration failed: ${error.message}`);
    process.exitCode = 1;
  }
}

module.exports = { argumentsFrom, createConfig };
