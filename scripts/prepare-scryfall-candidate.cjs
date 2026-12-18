const fs = require('node:fs');
const path = require('node:path');
const { argumentsFrom: stageArguments, stageRefresh } = require('./stage-scryfall-refresh.cjs');
const { exportCatalog } = require('./export-scryfall-d1.cjs');
const { refreshCatalogLists } = require('./refresh-scryfall-lists.cjs');

function argumentsFrom(argv) {
  const stageArgs = [];
  let sqlOutput;
  let refreshLists = false;
  for (let index = 0; index < argv.length; index += 2) {
    const key = argv[index];
    const value = argv[index + 1];
    if (!value || value.startsWith('--')) throw new Error('Expected paired candidate options');
    if (key === '--sql-output') {
      if (sqlOutput) throw new Error('Duplicate SQL output');
      sqlOutput = path.resolve(value);
    } else if (key === '--refresh-lists') {
      if (refreshLists || value !== 'yes') throw new Error('Expected --refresh-lists yes once');
      refreshLists = true;
    } else {
      stageArgs.push(key, value);
    }
  }
  if (!sqlOutput) throw new Error('A new --sql-output path is required');
  const options = stageArguments(stageArgs);
  if (path.resolve(options.output).toLowerCase() === sqlOutput.toLowerCase()) {
    throw new Error('Candidate database and SQL output must be separate files');
  }
  return { ...options, sqlOutput, refreshLists };
}

async function prepareCandidate(config, now = new Date(), fetchImpl = fetch) {
  if (path.resolve(config.output).toLowerCase() === path.resolve(config.sqlOutput).toLowerCase()) {
    throw new Error('Candidate database and SQL output must be separate files');
  }
  if (fs.existsSync(config.sqlOutput)) throw new Error('SQL output already exists');
  const refresh = await stageRefresh(config, now);
  try {
    const lists = config.refreshLists ? await refreshCatalogLists(config.output, fetchImpl, now) : null;
    const sql = exportCatalog({ database: config.output, output: config.sqlOutput });
    return { refresh, lists, sql };
  } catch (error) {
    fs.unlinkSync(config.output);
    throw error;
  }
}

if (require.main === module) {
  Promise.resolve().then(() => prepareCandidate(argumentsFrom(process.argv.slice(2))))
    .then((result) => console.log(`Isolated catalog candidate prepared: ${JSON.stringify(result)}`))
    .catch((error) => { console.error(`Catalog candidate preparation failed: ${error.message}`); process.exitCode = 1; });
}

module.exports = { argumentsFrom, prepareCandidate };
