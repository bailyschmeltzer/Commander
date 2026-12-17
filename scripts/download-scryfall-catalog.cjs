const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');
const { Readable, Transform } = require('node:stream');
const { pipeline } = require('node:stream/promises');
const { records } = require('./import-scryfall-catalog.cjs');

const types = ['all_cards', 'art_tags', 'oracle_tags', 'rulings'];
const headers = { 'User-Agent': 'CommanderApp/1.0', Accept: 'application/json' };

async function fetchChecked(fetchImpl, url, timeout) {
  let response;
  try {
    response = await fetchImpl(url, { headers, redirect: 'error', signal: AbortSignal.timeout(timeout) });
  } catch (error) {
    throw new Error(`Unable to reach Scryfall: ${error.cause?.code || error.message}`, { cause: error });
  }
  if (!response.ok) {
    const retryAfter = response.headers.get('retry-after');
    throw new Error(`Scryfall returned HTTP ${response.status}${retryAfter ? ` (Retry-After: ${retryAfter})` : ''}`);
  }
  if (!response.body) throw new Error('Scryfall returned an empty response body');
  return response;
}

async function metadata(fetchImpl) {
  const response = await fetchChecked(fetchImpl, 'https://api.scryfall.com/bulk-data', 30000);
  const chunks = [];
  let bytes = 0;
  for await (const chunk of Readable.fromWeb(response.body)) {
    bytes += chunk.length;
    if (bytes > 1024 * 1024) throw new Error('Bulk metadata response exceeds 1 MB');
    chunks.push(chunk);
  }
  const body = JSON.parse(Buffer.concat(chunks).toString('utf8'));
  if (body?.object !== 'list' || body.has_more !== false || !Array.isArray(body.data)) {
    throw new Error('Invalid or incomplete bulk metadata response');
  }
  return types.map((type) => {
    const matches = body.data.filter((entry) => entry?.type === type);
    if (matches.length !== 1) throw new Error(`Expected exactly one ${type} snapshot`);
    const entry = matches[0];
    if (!Number.isSafeInteger(entry.compressed_size) || entry.compressed_size <= 0 ||
        typeof entry.updated_at !== 'string' || !Number.isFinite(Date.parse(entry.updated_at))) {
      throw new Error(`Invalid metadata for ${type}`);
    }
    let url;
    try { url = new URL(entry.jsonl_download_uri); } catch { throw new Error(`Invalid download URL for ${type}`); }
    if (url.protocol !== 'https:' || url.hostname !== 'data.scryfall.io' || url.port || url.username || url.password) {
      throw new Error(`Unexpected download host for ${type}`);
    }
    return { type, url: url.href, updatedAt: entry.updated_at, bytes: entry.compressed_size };
  });
}

async function downloadFile(fetchImpl, entry, directory) {
  const response = await fetchChecked(fetchImpl, entry.url, 15 * 60 * 1000);
  const file = `${entry.type}.jsonl.gz`;
  const destination = path.join(directory, file);
  const hash = createHash('sha256');
  let bytes = 0;
  const measure = new Transform({
    transform(chunk, encoding, callback) {
      bytes += chunk.length;
      if (bytes > entry.bytes) return callback(new Error(`${entry.type} exceeded the advertised size`));
      hash.update(chunk);
      callback(null, chunk);
    },
  });
  await pipeline(Readable.fromWeb(response.body), measure, fs.createWriteStream(destination, { flags: 'wx' }));
  if (bytes !== entry.bytes) throw new Error(`${entry.type} size does not match Scryfall metadata`);
  let count = 0;
  const expectedObject = entry.type === 'all_cards' ? 'card' : entry.type === 'rulings' ? 'ruling' : 'tag';
  for await (const item of records(destination)) {
    if (!item || item.object !== expectedObject ||
        (entry.type === 'art_tags' && item.type !== 'illustration') ||
        (entry.type === 'oracle_tags' && item.type !== 'oracle')) {
      throw new Error(`Invalid ${entry.type} record`);
    }
    count += 1;
  }
  if (!count) throw new Error(`${entry.type} snapshot contains no records`);
  return { type: entry.type, file, updatedAt: entry.updatedAt, bytes, sha256: hash.digest('hex'), records: count };
}

async function downloadSnapshots(directory, fetchImpl = fetch) {
  const destination = path.resolve(directory);
  fs.mkdirSync(destination);
  try {
    const entries = await metadata(fetchImpl);
    const files = [];
    for (const entry of entries) files.push(await downloadFile(fetchImpl, entry, destination));
    const manifest = { version: 1, completedAt: new Date().toISOString(), files };
    fs.writeFileSync(path.join(destination, 'manifest.json'), JSON.stringify(manifest, null, 2) + '\n', { flag: 'wx' });
    return manifest;
  } catch (error) {
    throw new Error(`Download failed; ${destination} is incomplete and has no verified manifest: ${error.message}`, { cause: error });
  }
}

if (require.main === module) {
  if (process.argv.length !== 4 || process.argv[2] !== '--directory' || process.argv[3].startsWith('--')) {
    console.error('Expected: --directory <new-directory>');
    process.exitCode = 1;
  } else {
    downloadSnapshots(process.argv[3])
      .then((manifest) => console.log(`Snapshots verified: ${JSON.stringify(manifest.files.map(({ type, bytes, records }) => ({ type, bytes, records })))}`))
      .catch((error) => { console.error(error.message); process.exitCode = 1; });
  }
}

module.exports = { downloadSnapshots };
