const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');

const usage = 'Expected: --database <existing-catalog.sqlite> --snapshot-dir <verified-directory> [--review-file <new-file>] [--approve-removals <sha256>]';

function argumentsFrom(argv) {
  const options = {};
  for (let i = 0; i < argv.length; i += 2) {
    const key = argv[i];
    const value = argv[i + 1];
    if (!['--database', '--snapshot-dir', '--review-file', '--approve-removals'].includes(key) ||
        Object.hasOwn(options, key) || !value || value.startsWith('--')) throw new Error(usage);
    options[key] = value;
  }
  if (!options['--database'] || !options['--snapshot-dir'] ||
      (options['--approve-removals'] && !/^[a-f0-9]{64}$/.test(options['--approve-removals']))) {
    throw new Error(usage);
  }
  return {
    database: path.resolve(options['--database']),
    snapshotDir: path.resolve(options['--snapshot-dir']),
    reviewFile: options['--review-file'] ? path.resolve(options['--review-file']) : undefined,
    approveRemovals: options['--approve-removals'],
  };
}

function canonical(value) {
  function sorted(item) {
    if (Array.isArray(item)) return item.map(sorted);
    if (item && typeof item === 'object') {
      return Object.fromEntries(Object.keys(item).sort().map((key) => [key, sorted(item[key])]));
    }
    return item;
  }
  return JSON.stringify(sorted(value));
}

function validateApproval(config) {
  if (config.approveRemovals && !/^[a-f0-9]{64}$/.test(config.approveRemovals)) {
    throw new Error('Invalid removal approval digest');
  }
}

function createRemovalQueue(db) {
  db.exec('CREATE TEMP TABLE catalog_removals (kind TEXT NOT NULL, identifier TEXT NOT NULL, detail TEXT NOT NULL)');
  const insert = db.prepare('INSERT INTO catalog_removals VALUES (?, ?, ?)');
  return (kind, identifier, detail) => insert.run(kind, String(identifier), canonical({ kind, ...detail }));
}

function verifyRemovals(db, config) {
  const count = db.prepare('SELECT count(*) AS count FROM catalog_removals').get().count;
  if (!count) {
    if (config.approveRemovals) throw new Error('There are no removals to approve');
    return;
  }
  const hash = createHash('sha256');
  const descriptor = config.reviewFile ? fs.openSync(config.reviewFile, 'wx') : null;
  try {
    for (const row of db.prepare('SELECT detail FROM catalog_removals ORDER BY detail').iterate()) {
      const line = `${row.detail}\n`;
      hash.update(line);
      if (descriptor !== null) fs.writeFileSync(descriptor, line);
    }
  } finally {
    if (descriptor !== null) fs.closeSync(descriptor);
  }
  const digest = hash.digest('hex');
  if (config.approveRemovals !== digest) {
    const error = new Error(`Removals require review: ${count} record(s), SHA-256 ${digest}. ` +
      (config.reviewFile ? `Review ${config.reviewFile}, then rerun with --approve-removals ${digest}.` :
        'Rerun with --review-file <new-file> to inspect them before approval.'));
    error.removalDigest = digest;
    throw error;
  }
}

module.exports = { argumentsFrom, canonical, createRemovalQueue, validateApproval, verifyRemovals };
