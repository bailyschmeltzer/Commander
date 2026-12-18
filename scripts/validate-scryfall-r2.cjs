const fs = require('node:fs');

const pendingPrefix = 'scryfall/pending/';
const maxBucketBytes = 9_000_000_000;
const maxObjectBytes = 5 * 1024 * 1024 * 1024;

function validateBucket(listing, files) {
  if (!listing || typeof listing !== 'object' ||
      (listing.Contents !== undefined && !Array.isArray(listing.Contents)) ||
      listing.IsTruncated === true) throw new Error('Invalid or incomplete R2 bucket listing');
  const objects = listing.Contents || [];
  if (objects.some((entry) => typeof entry.Key !== 'string' ||
      !Number.isSafeInteger(entry.Size) || entry.Size < 0)) throw new Error('Invalid R2 object metadata');
  if (objects.some((entry) => entry.Key.startsWith(pendingPrefix))) {
    throw new Error('An existing pending candidate must be reviewed before preparing another');
  }
  const sizes = files.map((file) => fs.statSync(file).size);
  if (sizes.some((size) => !Number.isSafeInteger(size) || size <= 0 || size > maxObjectBytes)) {
    throw new Error('A candidate file exceeds the supported R2 upload size');
  }
  const total = [...objects.map((entry) => entry.Size), ...sizes].reduce((sum, size) => sum + size, 0);
  if (!Number.isSafeInteger(total) || total > maxBucketBytes) throw new Error('R2 candidate exceeds the bucket storage guard');
  return { existingBytes: total - sizes.reduce((sum, size) => sum + size, 0), candidateBytes: sizes.reduce((sum, size) => sum + size, 0) };
}

if (require.main === module) {
  const [listing, ...files] = process.argv.slice(2);
  if (!listing || files.length !== 4) {
    console.error('Expected: <bucket-listing.json> <mirror.gz> <mirror.json> <import.sql.gz> <candidate.json>');
    process.exitCode = 1;
  } else {
    try {
      console.log(`R2 candidate storage checked: ${JSON.stringify(validateBucket(JSON.parse(fs.readFileSync(listing, 'utf8')), files))}`);
    } catch (error) {
      console.error(`R2 candidate storage check failed: ${error.message}`);
      process.exitCode = 1;
    }
  }
}

module.exports = { validateBucket };
