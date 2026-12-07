const crypto = require('node:crypto');
const fs = require('node:fs');
const { pipeline } = require('node:stream/promises');

const magic = Buffer.from('CMD1BACKUP1');
const headerLength = magic.length + 12;
const tagLength = 16;

function getKey() {
  const value = process.env.D1_BACKUP_KEY || '';
  if (!/^[A-Za-z0-9+/]{43}=$/.test(value)) {
    throw new Error('D1_BACKUP_KEY must be a base64-encoded 32-byte random key.');
  }
  const key = Buffer.from(value, 'base64');
  if (key.length !== 32 || key.toString('base64') !== value) {
    throw new Error('D1_BACKUP_KEY must be a base64-encoded 32-byte random key.');
  }
  return key;
}

async function encrypt(input, output, key) {
  const header = Buffer.concat([magic, crypto.randomBytes(12)]);
  fs.writeFileSync(output, header, { flag: 'wx', mode: 0o600 });
  try {
    const cipher = crypto.createCipheriv('aes-256-gcm', key, header.subarray(magic.length));
    cipher.setAAD(header);
    await pipeline(fs.createReadStream(input), cipher, fs.createWriteStream(output, { flags: 'r+', start: header.length }));
    fs.appendFileSync(output, cipher.getAuthTag());
  } catch (error) {
    fs.unlinkSync(output);
    throw error;
  }
}

async function decrypt(input, output, key) {
  const fd = fs.openSync(input, 'r');
  let header;
  let tag;
  let size;
  try {
    size = fs.fstatSync(fd).size;
    if (size <= headerLength + tagLength) throw new Error('Backup is incomplete.');
    header = Buffer.alloc(headerLength);
    tag = Buffer.alloc(tagLength);
    if (fs.readSync(fd, header, 0, header.length, 0) !== header.length ||
        fs.readSync(fd, tag, 0, tag.length, size - tag.length) !== tag.length ||
        !header.subarray(0, magic.length).equals(magic)) {
      throw new Error('Invalid backup format.');
    }
  } finally {
    fs.closeSync(fd);
  }
  const decipher = crypto.createDecipheriv('aes-256-gcm', key, header.subarray(magic.length));
  decipher.setAAD(header);
  decipher.setAuthTag(tag);
  const outputFd = fs.openSync(output, 'wx', 0o600);
  try {
    await pipeline(
      fs.createReadStream(input, { start: headerLength, end: size - tagLength - 1 }),
      decipher,
      fs.createWriteStream(output, { fd: outputFd })
    );
  } catch (error) {
    fs.unlinkSync(output);
    throw error;
  }
}

async function main() {
  const [action, input, output] = process.argv.slice(2);
  const key = getKey();
  if (action === 'check-key' && !input && !output) return;
  if (!input || !output || !['encrypt', 'decrypt'].includes(action)) {
    throw new Error('Usage: node scripts/d1-backup-crypto.cjs check-key | encrypt|decrypt <input> <output>');
  }
  await (action === 'encrypt' ? encrypt(input, output, key) : decrypt(input, output, key));
}

main().catch((error) => {
  console.error(`D1 backup encryption error: ${error.message}`);
  process.exitCode = 1;
});
