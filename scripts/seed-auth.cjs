const fs = require('node:fs');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { randomBytes } = require('node:crypto');
const { playersFromSnapshot } = require('./auth-players.cjs');

const root = path.resolve(__dirname, '..');
const target = path.join(root, '.dev.vars.auth');
const args = process.argv.slice(2);
let source;
if (args.length === 2 && args[0] === '--git-ref') {
  try {
    source = execFileSync('git', ['show', `${args[1]}:backups/cloudflare-kv/latest.json`], {
      cwd: root, encoding: 'utf8', maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'pipe'],
    });
  } catch (error) {
    throw new Error(`Unable to read the backup from Git: ${error.message}`);
  }
} else if (args.length <= 1) {
  source = fs.readFileSync(path.resolve(root, args[0] || 'backups/cloudflare-kv/latest.json'), 'utf8');
} else {
  throw new Error('Usage: node scripts/seed-auth.cjs [snapshot-path | --git-ref ref]');
}
const players = playersFromSnapshot(JSON.parse(source));
const secret = randomBytes(32).toString('hex');
const encodedPlayers = Buffer.from(JSON.stringify(players), 'utf8').toString('base64url');
const content = `AUTH_PLAYERS_BASE64=${encodedPlayers}\nSESSION_SECRET=${secret}\n`;
fs.writeFileSync(target, content, { encoding: 'utf8', flag: 'wx', mode: 0o600 });
console.log(`Created isolated local login configuration for ${players.length} players.`);
