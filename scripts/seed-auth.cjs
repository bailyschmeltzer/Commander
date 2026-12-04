const fs = require('node:fs');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { randomBytes } = require('node:crypto');
const { playersFromSnapshot } = require('./auth-players.cjs');

const root = path.resolve(__dirname, '..');
const args = process.argv.slice(2);
const production = args[0] === '--production';
if (production) args.shift();
const target = path.join(root, production ? '.dev.vars.production' : '.dev.vars.auth');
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
  throw new Error('Usage: node scripts/seed-auth.cjs [--production] [snapshot-path | --git-ref ref]');
}
const players = playersFromSnapshot(JSON.parse(source));
if (production && !players.some((player) => player.username === 'baily')) {
  throw new Error('The production roster must include the administrator.');
}
const secret = randomBytes(32).toString('hex');
const encodedPlayers = Buffer.from(JSON.stringify(players), 'utf8').toString('base64url');
const content = `AUTH_PLAYERS_BASE64=${encodedPlayers}\nSESSION_SECRET=${secret}\n`;
fs.writeFileSync(target, content, { encoding: 'utf8', flag: 'wx', mode: 0o600 });
console.log(`Created ${production ? 'production' : 'isolated local'} login configuration for ${players.length} players.`);
