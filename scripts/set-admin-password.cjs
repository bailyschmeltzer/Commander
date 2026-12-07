const fs = require('node:fs');
const path = require('node:path');
const readline = require('node:readline');
const { randomBytes, createHmac } = require('node:crypto');

function adminConfigTarget(args) {
  if (!args.length) return path.resolve(__dirname, '..', '.dev.vars.auth');
  if (args.length === 1 && args[0] === '--production') return path.resolve(__dirname, '..', '.dev.vars.production');
  throw new Error('Usage: node scripts/set-admin-password.cjs [--production]');
}

function promptPassword(label, input = process.stdin, output = process.stdout) {
  return new Promise((resolve, reject) => {
    let value = '';
    output.write(label);
    input.setRawMode(true);
    input.resume();
    const finish = (error) => {
      input.removeListener('keypress', onKey);
      input.setRawMode(false);
      input.pause();
      output.write('\n');
      if (error) reject(error);
      else resolve(value);
    };
    const onKey = (text, key = {}) => {
      if (key.ctrl && key.name === 'c') return finish(new Error('Password setup cancelled.'));
      if (key.name === 'return' || key.name === 'enter') return finish();
      if (key.name === 'backspace') {
        value = Array.from(value).slice(0, -1).join('');
      } else if (text && !key.ctrl && !key.meta && !text.includes('\x1b')) {
        value += text;
      }
    };
    input.on('keypress', onKey);
  });
}

function configureAdminPassword(targetPath, password, confirmation) {
  if (password.length < 16 || Buffer.byteLength(password, 'utf8') > 1024) {
    throw new Error('Password must contain at least 16 characters and at most 1024 UTF-8 bytes.');
  }
  if (password !== confirmation) throw new Error('Passwords do not match.');

  const salt = randomBytes(16);
  const verifier = createHmac('sha256', salt).update('commander-admin-password-v1\0').update(password).digest();
  const original = fs.readFileSync(targetPath, 'utf8');
  const remaining = original.split(/\r?\n/).filter((line) => !/^\s*(?:export\s+)?ADMIN_PASSWORD_(?:SALT|VERIFIER)\s*=/.test(line));
  const content = `${remaining.filter((line, index) => line || index < remaining.length - 1).join('\n')}\nADMIN_PASSWORD_SALT=${salt.toString('base64url')}\nADMIN_PASSWORD_VERIFIER=fast1:${verifier.toString('base64url')}\n`;
  const temporary = `${targetPath}.tmp`;
  fs.writeFileSync(temporary, content, { encoding: 'utf8', flag: 'wx', mode: 0o600 });
  try {
    fs.renameSync(temporary, targetPath);
  } catch (error) {
    fs.unlinkSync(temporary);
    throw error;
  }
}

async function main() {
  const target = adminConfigTarget(process.argv.slice(2));
  const production = process.argv.length === 3;
  if (!process.stdin.isTTY || !process.stdout.isTTY) {
    throw new Error('Run this command in an interactive terminal to enter the password privately.');
  }
  if (!fs.existsSync(target)) {
    throw new Error(production
      ? 'Production login is not seeded. Run npm run auth:seed -- --production --git-ref origin/main first.'
      : 'Local login is not seeded. Run npm run auth:seed first.');
  }
  readline.emitKeypressEvents(process.stdin);
  const password = await promptPassword(production
    ? 'Enter your existing private admin password (at least 16 characters): '
    : 'Choose a private admin password (at least 16 characters): ');
  const confirmation = await promptPassword('Confirm the password: ');
  configureAdminPassword(target, password, confirmation);
  console.log(production
    ? 'Production admin verifier saved locally. No production service was changed.'
    : 'Admin password configured. Restart the local login server, then sign in as baily.');
}

if (require.main === module) {
  main().catch((error) => {
    console.error(error.message);
    process.exitCode = 1;
  });
}
module.exports = { adminConfigTarget, configureAdminPassword, promptPassword };
