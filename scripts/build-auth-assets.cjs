const fs = require('node:fs');
const path = require('node:path');

const root = path.resolve(__dirname, '..');
const destination = path.join(root, '.auth-public');
const scripts = [
  'admin-logs.js', 'admin-nav.js', 'app.js', 'audit.js', 'auth.js', 'card-images.js', 'commanderbuilder.js',
  'commanderstats.js', 'deck-rules.js', 'deckbuilder.js', 'decklists.js', 'deckselector.js',
  'drafts.js', 'history.js', 'index.js', 'keywords-data.js', 'keywords.js', 'page-switch.js', 'livegame.js', 'lookup-menu.js', 'player.js',
  'rankings.js', 'records.js',   'rulings.js',
    'shared-page-ui.js', 'shared-saved-games.js', 'shared-live-modal.js', 'shared-lookups.js', 'shared-ui.js', 'shared-identity.js', 'shared-decks.js',     'shared-games.js',
];
const rootFiles = [
  'admin-logs.html', 'commander.html', 'commanderbuilder.html', 'deckbuilder.html',
  'decklists.html', 'deckselector.html', 'drafts.html', 'history.html', 'index.html',
  'keywords.html', 'livegame.html', 'player.html', 'playtest.html', 'rankings.html',
  'records.html', 'rulings.html', 'auth.css', 'commanderbuilder.css', 'commanderstats.css',
  'deckbuilder.css', 'decklists.css', 'deckselector.css', 'drafts.css', 'history.css',
  'index.css', 'keywords.css', 'livegame.css', 'player.css', 'rankings.css', 'records.css',
  'rulings.css', 'styles.css',
];
const files = [
  ...rootFiles, ...scripts, 'image.png', 'icon.svg', 'manifest.webmanifest',
  'playtest/playtest.css', 'playtest/playtest.js',
];
const allowed = new Set(files.map((file) => file.replace(/\//g, path.sep)));

function checkExisting(directory, prefix = '') {
  if (!fs.existsSync(directory)) return;
  for (const entry of fs.readdirSync(directory, { withFileTypes: true })) {
    const relative = path.join(prefix, entry.name);
    if (entry.isDirectory() && relative === 'playtest') {
      checkExisting(path.join(directory, entry.name), relative);
    } else if (!entry.isFile() || !allowed.has(relative)) {
      throw new Error(`Unexpected item in isolated asset directory: ${relative}`);
    }
  }
}

checkExisting(destination);
fs.mkdirSync(path.join(destination, 'playtest'), { recursive: true });
for (const file of files) {
  fs.copyFileSync(path.join(root, file), path.join(destination, file));
}
console.log(`Prepared ${files.length} public frontend assets.`);
