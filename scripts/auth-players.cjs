function playersFromSnapshot(snapshot) {
  if (!snapshot || !Array.isArray(snapshot.games)) throw new Error('Backup must contain a games array.');
  const names = new Map();
  for (const game of snapshot.games) {
    const candidates = [
      ...(Array.isArray(game.players) ? game.players : []),
      ...(Array.isArray(game.playerRows) ? game.playerRows.map((row) => row?.player) : []),
      ...(Array.isArray(game.playerCommanders) ? game.playerCommanders.map((row) => row?.player) : []),
    ];
    for (const candidate of candidates) {
      if (typeof candidate !== 'string') continue;
      const name = candidate.trim().replace(/\s+/g, ' ');
      if (name && !names.has(name.toLowerCase())) names.set(name.toLowerCase(), name);
    }
  }
  if (!names.size) throw new Error('Backup contains no recorded players.');

  const sorted = [...names.values()].sort((a, b) => a.toLowerCase().localeCompare(b.toLowerCase(), 'en'));
  const naturalNames = new Set(sorted.map((name) => name.split(/\s+/)[0].toLowerCase()));
  const used = new Set();
  return sorted.map((displayName) => {
    const firstName = displayName.split(/\s+/)[0].toLowerCase();
    let username = firstName;
    if (used.has(username)) {
      let suffix = 2;
      while (used.has(`${firstName}${suffix}`) || naturalNames.has(`${firstName}${suffix}`)) suffix += 1;
      username = `${firstName}${suffix}`;
    }
    used.add(username);
    return { username, displayName };
  });
}

module.exports = { playersFromSnapshot };
