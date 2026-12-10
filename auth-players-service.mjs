function nameKey(name) {
  return name.trim().replace(/\s+/g, ' ').toLowerCase();
}

export async function listAuthPlayers(db, configured) {
  const { results } = await db.prepare('SELECT name_key, username, display_name FROM auth_players').all();
  const usernames = new Set(configured.map((player) => player.username));
  const names = new Set(configured.map((player) => nameKey(player.displayName)));
  const players = configured.slice();
  for (const row of results) {
    if (usernames.has(row.username) || names.has(row.name_key)) {
      throw new Error('Configured player roster conflicts with a registered account');
    }
    usernames.add(row.username);
    names.add(row.name_key);
    players.push({ username: row.username, displayName: row.display_name });
  }
  return players;
}

export async function registerGamePlayers(db, configured) {
  const { results } = await db.prepare('SELECT DISTINCT player FROM game_participants').all();
  const names = new Map();
  for (const row of results) {
    if (typeof row.player !== 'string') throw new Error('Invalid recorded player name');
    const displayName = row.player.trim().replace(/\s+/g, ' ');
    if (!displayName) continue;
    if (!names.has(nameKey(displayName))) names.set(nameKey(displayName), displayName);
  }
  for (let attempt = 0; attempt <= 5; attempt += 1) {
    const players = await listAuthPlayers(db, configured);
    const knownNames = new Set(players.map((player) => nameKey(player.displayName)));
    const usernames = new Set(players.map((player) => player.username));
    const pending = [...names.entries()].filter(([key]) => !knownNames.has(key))
      .sort((a, b) => a[0].localeCompare(b[0], 'en'));
    if (!pending.length) return players;
    if (attempt === 5) break;
    const naturalNames = new Set(pending.map(([, displayName]) => displayName.split(/\s+/)[0].toLowerCase()));
    const statements = pending.map(([key, displayName]) => {
      const base = displayName.split(/\s+/)[0].toLowerCase().slice(0, 100);
      let username = base;
      let suffix = 2;
      if (usernames.has(username)) {
        do {
          const ending = String(suffix++);
          username = `${base.slice(0, 100 - ending.length)}${ending}`;
        } while (usernames.has(username) || naturalNames.has(username));
      }
      usernames.add(username);
      // changes() ties the audit row to the preceding insert actually creating the account.
      return [
        db.prepare('INSERT OR IGNORE INTO auth_players (name_key, username, display_name) VALUES (?, ?, ?)')
          .bind(key, username, displayName),
        db.prepare('INSERT INTO auth_audit_outbox (id, occurred_at, action, actor, target) SELECT ?, ?, ?, ?, ? WHERE changes() = 1')
          .bind(crypto.randomUUID(), new Date().toISOString(), 'account-create', 'System', username),
      ];
    }).flat();
    await db.batch(statements);
  }
  throw new Error('Could not register recorded players after concurrent updates');
}
