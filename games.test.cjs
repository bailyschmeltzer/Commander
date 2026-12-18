const assert = require('node:assert/strict');
const { test } = require('node:test');
const { DatabaseSync } = require('node:sqlite');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFileSync } = require('node:child_process');

async function finishLogin(call, login) {
  const cookie = login.headers.get('Set-Cookie').split(';')[0];
  const changed = await call('/api/auth/password', {
    method: 'POST',
    headers: { Cookie: cookie, Origin: 'https://example.test', 'Content-Type': 'application/json' },
    body: JSON.stringify({ newPassword: 'new-test-password-only' }),
  });
  assert.equal(changed.status, 200);
  return changed.headers.get('Set-Cookie').split(';')[0];
}

function database() {
  const sqlite = new DatabaseSync(':memory:');
  sqlite.exec(fs.readFileSync('migrations/audit.sql', 'utf8'));
  sqlite.exec(fs.readFileSync('migrations/games.sql', 'utf8'));
  return {
    sqlite,
    prepare(sql) {
      return {
        all: async () => ({ results: sqlite.prepare(sql).all() }),
        first: async () => sqlite.prepare(sql).get(),
        bind(...args) {
          return {
            run: async () => sqlite.prepare(sql).run(...args),
            first: async () => sqlite.prepare(sql).get(...args),
            all: async () => ({ results: sqlite.prepare(sql).all(...args) }),
          };
        },
      };
    },
    async batch(statements) {
      sqlite.exec('BEGIN');
      try {
        const results = [];
        for (const statement of statements) results.push(await statement.run());
        sqlite.exec('COMMIT');
        return results;
      } catch (error) {
        sqlite.exec('ROLLBACK');
        throw error;
      }
    },
  };
}

function seed(db, buildGameRecord, games) {
  for (const game of games) {
    const record = buildGameRecord(game);
    db.sqlite.prepare('INSERT INTO games VALUES (?, ?, ?, ?, ?, ?, ?)').run(
      record.id, record.date, record.winner, record.playerCount, record.totalKills,
      JSON.stringify(record.view), JSON.stringify(record.raw),
    );
    record.rows.forEach((row, position) => db.sqlite.prepare('INSERT INTO game_participants VALUES (?, ?, ?, ?)')
      .run(record.id, position, row.player, row.commander));
  }
}

test('head-to-head counts shared multiplayer wins, other winners and draws', async () => {
  const { computeHeadToHead } = await import('./rankings-service.mjs');
  const game = (id, winner, result = 'win') => ({
    id, date: '2026-01-02', result, finishOrder: [winner, ...['Alex', 'Blair', 'Casey'].filter((name) => name !== winner)],
    playerRows: [
      { player: 'Alex', commander: 'Atraxa', place: winner === 'Alex' ? 1 : 2 },
      { player: 'Blair', commander: 'Muldrotha', place: winner === 'Blair' ? 1 : 3 },
      { player: 'Casey', commander: 'Edgar', place: winner === 'Casey' ? 1 : 4 },
    ],
  });
  const games = [game('a', 'Alex'), game('b', 'Blair'), game('c', 'Casey'), game('d', 'Alex', 'draw')];
  assert.deepEqual(computeHeadToHead(games, 'player', 'alex', 'Blair'), {
    games: 4, firstWins: 1, secondWins: 1, otherWins: 1, draws: 1, firstKills: 0, secondKills: 0,
  });
  assert.deepEqual(computeHeadToHead(games, 'commander', 'Atraxa', 'Muldrotha'), {
    games: 4, firstWins: 1, secondWins: 1, otherWins: 1, draws: 1, firstKills: 0, secondKills: 0,
  });
  assert.equal(computeHeadToHead(games, 'player', 'Alex', 'alex'), null);
});

test('head-to-head distinguishes player names while preserving commander normalization', async () => {
  const { computeHeadToHead } = await import('./rankings-service.mjs');
  const games = ['Ann-Marie', 'Ann Marie'].map((player, index) => ({
    id: `name-${index}`, date: '2026-01-02', finishOrder: [player, 'Alex'],
    playerRows: [{ player, commander: 'Atraxa, Praetors’ Voice', place: 1 }, { player: 'Alex', commander: 'Other', place: 2 }],
  }));
  games[0].finishOrder[0] = 'ann-marie';
  assert.deepEqual(computeHeadToHead(games, 'player', 'ann-marie', 'Alex'), {
    games: 1, firstWins: 1, secondWins: 0, otherWins: 0, draws: 0, firstKills: 0, secondKills: 0,
  });
  assert.equal(computeHeadToHead(games, 'player', 'Ann-Marie', 'Ann Marie').games, 0);
  assert.equal(computeHeadToHead(games, 'commander', 'Atraxa Praetors Voice', 'Other').games, 2);
});

test('head-to-head counts only named kills between selections, including draws', async () => {
  const { computeHeadToHead } = await import('./rankings-service.mjs');
  const game = (id, rows, result = 'win') => ({
    id, date: '2026-01-02', result, finishOrder: rows.map((row) => row.player), playerRows: rows,
  });
  const games = [
    game('first', [
      { player: 'Alex', commander: 'Atraxa', place: 1, kills: 2, killed: ['blair', 'Casey'] },
      { player: 'Blair', commander: 'Muldrotha', place: 2 },
      { player: 'Casey', commander: 'Other', place: 3 },
    ]),
    game('second', [
      { player: 'Blair', commander: 'Muldrotha', place: 1, killed: ['ALEX'] },
      { player: 'Alex', commander: 'Atraxa', place: 2 },
    ]),
    game('draw', [
      { player: 'Alex', commander: 'Atraxa', place: 1, killed: ['Jordan', 'jordan'] },
      { player: 'Blair', commander: 'Muldrotha', place: 1, kills: 3 },
      { player: 'Jordan', commander: 'Muldrotha', place: 3 },
    ], 'draw'),
    game('other', [
      { player: 'Alex', commander: 'Atraxa', place: 1, killed: ['Casey'] },
      { player: 'Casey', commander: 'Other', place: 2 },
    ]),
  ];
  const players = computeHeadToHead(games, 'player', 'Alex', 'Blair');
  assert.equal(players.games, 3);
  assert.equal(players.firstKills, 1);
  assert.equal(players.secondKills, 1);
  const commanders = computeHeadToHead(games, 'commander', 'Atraxa', 'Muldrotha');
  assert.equal(commanders.games, 3);
  assert.equal(commanders.firstKills, 2);
  assert.equal(commanders.secondKills, 1);
  assert.equal(commanders.draws, 1);
  const reversed = computeHeadToHead(games, 'player', 'Blair', 'Alex');
  assert.equal(reversed.firstKills, players.secondKills);
  assert.equal(reversed.secondKills, players.firstKills);
});

test('deck ratings persist through updates, history, deletion and recovery', async () => {
  const { saveDeck, readDeck, listDeckHistory, restoreDeckHistory, deleteDeck, restoreDeletedDeck } = await import('./deck-storage-service.mjs');
  const { listDecks } = await import('./decks-service.mjs');
  const { backfillDeckReadiness } = await import('./deck-readiness-backfill.mjs');
  const db = database();
  const player = { username: 'alex', displayName: 'Alex' };
  db.sqlite.exec('DROP TABLE deck_ratings');
  const migration = fs.readFileSync(path.join(__dirname, 'migrations', 'deck-ratings.sql'), 'utf8');
  db.sqlite.exec(migration);
  db.sqlite.exec(migration);
  const deck = { id: 'ratings', name: 'Deck', ownerUserId: 'alex', commander: null, secondCommander: null,
    cards: [], maybeboard: [], tokens: [], efficiency: 4.82, bracket: 4, score: 447 };
  const ratings = async () => {
    const { efficiency, bracket, score } = (await listDecks(db)).decks[0];
    return { efficiency, bracket, score };
  };
  const first = await saveDeck(db, player, { deck, revision: null });
  assert.deepEqual(await ratings(), { efficiency: 4.82, bracket: 4, score: 447 });
  assert.equal((await readDeck(db, deck.id)).deck.efficiency, 4.82);
  const { efficiency, bracket, score, ...legacyDeck } = deck;
  const legacySave = await saveDeck(db, player, { deck: { ...legacyDeck, name: 'Legacy edit' }, revision: first.revision });
  assert.deepEqual(await ratings(), { efficiency: 4.82, bracket: 4, score: 447 });
  assert.equal((await saveDeck(db, player, { deck: legacyDeck, revision: first.revision })).status, 409);
  const second = await saveDeck(db, player, { deck: { ...deck, efficiency: 0, bracket: null, score: 1000 }, revision: legacySave.revision });
  assert.deepEqual(await ratings(), { efficiency: 0, bracket: null, score: 1000 });
  assert.equal((await saveDeck(db, player, { deck, revision: first.revision })).status, 409);
  assert.deepEqual(await ratings(), { efficiency: 0, bracket: null, score: 1000 });
  const [version] = (await listDeckHistory(db, deck.id)).versions;
  const restored = await restoreDeckHistory(db, player, { id: deck.id, revision: second.revision, version: version.revision });
  assert.deepEqual(await ratings(), { efficiency: 4.82, bracket: 4, score: 447 });
  db.sqlite.prepare('DELETE FROM deck_ratings WHERE deck_id = ?').run(deck.id);
  assert.equal((await backfillDeckReadiness(db)).updated, 1);
  assert.deepEqual(await ratings(), { efficiency: 4.82, bracket: 4, score: 447 });
  assert.equal((await deleteDeck(db, player, deck.id, restored.revision)).ok, true);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM deck_ratings').get().count, 0);
  await restoreDeletedDeck(db, player, deck.id);
  assert.deepEqual(await ratings(), { efficiency: 4.82, bracket: 4, score: 447 });
  for (const invalid of [{ efficiency: 10.1 }, { efficiency: -1 }, { bracket: 0 }, { bracket: 2.5 },
    { score: 1001 }, { score: -1 }, { score: 1.5 }, { score: '447' }]) {
    assert.equal((await saveDeck(db, player, { deck: { ...deck, ...invalid }, revision: null })).status, 400);
  }
});

test('deck history retains 25 revisions and restores with authorization and conflict checks', async () => {
  const { saveDeck, readDeck, listDeckHistory, readDeckHistory, restoreDeckHistory } = await import('./deck-storage-service.mjs');
  const db = database();
  const owner = { username: 'alex', displayName: 'Alex' };
  const other = { username: 'blair', displayName: 'Blair' };
  let saved = await saveDeck(db, owner, { revision: null, deck: {
    id: 'history-deck', name: 'Version 0', ownerUserId: 'alex', commander: null,
    secondCommander: null, cards: [], maybeboard: [], tokens: [],
  } });
  for (let index = 1; index <= 27; index += 1) {
    saved = await saveDeck(db, owner, { deck: { ...saved.deck, name: `Version ${index}` }, revision: saved.revision });
    assert.ok(saved.revision);
  }
  const versions = (await listDeckHistory(db, 'history-deck')).versions;
  assert.equal(versions.length, 25);
  assert.equal(versions[0].name, 'Version 26');
  assert.equal(versions[24].name, 'Version 2');
  assert.equal((await readDeckHistory(db, 'history-deck', versions[0].revision)).deck.name, 'Version 26');
  const input = { id: 'history-deck', revision: saved.revision, version: versions[24].revision };
  assert.equal((await restoreDeckHistory(db, other, input)).status, 403);
  const restored = await restoreDeckHistory(db, owner, input);
  assert.equal(restored.deck.name, 'Version 2');
  assert.equal(restored.deck.ownerUserId, 'alex');
  assert.equal((await restoreDeckHistory(db, owner, input)).status, 409);
  assert.equal((await listDeckHistory(db, 'history-deck')).versions.length, 25);
  assert.equal((await readDeck(db, 'history-deck')).deck.name, 'Version 2');
});

test('deleted decks can be restored by their owner without overwriting existing decks', async () => {
  const { saveDeck, deleteDeck, listDeletedDecks, restoreDeletedDeck } = await import('./deck-storage-service.mjs');
  const db = database();
  const owner = { username: 'alex', displayName: 'Alex' };
  const other = { username: 'blair', displayName: 'Blair' };
  const deck = { id: 'deleted-deck', name: 'Deck', ownerUserId: 'alex', commander: null,
    secondCommander: null, cards: [{ name: 'Card' }], maybeboard: [], tokens: [] };
  const saved = await saveDeck(db, owner, { revision: null, deck });
  assert.equal((await deleteDeck(db, owner, deck.id, saved.revision)).ok, true);
  assert.equal((await listDeletedDecks(db, owner)).decks.length, 1);
  assert.equal((await listDeletedDecks(db, other)).decks.length, 0);
  assert.equal((await restoreDeletedDeck(db, other, deck.id)).status, 403);
  assert.equal((await saveDeck(db, owner, { revision: null, deck })).status, 409);
  const restored = await restoreDeletedDeck(db, owner, deck.id);
  assert.equal(restored.deck.cards[0].name, 'Card');
  assert.equal((await listDeletedDecks(db, owner)).decks.length, 0);
  assert.equal((await restoreDeletedDeck(db, owner, deck.id)).status, 404);
});

test('deleted games restore participants and reject collisions and expired records', async () => {
  const { buildGameRecord } = await import('./games-service.mjs');
  const { deleteGame, listDeletedGames, restoreDeletedGame } = await import('./game-entry-service.mjs');
  const db = database();
  const original = { id: 'recover-game', date: '2026-01-02', finishOrder: ['Alex', 'Blair'],
    playerRows: [{ player: 'Alex', commander: 'Atraxa', place: 1 }, { player: 'Blair', commander: 'Edgar', place: 2 }] };
  seed(db, buildGameRecord, [original]);
  assert.equal(await deleteGame(db, original.id), true);
  assert.equal((await listDeletedGames(db)).games.length, 1);
  seed(db, buildGameRecord, [{ ...original, notes: 'newer' }]);
  assert.equal((await restoreDeletedGame(db, original.id)).status, 409);
  assert.equal(JSON.parse(db.sqlite.prepare('SELECT raw FROM games WHERE id = ?').get(original.id).raw).notes, 'newer');
  db.sqlite.prepare('DELETE FROM game_participants WHERE game_id = ?').run(original.id);
  db.sqlite.prepare('DELETE FROM games WHERE id = ?').run(original.id);
  assert.equal((await restoreDeletedGame(db, original.id)).ok, true);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM game_participants WHERE game_id = ?').get(original.id).count, 2);
  assert.equal(await deleteGame(db, original.id), true);
  db.sqlite.prepare("UPDATE deleted_games SET expires_at = '2000-01-01T00:00:00.000Z'").run();
  assert.equal((await restoreDeletedGame(db, original.id)).status, 404);
});

test('scheduled cleanup purges only expired recovery data and associated deck history', async () => {
  const { saveDeck, deleteDeck } = await import('./deck-storage-service.mjs');
  const { purgeExpiredRecovery } = await import('./recovery-service.mjs');
  const db = database();
  const owner = { username: 'alex', displayName: 'Alex' };
  const deck = { id: 'expired', name: 'Deck', ownerUserId: 'alex', commander: null, secondCommander: null,
    cards: [], maybeboard: [], tokens: [] };
  const saved = await saveDeck(db, owner, { revision: null, deck });
  const updated = await saveDeck(db, owner, { revision: saved.revision, deck: { ...deck, name: 'Updated' } });
  assert.equal((await deleteDeck(db, owner, deck.id, updated.revision)).ok, true);
  db.sqlite.prepare("UPDATE deleted_decks SET expires_at = '2000-01-01T00:00:00.000Z'").run();
  const recent = await saveDeck(db, owner, { revision: null, deck: { ...deck, id: 'recent' } });
  assert.equal((await deleteDeck(db, owner, 'recent', recent.revision)).ok, true);
  await purgeExpiredRecovery(db);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM deleted_decks').get().count, 1);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM deleted_deck_chunks').get().count, 1);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM deck_history').get().count, 0);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM deck_history_chunks').get().count, 0);
});

test('full deck storage preserves large records, ownership, and revision conflicts', async () => {
  const { readDeck, saveDeck, deleteDeck } = await import('./deck-storage-service.mjs');
  const db = database();
  const alex = { username: 'alex', displayName: 'Alex' };
  const blair = { username: 'blair', displayName: 'Blair' };
  const card = { id: 'card', name: 'Test card', oracleText: 'x'.repeat(11999) + '😀' };
  const deck = {
    id: 'deck-1', name: 'Test', owner: 'forged', ownerUserId: 'alex',
    commander: null, secondCommander: null, cards: Array(12).fill(card),
    maybeboard: [], tokens: [], powerLevel: null, inRotation: true,
  };
  const saved = await saveDeck(db, alex, { deck, revision: null });
  assert.equal(saved.deck.ownerUserId, 'alex');
  assert.equal(saved.deck.owner, 'Alex');
  assert.deepEqual((await readDeck(db, deck.id)).deck.cards, deck.cards);
  assert.equal((await saveDeck(db, blair, { deck, revision: saved.revision })).status, 403);
  assert.equal((await saveDeck(db, blair, { deck: { ...deck, ownerUserId: 'blair' }, revision: saved.revision })).status, 409);
  const updated = await saveDeck(db, alex, { deck: { ...deck, name: 'Changed' }, revision: saved.revision });
  assert.equal((await saveDeck(db, alex, { deck, revision: saved.revision })).status, 409);
  assert.equal((await readDeck(db, deck.id)).deck.name, 'Changed');
  assert.equal((await deleteDeck(db, blair.username, deck.id, updated.revision)).status, 409);
  assert.equal((await deleteDeck(db, alex.username, deck.id, saved.revision)).status, 409);
  assert.equal((await deleteDeck(db, alex.username, deck.id, updated.revision)).ok, true);
  assert.equal((await readDeck(db, deck.id)).status, 404);
});

test('only administrators can assign or transfer ownership without changing deck contents', async () => {
  const { readDeck, saveDeck, transferDeck, deleteDeck } = await import('./deck-storage-service.mjs');
  const db = database();
  const alex = { username: 'alex', displayName: 'Alex' };
  const blair = { username: 'blair', displayName: 'Blair' };
  const admin = { username: 'admin', displayName: 'Admin', isAdmin: true };
  const players = [alex, blair, admin];
  const deck = {
    id: 'transfer-test', name: 'Original', ownerUserId: 'alex', owner: 'forged',
    commander: null, secondCommander: null, cards: [{ name: 'Test card' }], maybeboard: [], tokens: [],
  };
  assert.equal((await saveDeck(db, blair, { deck, revision: null }, players)).status, 403);
  assert.equal((await saveDeck(db, admin, { deck: { ...deck, ownerUserId: 'unknown' }, revision: null }, players)).status, 403);
  const saved = await saveDeck(db, admin, { deck, revision: null }, players);
  assert.equal(saved.deck.owner, 'Alex');
  assert.equal((await transferDeck(db, alex, { id: deck.id, revision: saved.revision, ownerUserId: 'blair' }, players)).status, 403);
  assert.equal((await transferDeck(db, admin, { id: deck.id, revision: saved.revision, ownerUserId: 'unknown' }, players)).status, 400);

  const transferred = await transferDeck(db, admin, {
    id: deck.id, revision: saved.revision, ownerUserId: 'blair', deck: { ...deck, name: 'Forged edit' },
  }, players);
  assert.equal(transferred.deck.owner, 'Blair');
  assert.equal(transferred.deck.ownerUserId, 'blair');
  assert.equal(transferred.deck.name, 'Original');
  assert.deepEqual((await readDeck(db, deck.id)).deck.cards, deck.cards);
  assert.equal(db.sqlite.prepare('SELECT owner FROM decks WHERE id = ?').get(deck.id).owner, 'Blair');
  assert.equal((await transferDeck(db, admin, { id: deck.id, revision: saved.revision, ownerUserId: 'alex' }, players)).status, 409);
  assert.equal((await saveDeck(db, alex, { deck, revision: transferred.revision }, players)).status, 409);
  const blairSaved = await saveDeck(db, blair, { deck: transferred.deck, revision: transferred.revision }, players);
  assert.equal(blairSaved.deck.owner, 'Blair');
  const adminEdit = await saveDeck(db, admin, { deck: { ...blairSaved.deck, name: 'Admin edit', ownerUserId: 'admin' }, revision: blairSaved.revision }, players);
  assert.equal(adminEdit.deck.name, 'Admin edit');
  assert.equal(adminEdit.deck.ownerUserId, 'blair');
  assert.equal((await saveDeck(db, admin, { deck: adminEdit.deck, revision: blairSaved.revision }, players)).status, 409);
  assert.equal((await deleteDeck(db, admin, deck.id, adminEdit.revision)).ok, true);
});

test('a concurrent deck edit cannot be overwritten by an owner transfer', async () => {
  const { readDeck, saveDeck, transferDeck } = await import('./deck-storage-service.mjs');
  const db = database();
  const alex = { username: 'alex', displayName: 'Alex' };
  const blair = { username: 'blair', displayName: 'Blair' };
  const admin = { username: 'admin', displayName: 'Admin', isAdmin: true };
  const deck = { id: 'race', name: 'Original', ownerUserId: 'alex', commander: null, secondCommander: null, cards: [], maybeboard: [], tokens: [] };
  const saved = await saveDeck(db, alex, { deck, revision: null });
  const originalBatch = db.batch.bind(db);
  db.batch = async (statements) => {
    db.batch = originalBatch;
    await saveDeck(db, alex, { deck: { ...deck, name: 'Concurrent edit' }, revision: saved.revision });
    return originalBatch(statements);
  };
  assert.equal((await transferDeck(db, admin, { id: deck.id, revision: saved.revision, ownerUserId: 'blair' }, [alex, blair, admin])).status, 409);
  const current = await readDeck(db, deck.id);
  assert.equal(current.deck.name, 'Concurrent edit');
  assert.equal(current.deck.ownerUserId, 'alex');
});

test('a summary without complete deck data cannot be overwritten', async () => {
  const { readDeck, saveDeck } = await import('./deck-storage-service.mjs');
  const db = database();
  db.sqlite.prepare('INSERT INTO decks VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)')
    .run('legacy', 'Legacy', 'Alex', '', '', '[]', null, 1, '', 0, 0, 0, 0);
  assert.equal((await readDeck(db, 'legacy')).status, 409);
  const deck = { id: 'legacy', name: 'Empty', ownerUserId: 'alex', commander: null, secondCommander: null, cards: [], maybeboard: [], tokens: [] };
  assert.equal((await saveDeck(db, { username: 'alex', displayName: 'Alex' }, { deck, revision: null })).status, 409);
  assert.equal(db.sqlite.prepare('SELECT name FROM decks WHERE id = ?').get('legacy').name, 'Legacy');
});

test('a deck used in history cannot be deleted', async () => {
  const { saveDeck, deleteDeck, readDeck } = await import('./deck-storage-service.mjs');
  const { buildGameRecord } = await import('./games-service.mjs');
  const db = database();
  seed(db, buildGameRecord, games.slice(0, 1));
  const deck = {
    id: 'used-deck', name: 'Used', ownerUserId: 'alex', commander: { name: 'Atraxa' }, secondCommander: null,
    cards: [], maybeboard: [], tokens: [],
  };
  const saved = await saveDeck(db, { username: 'alex', displayName: 'Alex' }, { deck, revision: null });
  assert.equal((await deleteDeck(db, 'alex', deck.id, saved.revision)).status, 409);
  assert.equal((await readDeck(db, deck.id)).deck.name, 'Used');
});

test('deck card lookup maps legality, tokens, faces, and bulk results', async () => {
  const { fetchDeckCard, fetchDeckCollection, mapDeckCard, searchDeckTokens } = await import('./deck-cards-service.mjs');
  const raw = {
    object: 'card', id: 'print-id', oracle_id: 'oracle-id', name: 'Test', color_identity: [],
    type_line: 'Legendary Creature', cmc: 3, legalities: { commander: 'legal' }, game_changer: true,
    card_faces: [{ name: 'Front', type_line: 'Creature' }],
  };
  const urls = [];
  const mock = async (url, options) => {
    urls.push([url, options]);
    if (url.includes('/cards/collection')) return Response.json({ data: [raw], not_found: [{ name: 'Missing' }] });
    if (url.includes('/cards/search')) return Response.json({ data: [{ ...raw, name: 'Test Token', type_line: 'Token Creature', layout: 'token' }] });
    return Response.json(raw);
  };
  const { card } = await fetchDeckCard('Test', {}, mock);
  assert.equal(card.oracleId, 'oracle-id');
  assert.equal(card.isCommanderLegal, true);
  assert.equal(card.isGameChanger, true);
  assert.equal(card.manaValue, 3);
  assert.equal(mapDeckCard({ ...raw, cmc: null }).manaValue, null);
  assert.equal(card.cardFaces[0].name, 'Front');
  assert.equal((await fetchDeckCard('Test Token', { token: true }, mock)).card.isToken, true);
  assert.deepEqual((await searchDeckTokens('Test', mock)).names, ['Test Token']);
  const result = await fetchDeckCollection(['Test', 'Missing'], mock);
  assert.equal(result.cards.length, 1);
  assert.deepEqual(JSON.parse(urls.at(-1)[1].body).identifiers, [{ name: 'Test' }, { name: 'Missing' }]);
  assert.ok((await fetchDeckCollection([''], mock)).error);
});

test('Commander ban list follows Scryfall banned results and rejects invalid responses', async () => {
  const { fetchCommanderBanList } = await import('./deck-cards-service.mjs');
  const urls = [];
  const result = await fetchCommanderBanList(async (url) => {
    urls.push(new URL(url));
    const second = urls.length === 2;
    return Response.json({ has_more: !second, data: [second
      ? { name: 'Banned // Back', card_faces: [{ name: 'Banned' }, { name: 'Back' }], legalities: { commander: 'banned' } }
      : { name: 'Black Lotus', legalities: { commander: 'banned' } }] });
  });
  assert.deepEqual(result.names, ['Black Lotus', 'Banned // Back', 'Banned', 'Back']);
  assert.equal(urls[0].searchParams.get('q'), 'banned:commander');
  assert.equal(urls[1].searchParams.get('page'), '2');
  await assert.rejects(() => fetchCommanderBanList(async () =>
    Response.json({ has_more: false, data: [{ name: 'Sol Ring', legalities: { commander: 'legal' } }] })), /invalid Commander ban list/);
});

test('deck card cache reuses successful public data and preserves upstream failures', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const db = database();
  const env = {
    SESSION_SECRET: 'test-secret-with-more-than-thirty-two-bytes',
    AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([{ username: 'alex', displayName: 'Alex' }])).toString('base64url'),
    AUDIT_DB: db, GAMES_DB: db, ASSETS: { fetch: async () => new Response('asset') },
    LOGIN_RATE_LIMITER: { limit: async () => ({ success: true }) },
  };
  const call = (path, init) => worker.fetch(new Request(`https://example.test${path}`, init), env);
  const cookie = await finishLogin(call, await call('/api/auth/login', {
    method: 'POST', headers: { Origin: 'https://example.test', 'Content-Type': 'application/json', 'CF-Connecting-IP': '192.0.2.1' },
    body: JSON.stringify({ username: 'alex', password: 'commander-alex' }),
  }));
  const originalFetch = globalThis.fetch;
  const originalCaches = globalThis.caches;
  const entries = new Map();
  let requests = 0;
  try {
    globalThis.caches = { default: {
      match: async (key) => entries.get(key)?.clone(),
      put: async (key, response) => { entries.set(key, response.clone()); },
    } };
    globalThis.fetch = async (url) => {
      requests += 1;
      if (String(url).includes('Limited')) return new Response('', { status: 429 });
      if (String(url).includes('Unavailable')) return new Response('', { status: 503 });
      return Response.json({ object: 'card', name: 'Test', color_identity: [], legalities: { commander: 'legal' } });
    };
    const headers = { Cookie: cookie };
    const path = '/api/deck-cards?mode=card&name=Test';
    const first = await call(path, { headers });
    assert.equal(first.status, 200);
    assert.equal((await first.json()).card.name, 'Test');
    const second = await call(path, { headers });
    assert.equal((await second.json()).card.name, 'Test');
    assert.equal(second.headers.get('Cache-Control'), 'no-store');
    assert.equal(requests, 1);
    assert.equal([...entries.values()][0].headers.get('Cache-Control'), 'public, max-age=86400');
    assert.equal((await call(path)).status, 401);
    for (let i = 0; i < 2; i += 1) {
      const limited = await call('/api/deck-cards?mode=card&name=Limited', { headers });
      assert.equal(limited.status, 429);
      assert.equal(limited.headers.get('Retry-After'), '30');
      assert.match((await limited.json()).error, /rate-limiting/);
    }
    assert.equal(requests, 2);
    assert.equal((await call(path, { headers })).status, 200);
    const bulk = await call('/api/deck-cards', {
      method: 'POST', headers: { ...headers, Origin: 'https://example.test', 'Content-Type': 'application/json' },
      body: JSON.stringify({ names: ['Test'] }),
    });
    assert.equal(bulk.status, 429);
    assert.equal(requests, 2);
    entries.delete('https://example.test/__card_cache/scryfall-cooldown');
    const unavailable = await call('/api/deck-cards?mode=card&name=Unavailable', { headers });
    assert.equal(unavailable.status, 502);
    const details = db.sqlite.prepare("SELECT context FROM audit_event_details WHERE json_extract(context, '$.upstreamStatus') = 503").get();
    assert.equal(JSON.parse(details.context).upstreamStatus, 503);
  } finally {
    globalThis.fetch = originalFetch;
    if (originalCaches === undefined) delete globalThis.caches;
    else globalThis.caches = originalCaches;
  }
});

test('recommendation searches validate inputs, constrain legality and identity, and surface Scryfall errors', async () => {
  const { searchDeckRecommendations } = await import('./deck-cards-service.mjs');
  const { ScryfallError } = await import('./commanders-service.mjs');
  const urls = [];
  const mock = async (url, options) => {
    urls.push(new URL(url));
    assert.match(options.headers['User-Agent'], /CommanderTracker/);
    return Response.json({
      has_more: true,
      data: [
        { id: 'print', oracle_id: 'oracle', name: 'Test card', color_identity: [], legalities: { commander: 'legal' } },
        { id: 'blue', name: 'Blue card', color_identity: ['U'], legalities: { commander: 'legal' } },
        { id: 'red', name: 'Red card', color_identity: ['R'], legalities: { commander: 'legal' } },
        { id: 'banned', name: 'Banned card', color_identity: [], legalities: { commander: 'banned' } },
      ],
    });
  };
  const result = await searchDeckRecommendations('ramp', 'wu', 2, {}, mock);
  assert.equal(result.cards[0].isCommanderLegal, true);
  assert.deepEqual(result.cards.map((card) => card.name), ['Test card', 'Blue card']);
  assert.equal(result.hasMore, true);
  assert.match(urls[0].searchParams.get('q'), /game:paper f:commander id<=wu -t:land/);
  assert.equal(urls[0].searchParams.get('page'), '2');
  assert.equal(urls[0].searchParams.get('order'), 'edhrec');
  const colorless = await searchDeckRecommendations('lands', 'c', 1, {}, mock);
  assert.deepEqual(colorless.cards.map((card) => card.name), ['Test card']);
  assert.match(urls[1].searchParams.get('q'), /id<=c/);
  assert.equal((await searchDeckRecommendations('draw', 'wubrg', 20, {}, mock)).hasMore, false);
  for (const [category, identity, page] of [['__proto__', 'c', 1], ['draw', 'w id:all', 1], ['draw', '', 1], ['draw', 'uw', 1], ['draw', 'c', 21]]) {
    assert.ok((await searchDeckRecommendations(category, identity, page, {}, mock)).error);
  }
  assert.equal(urls.length, 3);
  assert.deepEqual(await searchDeckRecommendations('draw', 'c', 1, {}, async () => new Response('', { status: 404 })), { cards: [], hasMore: false });
  await assert.rejects(() => searchDeckRecommendations('draw', 'c', 1, {}, async () => new Response('', { status: 429 })), ScryfallError);
  await assert.rejects(() => searchDeckRecommendations('draw', 'c', 1, {}, async () => Response.json({})), ScryfallError);
  await assert.rejects(() => searchDeckRecommendations('draw', 'c', 1, {}, async () => Response.json({ has_more: false, data: [{ name: 'Unknown identity' }] })), ScryfallError);
});

test('recommendation price caps validate input and filter the displayed printing', async () => {
  const { searchDeckRecommendations } = await import('./deck-cards-service.mjs');
  let url;
  const mock = async (value) => {
    url = new URL(value);
    const raw = { color_identity: [], legalities: { commander: 'legal' }, image_uris: { normal: 'shown-art' } };
    return Response.json({ has_more: true, data: [
      { ...raw, name: 'Boundary', prices: { usd: '5.00' } },
      { ...raw, name: 'Over', prices: { usd: '5.01' } },
      { ...raw, name: 'Foil only', prices: { usd: null, usd_foil: '0.50' } },
      { ...raw, name: 'Unknown', prices: {} },
      { ...raw, name: 'Malformed', prices: { usd: '-1' } },
      { ...raw, name: 'Off color', color_identity: ['R'], prices: { usd: '1.00' } },
    ] });
  };
  const uncapped = await searchDeckRecommendations('draw', 'wu', 1, {}, mock);
  assert.equal(uncapped.cards.length, 5);
  assert.equal(uncapped.cards[2].priceUsd, null);
  assert.doesNotMatch(url.searchParams.get('q'), /usd<=/);
  const capped = await searchDeckRecommendations('draw', 'wu', 2, { maxPrice: '5.00' }, mock);
  assert.deepEqual(capped.cards.map((card) => [card.name, card.priceUsd]), [['Boundary', '5.00']]);
  assert.equal(capped.cards[0].imageUri, 'shown-art');
  assert.equal(capped.hasMore, true);
  assert.match(url.searchParams.get('q'), /is:nonfoil usd<=5\.00 prefer:usd-low/);
  assert.equal(url.searchParams.get('page'), '2');
  for (const price of ['', '-1', '1.001', '1000000', '1 or id:all', 'NaN']) {
    assert.ok((await searchDeckRecommendations('draw', 'c', 1, { maxPrice: price }, mock)).error);
  }
});

test('recommendation searches combine subtype with ability aliases and validate input', async () => {
  const { searchDeckRecommendations } = await import('./deck-cards-service.mjs');
  const queries = [];
  const mock = async (value) => {
    queries.push(new URL(value).searchParams.get('q'));
    return Response.json({ has_more: false, data: [] });
  };
  await searchDeckRecommendations('custom', 'rg', 1, { subtype: 'Dinosaur', ability: 'ETB' }, mock);
  assert.match(queries[0], /id<=rg.*t:"Dinosaur".*is:etb/);
  await searchDeckRecommendations('custom', 'c', 1, { ability: 'blink' }, mock);
  assert.match(queries[1], /otag:flicker/);
  await searchDeckRecommendations('draw', 'wu', 1, { subtype: 'Cat', ability: 'flying' }, mock);
  assert.match(queries[2], /t:"Cat".*o:"flying"/);
  await searchDeckRecommendations('custom', 'wu', 1, { subtype: 'Cats' }, mock);
  assert.match(queries[3], /t:"cat"/);
  for (const filters of [{}, { subtype: 'Cat or id:all' }, { subtype: '' }, { ability: 'x'.repeat(101) }, { ability: 'bad\ntext' }, { ability: 'flying" or id:all' }]) {
    assert.ok((await searchDeckRecommendations('custom', 'c', 1, filters, mock)).error);
  }
  assert.equal(queries.length, 4);
});

test('commander themes produce bounded legal searches with existing filters', async () => {
  const { searchDeckRecommendations } = await import('./deck-cards-service.mjs');
  const urls = [];
  const mock = async (value) => {
    urls.push(new URL(value));
    return Response.json({ has_more: true, data: [
      { name: 'Allowed', color_identity: [], legalities: { commander: 'legal' }, prices: { usd: '2.00' } },
      { name: 'Over budget', color_identity: [], legalities: { commander: 'legal' }, prices: { usd: '2.01' } },
      { name: 'Off-color', color_identity: ['R'], legalities: { commander: 'legal' }, prices: { usd: '1.00' } },
    ] });
  };
  const result = await searchDeckRecommendations('commander', 'c', 2, {
    commanderThemes: 'colorless-7,tokens,tribal-goblin', subtype: 'Dinosaur', ability: 'ETB',
    cardType: 'creature', minManaValue: '1', maxManaValue: '8', rarity: 'rare',
    excludeGameChangers: '1', maxPrice: '2.00', sort: 'usd',
  }, mock);
  assert.deepEqual(result.cards.map((card) => card.name), ['Allowed']);
  assert.equal(result.hasMore, true);
  assert.match(urls[0].searchParams.get('q'), /id<=c.*c:c -t:land mv>=7.*or o:token.*or t:"goblin".*t:creature.*t:"Dinosaur".*is:etb.*mv>=1.*mv<=8.*r:rare.*-is:gamechanger.*usd<=2\.00/);
  assert.equal(urls[0].searchParams.get('order'), 'usd');
  assert.equal(urls[0].searchParams.get('page'), '2');
  for (const commanderThemes of ['', 'colorless-0', 'colorless-21', 'tribal-cat or id:all', 'tokens,', Array(25).fill('tokens').join(',')]) {
    assert.ok((await searchDeckRecommendations('commander', 'c', 1, { commanderThemes }, mock)).error);
  }
  assert.ok((await searchDeckRecommendations('draw', 'c', 1, { commanderThemes: 'tokens' }, mock)).error);
  assert.equal(urls.length, 1);
});

test('recommendation filters combine safely with legality, price and pagination', async () => {
  const { searchDeckRecommendations } = await import('./deck-cards-service.mjs');
  let url;
  const mock = async (value) => {
    url = new URL(value);
    const raw = { color_identity: [], legalities: { commander: 'legal' }, prices: { usd: '1.00' } };
    return Response.json({ has_more: true, data: [
      { ...raw, name: 'Allowed', game_changer: false },
      { ...raw, name: 'Game Changer', game_changer: true },
      { ...raw, name: 'No price', prices: { usd: null } },
      { ...raw, name: 'Off-color', color_identity: ['R'] },
    ] });
  };
  const filters = { cardType: 'creature', minManaValue: '1', maxManaValue: '3.5', rarity: 'rare',
    excludeGameChangers: '1', sort: 'usd', maxPrice: '5.00' };
  const result = await searchDeckRecommendations('draw', 'wu', 2, filters, mock);
  assert.deepEqual(result.cards.map((card) => card.name), ['Allowed']);
  assert.equal(result.hasMore, true);
  assert.match(url.searchParams.get('q'), /id<=wu.*t:creature mv>=1 mv<=3\.5 r:rare -is:gamechanger is:nonfoil usd<=5\.00 prefer:usd-low/);
  assert.equal(url.searchParams.get('order'), 'usd');
  assert.equal(url.searchParams.get('dir'), 'asc');
  assert.equal(url.searchParams.get('page'), '2');
  for (const invalid of [
    { cardType: 'creature or id:all' }, { rarity: 'unknown' }, { sort: 'name' },
    { excludeGameChangers: 'false' }, { minManaValue: '-1' }, { maxManaValue: '1.001' },
    { minManaValue: '3', maxManaValue: '2' }, { minManaValue: '' },
  ]) {
    assert.ok((await searchDeckRecommendations('draw', 'c', 1, invalid, mock)).error);
  }
});

test('deck detail API enforces login, origin, ownership and optimistic updates', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const db = database();
  const env = {
    SESSION_SECRET: 'test-secret-with-more-than-thirty-two-bytes',
    AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([{ username: 'alex', displayName: 'Alex' }, { username: 'blair', displayName: 'Blair' }])).toString('base64url'),
    AUDIT_DB: db, GAMES_DB: db, ASSETS: { fetch: async () => new Response('asset') },
    LOGIN_RATE_LIMITER: { limit: async () => ({ success: true }) },
  };
  const call = (path, init) => worker.fetch(new Request(`https://example.test${path}`, init), env);
  const login = async (username) => finishLogin(call, await call('/api/auth/login', {
    method: 'POST', headers: { Origin: 'https://example.test', 'Content-Type': 'application/json', 'CF-Connecting-IP': '192.0.2.1' },
    body: JSON.stringify({ username, password: `commander-${username}` }),
  }));
  const alex = await login('alex');
  const blair = await login('blair');
  assert.equal((await call('/api/deck-cards?mode=banned')).status, 401);
  const originalFetch = globalThis.fetch;
  try {
    globalThis.fetch = async () => Response.json({
      has_more: false, data: [{ name: 'Black Lotus', legalities: { commander: 'banned' } }],
    });
    const banList = await call('/api/deck-cards?mode=banned', { headers: { Cookie: alex } });
    assert.equal(banList.status, 200);
    assert.deepEqual((await banList.json()).names, ['Black Lotus']);
  } finally {
    globalThis.fetch = originalFetch;
  }
  assert.equal((await call('/api/deck-cards?mode=recommendations&category=draw&identity=c&page=1')).status, 401);
  assert.equal((await call('/api/deck-cards?mode=recommendations&category=bad&identity=c&page=1', { headers: { Cookie: alex } })).status, 400);
  assert.equal((await call('/api/deck-cards?mode=recommendations&category=draw&identity=c&page=1&maxPrice=-1', { headers: { Cookie: alex } })).status, 400);
  assert.equal((await call('/api/deck-cards?mode=recommendations&category=draw&identity=c&page=1&sort=invalid', { headers: { Cookie: alex } })).status, 400);
  const deck = { id: 'deck-api', name: 'Test', ownerUserId: 'alex', commander: null, secondCommander: null, cards: [], maybeboard: [], tokens: [] };
  assert.equal((await call('/api/decks/detail?id=deck-api')).status, 401);
  const body = JSON.stringify({ deck, revision: null });
  assert.equal((await call('/api/decks/detail', { method: 'PUT', headers: { Cookie: alex, 'Content-Type': 'application/json' }, body })).status, 403);
  const headers = { Cookie: alex, Origin: 'https://example.test', 'Content-Type': 'application/json' };
  const saved = await (await call('/api/decks/detail', { method: 'PUT', headers, body })).json();
  const loaded = await (await call('/api/decks/detail?id=deck-api', { headers: { Cookie: blair } })).json();
  assert.equal(loaded.deck.ownerUserId, 'alex');
  assert.equal((await call('/api/decks/detail', {
    method: 'PUT', headers: { ...headers, Cookie: blair }, body: JSON.stringify({ deck, revision: saved.revision }),
  })).status, 403);
  const updated = await (await call('/api/decks/detail', {
    method: 'PUT', headers, body: JSON.stringify({ deck: { ...deck, name: 'Updated' }, revision: saved.revision }),
  })).json();
  assert.equal((await call('/api/decks/history?id=deck-api')).status, 401);
  const versions = await (await call('/api/decks/history?id=deck-api', { headers: { Cookie: alex } })).json();
  assert.equal(versions.versions[0].name, 'Test');
  const restoreBody = JSON.stringify({ id: deck.id, revision: updated.revision, version: versions.versions[0].revision });
  assert.equal((await call('/api/decks/history', { method: 'POST', headers: { ...headers, Cookie: blair }, body: restoreBody })).status, 403);
  const restoredResponse = await call('/api/decks/history', { method: 'POST', headers, body: restoreBody });
  assert.equal(restoredResponse.status, 200);
  const restoredVersion = await restoredResponse.json();
  assert.equal((await call('/api/decks/detail', {
    method: 'DELETE', headers, body: JSON.stringify({ id: deck.id, revision: restoredVersion.revision }),
  })).status, 200);
  assert.equal((await call('/api/recovery')).status, 401);
  const recovery = await (await call('/api/recovery', { headers: { Cookie: alex } })).json();
  assert.equal(recovery.decks[0].id, deck.id);
  assert.equal((await call('/api/recovery', { method: 'POST', headers: { ...headers, Cookie: blair }, body: JSON.stringify({ type: 'deck', id: deck.id }) })).status, 403);
  assert.equal((await call('/api/recovery', { method: 'POST', headers, body: JSON.stringify({ type: 'deck', id: deck.id }) })).status, 200);
  assert.equal((await call('/api/deck-cards?mode=card&name=Test')).status, 401);
});

const games = [
  {
    id: 'one', date: '2026-01-02', notes: 'First', finishOrder: ['Alex', 'Blair'],
    liveSummary: { turnNumber: 9, firstBlood: { actorPlayer: 'Alex', actorCommander: 'Atraxa', targetPlayer: 'Blair', turnNumber: 3 } },
    playerRows: [
      { player: 'Alex', commander: 'Atraxa', place: 1, kills: 2, killed: ['Blair'] },
      { player: 'Blair', commander: 'Korvold', place: 2, kills: 0, killed: [] },
    ],
  },
  { id: 'two', date: '2026-02-03', playerCommanders: [{ player: 'Blair', commander: 'Korvold' }, { player: 'Casey', commander: 'Muldrotha' }, { player: 'Dana', commander: 'Atraxa' }], finishOrder: ['Casey', 'Blair', 'Dana'] },
  { id: 'three', date: '2026-03-04', players: ['Dana', 'Alex'] },
  { id: 'bad id', date: '2026-03-05' },
];

test('backup import preserves manual records without overwriting existing entries', () => {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'commander-seed-test-'));
  const persist = path.join(directory, 'd1');
  const snapshotFile = path.join(directory, 'backup.json');
  const snapshot = {
    games: [games[0]], decks: [{
      id: 'import-deck', name: 'Imported', owner: 'Alex', ownerUserId: 'alex',
      commander: { name: 'Commander', isCommanderLegal: true }, secondCommander: null,
      cards: Array(99).fill({ name: 'Plains', isCommanderLegal: true }), maybeboard: [], tokens: [],
    }], powerLevels: {},
    deckLists: [{ id: 'link-1', owner: 'Alex', commander: 'Atraxa', deckId: '', url: 'https://example.test/deck' }],
    records: [
      { id: 'highest-life-total', manualValue: '42', manualHolder: 'Alex', manualCommander: 'Atraxa', manualDate: '2026-01-02', manualNotes: 'Manual' },
      { id: 'custom-1', isCustom: true, title: 'Custom', unit: 'wins', value: '3', holder: 'Blair', commander: '', date: '', notes: '' },
    ],
  };
  const wrangler = path.join(__dirname, 'node_modules', 'wrangler', 'bin', 'wrangler.js');
  const run = (args) => execFileSync(process.execPath, args, { cwd: __dirname, stdio: 'pipe' });
  try {
    fs.writeFileSync(snapshotFile, JSON.stringify(snapshot));
    run([wrangler, 'd1', 'execute', 'GAMES_DB', '--local', '--config', 'wrangler.auth.jsonc',
      '--persist-to', persist, '--file', 'migrations/games.sql']);
    const seedArgs = [path.join(__dirname, 'scripts', 'seed-games.cjs'), '--persist-to', persist, snapshotFile];
    run(seedArgs);
    const dbDirectory = path.join(persist, 'v3', 'd1', 'miniflare-D1DatabaseObject');
    const databaseFile = fs.readdirSync(dbDirectory).find((name) => name.endsWith('.sqlite') && name !== 'metadata.sqlite');
    assert.ok(databaseFile);
    const db = new DatabaseSync(path.join(dbDirectory, databaseFile));
    try {
      assert.deepEqual({ ...db.prepare('SELECT value, holder, notes FROM records WHERE id = ?').get('highest-life-total') },
        { value: '42', holder: 'Alex', notes: 'Manual' });
      assert.equal(db.prepare('SELECT value FROM records WHERE id = ?').get('custom-1').value, '3');
      assert.equal(db.prepare('SELECT status FROM deck_readiness WHERE deck_id = ?').get('import-deck').status, 'Ready');
      db.prepare('UPDATE records SET value = ? WHERE id = ?').run('99', 'custom-1');
    } finally {
      db.close();
    }
    run(seedArgs);
    const verified = new DatabaseSync(path.join(dbDirectory, databaseFile));
    try {
      assert.equal(verified.prepare('SELECT value FROM records WHERE id = ?').get('custom-1').value, '99');
    } finally {
      verified.close();
    }
  } finally {
    fs.rmSync(directory, { recursive: true, force: true });
  }
});

test('game records derive consistent winners, rows, kills, and first blood', async () => {
  const { buildGameRecord } = await import('./games-service.mjs');
  const first = buildGameRecord(games[0]);
  assert.equal(first.winner, 'Alex');
  assert.equal(first.totalKills, 2);
  assert.equal(first.view.endingTurn, 9);
  assert.equal(first.view.firstBlood, 'Alex (Atraxa) on Blair on turn 3');
  const second = buildGameRecord(games[1]);
  assert.deepEqual(second.rows.map((row) => row.place), [2, 1, 3]);
  assert.equal(second.winner, 'Casey');
  const third = buildGameRecord(games[2]);
  assert.equal(third.winner, 'Dana');
  assert.equal(third.view.firstBlood, 'None');
  assert.equal(buildGameRecord(games[3]), null);
});

test('game history filters, sorts, and pages on the server', async () => {
  const { buildGameRecord, listGameOptions, listGames } = await import('./games-service.mjs');
  const db = database();
  seed(db, buildGameRecord, games.slice(0, 3));
  const ids = async (query) => (await listGames(db, new URLSearchParams(query))).games.map((game) => game.id);
  assert.deepEqual(await ids(''), ['three', 'two', 'one']);
  assert.deepEqual(await ids('order=asc'), ['one', 'two', 'three']);
  assert.deepEqual(await ids('player=Alex'), ['three', 'one']);
  assert.deepEqual(await ids('commander=Atraxa&from=2026-02-01'), ['two']);
  assert.deepEqual(await ids('winner=Casey'), ['two']);
  assert.deepEqual(await ids('sort=players&order=desc'), ['two', 'three', 'one']);
  const page = await listGames(db, new URLSearchParams('limit=1&offset=1'));
  assert.equal(page.total, 3);
  assert.deepEqual(page.games.map((game) => game.id), ['two']);
  for (const invalid of ['sort=notes', 'order=up', 'limit=500', 'offset=-1', 'from=yesterday']) {
    assert.equal(await listGames(db, new URLSearchParams(invalid)), null);
  }
  const options = await listGameOptions(db);
  assert.deepEqual(options.players, ['Alex', 'Blair', 'Casey', 'Dana']);
  assert.deepEqual(options.winners, ['Alex', 'Casey', 'Dana']);
});

test('game history API requires an authenticated session', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const { buildGameRecord } = await import('./games-service.mjs');
  const db = database();
  seed(db, buildGameRecord, games.slice(0, 1));
  const env = {
    SESSION_SECRET: 'test-secret-with-more-than-thirty-two-bytes',
    AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([{ username: 'alex', displayName: 'Alex' }])).toString('base64url'),
    AUDIT_DB: db, GAMES_DB: db, ASSETS: { fetch: async () => new Response('asset') },
    LOGIN_RATE_LIMITER: { limit: async () => ({ success: true }) },
  };
  const call = (path, init) => worker.fetch(new Request(`https://example.test${path}`, init), env);
  assert.equal((await call('/api/games')).status, 401);
  assert.equal((await call('/api/games/options')).status, 401);
  const login = await call('/api/auth/login', {
    method: 'POST',
    headers: { Origin: 'https://example.test', 'Content-Type': 'application/json', 'CF-Connecting-IP': '192.0.2.1' },
    body: JSON.stringify({ username: 'alex', password: 'commander-alex' }),
  });
  const cookie = await finishLogin(call, login);
  const response = await call('/api/games?limit=5', { headers: { Cookie: cookie } });
  assert.equal(response.status, 200);
  assert.equal((await response.json()).games[0].winner, 'Alex');
  assert.equal((await call('/api/games', { method: 'PATCH', headers: { Cookie: cookie } })).status, 405);
  assert.equal((await call('/api/games', { method: 'POST', headers: { Cookie: cookie, 'Content-Type': 'application/json' }, body: '{}' })).status, 403);
  const writeHeaders = { Origin: 'https://example.test', 'Content-Type': 'application/json' };
  assert.equal((await call('/api/games', { method: 'POST', headers: writeHeaders, body: '{}' })).status, 401);
  assert.equal((await call('/api/games', { method: 'POST', headers: { ...writeHeaders, Cookie: cookie }, body: '{}' })).status, 400);
  assert.equal((await call('/api/games?limit=500', { headers: { Cookie: cookie } })).status, 400);
  const headers = { ...writeHeaders, Cookie: cookie };
  const detail = await (await call('/api/games/detail?id=one', { headers })).json();
  assert.match(detail.editRevision, /^[a-f0-9]{64}$/);
  const entry = {
    id: 'one', date: detail.date, editRevision: detail.editRevision, notes: 'First editor',
    rows: [
      { player: 'Alex', commander: 'Atraxa', place: 1, kills: 1, killed: ['Blair'] },
      { player: 'Blair', commander: 'Korvold', place: 2, kills: 0, turnKilled: 7 },
    ],
  };
  const put = (body) => call('/api/games', { method: 'PUT', headers, body: JSON.stringify(body) });
  assert.equal((await put({ ...entry, id: '' })).status, 400);
  assert.equal((await put({ ...entry, editRevision: undefined })).status, 400);
  assert.equal((await put({ ...entry, editRevision: 'bad' })).status, 400);
  assert.equal((await put(entry)).status, 200);
  const participants = db.sqlite.prepare('SELECT * FROM game_participants WHERE game_id = ? ORDER BY position').all('one');
  const conflict = await put({ ...entry, notes: 'Stale editor', rows: entry.rows.map((row) => ({ ...row, commander: 'Korvold' })) });
  assert.equal(conflict.status, 409);
  assert.match((await conflict.json()).error, /changed in another session/);
  assert.equal(JSON.parse(db.sqlite.prepare('SELECT raw FROM games WHERE id = ?').get('one').raw).notes, 'First editor');
  assert.deepEqual(db.sqlite.prepare('SELECT * FROM game_participants WHERE game_id = ? ORDER BY position').all('one'), participants);
  assert.equal((await call('/api/stats/players')).status, 401);
  const stats = await (await call('/api/stats/players', { headers: { Cookie: cookie } })).json();
  assert.equal(stats.players.find((player) => player.player === 'Alex').wins, 1);
  assert.equal((await call('/api/stats/rankings')).status, 401);
  const rankings = await (await call('/api/stats/rankings', { headers: { Cookie: cookie } })).json();
  assert.equal(rankings.players[0].rank, 1);
  const comparisonPath = '/api/stats/head-to-head?type=player&first=Alex&second=Blair';
  assert.equal((await call(comparisonPath)).status, 401);
  const comparison = await call(comparisonPath, { headers: { Cookie: cookie } });
  assert.equal(comparison.status, 200);
  const compared = await comparison.json();
  assert.ok(compared.games > 0);
  assert.equal(compared.firstWins + compared.secondWins + compared.otherWins + compared.draws, compared.games);
  assert.equal(compared.firstKills, 1);
  assert.equal(compared.secondKills, 0);
  assert.equal((await call('/api/stats/head-to-head?type=player&first=Alex&second=Alex', { headers: { Cookie: cookie } })).status, 400);
  assert.equal((await call('/api/stats/head-to-head?type=player&first=Ann-Marie&second=Ann%20Marie', { headers: { Cookie: cookie } })).status, 200);
});

test('only administrators can delete a saved game', async () => {
  const { createHmac } = require('node:crypto');
  const { default: worker } = await import('./auth-worker.mjs');
  const { buildGameRecord } = await import('./games-service.mjs');
  const db = database();
  seed(db, buildGameRecord, games.slice(0, 1));
  const salt = Buffer.alloc(16, 7);
  const password = 'private-test-password-only';
  const verifier = createHmac('sha256', salt).update('commander-admin-password-v1\0').update(password).digest('base64url');
  const env = {
    SESSION_SECRET: 'test-secret-with-more-than-thirty-two-bytes',
    AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([
      { username: 'alex', displayName: 'Alex' },
      { username: 'baily', displayName: 'Admin' },
    ])).toString('base64url'),
    ADMIN_PASSWORD_SALT: salt.toString('base64url'),
    ADMIN_PASSWORD_VERIFIER: `fast1:${verifier}`,
    AUDIT_DB: db, GAMES_DB: db, ASSETS: { fetch: async () => new Response('asset') },
    LOGIN_RATE_LIMITER: { limit: async () => ({ success: true }) },
  };
  const call = (path, init) => worker.fetch(new Request(`https://example.test${path}`, init), env);
  const login = (username, loginPassword) => call('/api/auth/login', {
    method: 'POST',
    headers: { Origin: 'https://example.test', 'Content-Type': 'application/json', 'CF-Connecting-IP': '192.0.2.1' },
    body: JSON.stringify({ username, password: loginPassword }),
  });
  const playerCookie = await finishLogin(call, await login('alex', 'commander-alex'));
  const adminLogin = await login('baily', password);
  assert.equal(adminLogin.status, 200);
  const adminCookie = adminLogin.headers.get('Set-Cookie').split(';')[0];
  const remove = (headers) => call('/api/games?id=one', { method: 'DELETE', headers });
  assert.equal((await remove({ Origin: 'https://example.test' })).status, 403);
  assert.equal((await remove({ Origin: 'https://example.test', Cookie: playerCookie })).status, 403);
  assert.equal((await remove({ Origin: 'https://other.test', Cookie: adminCookie })).status, 403);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM games WHERE id = ?').get('one').count, 1);
  assert.equal((await remove({ Origin: 'https://example.test', Cookie: adminCookie })).status, 200);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM games WHERE id = ?').get('one').count, 0);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM game_participants WHERE game_id = ?').get('one').count, 0);
  const recoveryBody = JSON.stringify({ type: 'game', id: 'one' });
  const recoveryHeaders = { Origin: 'https://example.test', 'Content-Type': 'application/json' };
  assert.equal((await call('/api/recovery', { method: 'POST', headers: { ...recoveryHeaders, Cookie: playerCookie }, body: recoveryBody })).status, 403);
  const listed = await (await call('/api/recovery', { headers: { Cookie: adminCookie } })).json();
  assert.equal(listed.games[0].id, 'one');
  assert.equal((await call('/api/recovery', { method: 'POST', headers: { ...recoveryHeaders, Cookie: adminCookie }, body: recoveryBody })).status, 200);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM game_participants WHERE game_id = ?').get('one').count, 2);
});

test('rankings rate players, order streaks, and canonicalize commanders on the server', async () => {
  const { buildGameRecord } = await import('./games-service.mjs');
  const { listRankings } = await import('./rankings-service.mjs');
  const db = database();
  seed(db, buildGameRecord, games.slice(0, 3));
  const rankings = await listRankings(db);
  assert.equal(rankings.gameCount, 3);
  assert.deepEqual(rankings.players.map((player) => player.rank), rankings.players.map((_, index) => index + 1));
  rankings.players.slice(1).forEach((player, index) => assert.ok(rankings.players[index].rating >= player.rating));
  const alex = rankings.players.find((player) => player.name === 'Alex');
  assert.equal(alex.games, 2);
  assert.equal(alex.wins, 1);
  assert.equal(alex.firstBloods, 1);
  assert.equal(alex.form.length, 2);
  assert.equal(rankings.recentWindow.games, 3);
  assert.ok(rankings.playerStreaks.every((entry) => entry.bestWinStreak >= entry.currentWinStreak));
  assert.ok(rankings.commanders.some((entry) => entry.name === 'Atraxa'));
});

test('commander stats aggregate per commander on the server', async () => {
  const { buildGameRecord } = await import('./games-service.mjs');
  const { listCommanderStats, listRankings, setCommanderPower } = await import('./rankings-service.mjs');
  const db = database();
  seed(db, buildGameRecord, games.slice(0, 3));
  assert.equal(await setCommanderPower(db, 'atraxa', 7.26), true);
  assert.equal(await setCommanderPower(db, '  ', 5), false);
  assert.equal(await setCommanderPower(db, 'Atraxa', 'high'), false);
  const { commanders } = await listCommanderStats(db);
  const atraxa = commanders.find((entry) => entry.name === 'Atraxa');
  assert.equal(atraxa.expected, 7.3);
  assert.equal(atraxa.calibratedActual, 7.3);
  assert.equal(commanders.find((entry) => entry.name !== 'Atraxa').expected, null);
  await setCommanderPower(db, 'Atraxa', null);
  assert.equal((await listCommanderStats(db)).commanders.find((entry) => entry.name === 'Atraxa').expected, null);
  assert.ok(atraxa.games >= 1);
  assert.ok(atraxa.wins <= atraxa.games);
  const expected = (await listRankings(db)).commanders;
  assert.deepEqual(commanders.map((entry) => [entry.name, entry.games, entry.wins]).sort(),
    expected.map((entry) => [entry.name, entry.games, entry.wins]).sort());
  assert.ok(commanders.every((entry) => entry.relativeActual >= 0 && entry.relativeActual <= 10));
});

test('deck library summarizes validation and commander form on the server', async () => {
  const { buildGameRecord } = await import('./games-service.mjs');
  const { buildDeckRecord, listDecks } = await import('./decks-service.mjs');
  const db = database();
  seed(db, buildGameRecord, games.slice(0, 3));
  const card = (name, extra = {}) => ({ name, colorIdentity: [], ...extra });
  const deck = buildDeckRecord({
    id: 'd1', name: 'Test', owner: 'Alex', powerLevel: 7.26, inRotation: false, updatedAt: '2026-01-01T00:00:00.000Z',
    commander: card('Atraxa', { colorIdentity: ['G', 'W'], oracleText: 'Pay {U}' }),
    cards: [card('Forest'), card('Forest'), card('Sol Ring'), card('Sol Ring', { isBanned: true })],
  });
  assert.deepEqual(deck.colorIdentity, ['W', 'U', 'G']);
  assert.equal(deck.powerLevel, 7.3);
  assert.equal(deck.duplicateCount, 1);
  assert.equal(deck.bannedCount, 1);
  assert.equal(buildDeckRecord({ name: 'No id' }), null);
  db.sqlite.prepare('INSERT INTO decks VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)').run(
    deck.id, deck.name, deck.owner, deck.commanderName, deck.commanderOracleId, JSON.stringify(deck.colorIdentity),
    deck.powerLevel, 0, deck.updatedAt, deck.commanderCount, deck.totalCards, deck.duplicateCount, deck.bannedCount,
  );
  const result = await listDecks(db);
  const [listed] = result.decks;
  assert.equal(listed.status, '5/100 cards');
  assert.equal(listed.inRotation, false);
  assert.equal(typeof listed.pointsPerGame, 'number');
  assert.equal(listed.raw, undefined);
  assert.equal(Object.hasOwn(result, 'legacyLinks'), false);
});

test('deck library readiness checks complete records, banned cards and partner color identities', async () => {
  const { saveDeck } = await import('./deck-storage-service.mjs');
  const { listDecks } = await import('./decks-service.mjs');
  const { backfillDeckReadiness } = await import('./deck-readiness-backfill.mjs');
  const db = database();
  const player = { username: 'alex', displayName: 'Alex' };
  const land = { name: 'Plains', colorIdentity: [], isCommanderLegal: true };
  const deck = (id, overrides = {}) => ({
    id, name: id, ownerUserId: 'alex', commander: { name: 'Commander', colorIdentity: ['W'], isCommanderLegal: true },
    secondCommander: null, cards: Array(99).fill(land), maybeboard: [], tokens: [], ...overrides,
  });
  const decks = [
    deck('ready'),
    deck('banned', { cards: [{ name: 'Forbidden', isBanned: true }, ...Array(98).fill(land)] }),
    deck('off-color', { cards: [{ name: 'Off color', isCommanderLegal: true, cardFaces: [{ oracleText: 'Pay {U}' }] }, ...Array(98).fill(land)] }),
    deck('partners', { secondCommander: { name: 'Partner', manaCost: '{U}', isCommanderLegal: true }, cards: [{ name: 'Blue', colorIdentity: ['U'], isCommanderLegal: true }, ...Array(97).fill(land)] }),
    deck('colorless', { commander: { name: 'Colorless', colorIdentity: [], isCommanderLegal: true } }),
    deck('colorless-illegal', { commander: { name: 'Colorless', colorIdentity: [], isCommanderLegal: true }, cards: [{ name: 'Red', manaCost: '{R}', isCommanderLegal: true }, ...Array(98).fill(land)] }),
    deck('extort', { commander: { name: 'Commander', colorIdentity: ['B'], isCommanderLegal: true, oracleText: 'Extort (You may pay {W/B}.)' },
      cards: [{ name: 'Crypt Ghast', colorIdentity: ['B'], manaCost: '{3}{B}', isCommanderLegal: true,
        oracleText: 'Extort (Whenever you cast a spell (including a copy), you may pay {W/B}.) Add {B}.' }, ...Array(98).fill(land)] }),
    deck('not-legal', { cards: [{ name: 'Un-card', isCommanderLegal: false, isBanned: false }, ...Array(98).fill(land)] }),
    deck('unknown-legality', { cards: [{ name: 'Old card' }, ...Array(98).fill(land)] }),
    deck('unknown-commander', { commander: { name: 'Old commander', colorIdentity: ['W'] } }),
    deck('incomplete'), deck('invalid'), deck('missing'),
  ];
  for (const item of decks) assert.ok((await saveDeck(db, player, { deck: item, revision: null })).revision);
  const noChunkReads = {
    prepare(sql) {
      assert.doesNotMatch(sql, /deck_detail_chunks/i);
      return db.prepare(sql);
    },
  };
  assert.equal((await listDecks(noChunkReads)).decks.find((item) => item.id === 'ready').status, 'Ready');
  db.sqlite.prepare('UPDATE decks SET color_identity = ? WHERE id = ?').run('["W","B"]', 'extort');
  db.sqlite.prepare('DELETE FROM deck_partner_commanders WHERE deck_id = ?').run('partners');
  assert.equal((await listDecks(db)).decks.find((item) => item.id === 'partners').partnerMetadataMissing, true);
  db.sqlite.prepare('UPDATE deck_details SET chunk_count = chunk_count + 1 WHERE id = ?').run('incomplete');
  db.sqlite.prepare('UPDATE deck_detail_chunks SET data = ? WHERE deck_id = ? AND position = 0').run('{', 'invalid');
  db.sqlite.prepare('DELETE FROM deck_detail_chunks WHERE deck_id = ?').run('missing');
  db.sqlite.prepare('DELETE FROM deck_details WHERE id = ?').run('missing');
  const backfill = await backfillDeckReadiness(db);
  assert.equal(backfill.unavailable, 3);
  assert.equal(backfill.changed, 0);
  const listed = (await listDecks(db)).decks;
  assert.equal(listed.find((item) => item.id === 'partners').secondCommanderName, 'Partner');
  assert.equal(listed.find((item) => item.id === 'partners').partnerMetadataMissing, false);
  assert.deepEqual(listed.find((item) => item.id === 'extort').commander.colorIdentity, ['B']);
  const statuses = Object.fromEntries(listed.map(({ id, status }) => [id, status]));
  assert.deepEqual(statuses, {
    banned: 'Banned cards found', colorless: 'Ready', 'colorless-illegal': 'Color identity violations', extort: 'Ready',
    incomplete: 'Validation unavailable', invalid: 'Validation unavailable', missing: 'Validation unavailable',
    'not-legal': 'Ready', 'off-color': 'Color identity violations', partners: 'Ready', ready: 'Ready',
    'unknown-commander': 'Ready', 'unknown-legality': 'Ready',
  });
});

test('deck readiness follows saved revisions and stale edits cannot replace it', async () => {
  const { saveDeck, deleteDeck } = await import('./deck-storage-service.mjs');
  const { listDecks } = await import('./decks-service.mjs');
  const db = database();
  const player = { username: 'alex', displayName: 'Alex' };
  const deck = {
    id: 'ready-revision', name: 'Deck', ownerUserId: 'alex', commander: { name: 'Commander', isCommanderLegal: true },
    secondCommander: null, cards: Array(99).fill({ name: 'Plains', isCommanderLegal: true }), maybeboard: [], tokens: [],
  };
  const first = await saveDeck(db, player, { deck, revision: null });
  assert.equal((await listDecks(db)).decks[0].secondCommanderName, '');
  assert.equal((await listDecks(db)).decks[0].status, 'Ready');
  const changedDeck = { ...deck, cards: [{ name: 'Un-card', isCommanderLegal: false }, ...deck.cards.slice(1)] };
  const second = await saveDeck(db, player, { deck: changedDeck, revision: first.revision });
  assert.equal((await saveDeck(db, player, { deck, revision: first.revision })).status, 409);
  assert.equal((await listDecks(db)).decks[0].status, 'Ready');
  db.sqlite.prepare("UPDATE deck_readiness SET status = 'Legality needs review' WHERE deck_id = ?").run(deck.id);
  assert.equal((await listDecks(db)).decks[0].status, 'Ready');
  db.sqlite.prepare('UPDATE deck_readiness SET revision = ? WHERE deck_id = ?').run(first.revision, deck.id);
  assert.equal((await listDecks(db)).decks[0].status, 'Validation unavailable');
  assert.equal((await deleteDeck(db, player.username, deck.id, second.revision)).ok, true);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM deck_readiness').get().count, 0);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM deck_partner_commanders').get().count, 0);
});

test('partner commander migration backfills existing decks without reading chunks during listing', async () => {
  const { saveDeck } = await import('./deck-storage-service.mjs');
  const { listDecks } = await import('./decks-service.mjs');
  const { backfillDeckReadiness } = await import('./deck-readiness-backfill.mjs');
  const db = database();
  const deck = {
    id: 'partner-deck', name: 'Partners', ownerUserId: 'alex',
    commander: { name: 'First', isCommanderLegal: true },
    secondCommander: { name: 'Second', isCommanderLegal: true },
    cards: Array(98).fill({ name: 'Plains', isCommanderLegal: true }), maybeboard: [], tokens: [],
  };
  await saveDeck(db, { username: 'alex', displayName: 'Alex' }, { deck, revision: null });
  db.sqlite.exec('DROP TABLE deck_partner_commanders');
  const migration = fs.readFileSync(path.join(__dirname, 'migrations', 'deck-partner-commanders.sql'), 'utf8');
  db.sqlite.exec(migration);
  db.sqlite.exec(migration);
  assert.equal((await listDecks(db)).decks[0].partnerMetadataMissing, true);
  assert.deepEqual(await backfillDeckReadiness(db), { updated: 1, unavailable: 0, changed: 0 });
  const listingDb = { prepare(sql) {
    assert.doesNotMatch(sql, /deck_detail_chunks/i);
    return db.prepare(sql);
  } };
  const [listed] = (await listDecks(listingDb)).decks;
  assert.equal(listed.secondCommanderName, 'Second');
  assert.equal(listed.partnerMetadataMissing, false);
});

test('readiness backfill preserves a concurrent edit and handles multi-page decks', async () => {
  const { saveDeck } = await import('./deck-storage-service.mjs');
  const { listDecks } = await import('./decks-service.mjs');
  const { backfillDeckReadiness } = await import('./deck-readiness-backfill.mjs');
  const db = database();
  const player = { username: 'alex', displayName: 'Alex' };
  const deck = {
    id: 'large', name: 'Deck', ownerUserId: 'alex',
    commander: { name: 'Commander', isCommanderLegal: true, oracleText: 'x'.repeat(220000) },
    secondCommander: null, cards: Array(99).fill({ name: 'Plains', isCommanderLegal: true }), maybeboard: [], tokens: [],
  };
  const original = await saveDeck(db, player, { deck, revision: null });
  db.sqlite.prepare('DELETE FROM deck_readiness WHERE deck_id = ?').run(deck.id);
  db.sqlite.prepare('DELETE FROM deck_partner_commanders WHERE deck_id = ?').run(deck.id);
  assert.equal((await listDecks(db)).decks[0].status, 'Validation unavailable');
  assert.deepEqual(await backfillDeckReadiness(db), { updated: 1, unavailable: 0, changed: 0 });
  assert.equal((await listDecks(db)).decks[0].status, 'Ready');

  const originalBatch = db.batch.bind(db);
  db.batch = async (statements) => {
    db.batch = originalBatch;
    const changedDeck = { ...deck, secondCommander: { name: 'New partner', isCommanderLegal: true },
      cards: [{ name: 'Un-card', isCommanderLegal: false }, ...deck.cards.slice(2)] };
    assert.ok((await saveDeck(db, player, { deck: changedDeck, revision: original.revision })).revision);
    return originalBatch(statements);
  };
  assert.deepEqual(await backfillDeckReadiness(db), { updated: 0, unavailable: 0, changed: 1 });
  assert.equal((await listDecks(db)).decks[0].status, 'Ready');
  assert.equal((await listDecks(db)).decks[0].secondCommanderName, 'New partner');
});

test('player stats aggregate wins, kills, first bloods, and rivalries on the server', async () => {
  const { buildGameRecord } = await import('./games-service.mjs');
  const { listPlayerStats } = await import('./stats-service.mjs');
  const db = database();
  seed(db, buildGameRecord, games.slice(0, 3));
  const { players } = await listPlayerStats(db);
  const byName = Object.fromEntries(players.map((player) => [player.player, player]));
  assert.deepEqual(Object.keys(byName).sort(), ['Alex', 'Blair', 'Casey', 'Dana']);
  assert.deepEqual(
    [byName.Alex.games, byName.Alex.wins, byName.Alex.winRate, byName.Alex.kills, byName.Alex.firstBloods, byName.Alex.avgWinTurn],
    [2, 1, 50, 2, 1, 9],
  );
  assert.equal(byName.Alex.victim, 'Blair');
  assert.equal(byName.Blair.nemesis, 'Alex');
  assert.equal(byName.Blair.favoriteCommander, 'Korvold');
  assert.deepEqual(byName.Alex.bestDeck, { commander: 'Atraxa', winRate: 100, games: 1 });
  assert.equal(byName.Casey.wins, 1);
  assert.equal(byName.Dana.wins, 1);
});

test('best deck uses the highest win percentage, then game count and commander name', async () => {
  const { computePlayerStats } = await import('./stats-service.mjs');
  const game = (id, commander, won) => ({
    id, date: '2026-01-01', finishOrder: won ? ['Alex', 'Blair'] : ['Blair', 'Alex'],
    playerCommanders: [{ player: 'Alex', commander }, { player: 'Blair', commander: 'Other' }],
  });
  const best = (items) => computePlayerStats(items).find((row) => row.player === 'Alex').bestDeck;
  assert.deepEqual(best([game('1', 'First', true), game('2', 'First', false), game('3', 'Better', true)]),
    { commander: 'Better', winRate: 100, games: 1 });
  assert.deepEqual(best([game('1', 'Short', true), game('2', 'Long', true), game('3', 'Long', true)]),
    { commander: 'Long', winRate: 100, games: 2 });
  assert.deepEqual(best([game('1', 'Zulu', true), game('2', 'Alpha', true)]),
    { commander: 'Alpha', winRate: 100, games: 1 });
});

test('commander builder queries Scryfall for a random commander', async () => {
  const { buildSearchQuery, fetchCommanderSelection, fetchKeywordCatalog, resetKeywordCache } = await import('./commanders-service.mjs');
  assert.equal(buildSearchQuery({ identity: 'GU', keywords: ['Flying', ' Flying ', 'Fo"o'] }), 'game:paper is:commander id=ug fo:"Flying" fo:"Fo\\"o"');
  const urls = [];
  const fetchImpl = async (url) => {
    urls.push(String(url));
    const body = String(url).includes('/catalog/')
      ? { data: ['Flying', 'Haste'] }
      : { total_cards: 2, data: [{ name: 'Atraxa', scryfall_uri: 'https://scryfall.com/a', color_identity: ['W'], image_uris: { normal: 'https://cards.scryfall.io/n.jpg' } }] };
    return Response.json(body);
  };
  const pick = await fetchCommanderSelection({ mode: 'identity', identity: 'w' }, fetchImpl, () => 0);
  assert.equal(pick.totalCards, 2);
  assert.equal(pick.card.name, 'Atraxa');
  assert.equal(pick.card.imageUri, 'https://cards.scryfall.io/n.jpg');
  assert.match(urls[0], /id%3Dw/);
  await assert.rejects(fetchCommanderSelection({ mode: 'keywords', identity: '' }, fetchImpl), /keyword/i);
  await assert.rejects(fetchCommanderSelection({ mode: 'identity', identity: 'x' }, fetchImpl), /color identity/i);
  await assert.rejects(fetchCommanderSelection({ mode: 'identity', identity: 'w' }, async () => new Response('', { status: 500 })), /500/);
  resetKeywordCache();
  assert.deepEqual((await fetchKeywordCatalog(fetchImpl)).keywordAbilities, ['Flying', 'Haste']);
});
test('keyword catalog merges lists and reminders come from card oracle text', async () => {
  const { fetchKeywordCatalog, fetchKeywordReminder, extractKeywordReminders, resetKeywordCache } = await import('./commanders-service.mjs');
  resetKeywordCache();
  const catalog = await fetchKeywordCatalog(async (url) => Response.json({ data: [String(url).split('/').pop()] }));
  assert.deepEqual(catalog, { keywordAbilities: ['keyword-abilities'], keywordActions: ['keyword-actions'], abilityWords: ['ability-words'] });
  assert.deepEqual(extractKeywordReminders('Ward {2} (Whenever this becomes the target, counter it unless you pay {2}.)\nWarden', 'Ward'), ['Whenever this becomes the target, counter it unless you pay {2}.']);
  const search = async () => Response.json({ data: [
    { oracle_text: 'Ward {1} (Pay {1} or counter.)' },
    { card_faces: [{ oracle_text: 'Ward {2} (Pay {1} or counter.)' }] },
  ] });
  assert.equal((await fetchKeywordReminder('Ward', search)).reminder, 'Pay {1} or counter.');
  assert.equal((await fetchKeywordReminder('Nothing', async () => new Response('', { status: 404 }))).reminder, '');
});
test('card rulings combine the named card with its rulings', async () => {
  const { autocompleteCardNames, fetchCardRulings } = await import('./commanders-service.mjs');
  assert.deepEqual(await autocompleteCardNames('a'), { names: [] });
  assert.deepEqual((await autocompleteCardNames('sol', async () => Response.json({ data: ['Sol Ring'] }))).names, ['Sol Ring']);
  const urls = [];
  const fetchImpl = async (url) => {
    urls.push(String(url));
    if (String(url).includes('exact=')) return new Response('', { status: 404 });
    if (String(url).includes('fuzzy=')) return Response.json({ id: 'abc', name: 'Sol Ring', set_name: 'Commander', released_at: '2021-01-01', image_uris: { normal: 'https://cards.scryfall.io/n.jpg' } });
    return Response.json({ data: [{ published_at: '2020-01-01', comment: 'Taps for mana.' }] });
  };
  const result = await fetchCardRulings('sol rng', fetchImpl);
  assert.equal(result.card.name, 'Sol Ring');
  assert.equal(result.card.setName, 'Commander');
  assert.deepEqual(result.rulings, [{ publishedAt: '2020-01-01', comment: 'Taps for mana.' }]);
  assert.match(urls.at(-1), /cards\/abc\/rulings/);
  assert.deepEqual(await fetchCardRulings('zzz', async () => new Response('', { status: 404 })), { card: null, rulings: [] });
});
test('live game storage isolates players and detects stale writes', async () => {
  const { readLiveGame, writeLiveGame } = await import('./live-game-service.mjs');
  const db = database();
  const game = {
    id: 'game-1', turnOrder: ['a', 'b'], events: [],
    players: [
      { id: 'a', name: 'Alex', commander: 'Atraxa', life: 40 },
      { id: 'b', name: 'Blair', commander: 'Korvold', life: 40 },
    ],
  };
  assert.deepEqual(await readLiveGame(db, 'alex'), { revision: null, game: null, undo: [] });
  const first = await writeLiveGame(db, 'alex', { revision: null, game, undo: [] });
  assert.ok(first.revision);
  assert.equal((await readLiveGame(db, 'blair')).game, null);
  const second = await writeLiveGame(db, 'alex', { revision: first.revision, game: { ...game, turnNumber: 2 }, undo: [game] });
  assert.ok(second.revision);
  assert.equal((await writeLiveGame(db, 'alex', { revision: first.revision, game, undo: [] })).status, 409);
  assert.equal((await readLiveGame(db, 'alex')).game.turnNumber, 2);
  assert.equal((await writeLiveGame(db, 'alex', { revision: second.revision, game: null, undo: [game] })).status, 400);
  assert.ok((await writeLiveGame(db, 'alex', { revision: second.revision, game: null, undo: [] })).revision);
  assert.equal((await readLiveGame(db, 'alex')).game, null);
});

test('live games accept at most six players', async () => {
  const { writeLiveGame, validateLiveCommanders } = await import('./live-game-service.mjs');
  const db = database();
  const players = Array.from({ length: 7 }, (_, index) => ({
    id: `p${index}`, name: `Player ${index}`, commander: 'Sol Ring', life: 37,
  }));
  const game = { id: 'six', events: [], turnOrder: players.slice(0, 6).map((player) => player.id), players: players.slice(0, 6) };
  assert.ok((await writeLiveGame(db, 'alex', { revision: null, game, undo: [] })).revision);
  assert.equal((await writeLiveGame(db, 'blair', { revision: null, game: { ...game, players }, undo: [] })).status, 400);
  const rows = players.map((player) => ({ player: player.name, commander: player.commander }));
  assert.equal((await validateLiveCommanders(db, rows, async () => { throw new Error('Unexpected lookup'); })).status, 400);
  let lookups = 0;
  assert.equal((await validateLiveCommanders(db, rows.slice(0, 6), async () => { lookups += 1; return { name: 'Sol Ring' }; })).rows.length, 6);
  assert.equal(lookups, 1);
});

test('live games verify historical commander names as exact cards', async () => {
  const { validateLiveCommanders } = await import('./live-game-service.mjs');
  const { lookupCardName, ScryfallError } = await import('./commanders-service.mjs');
  const { buildGameRecord } = await import('./games-service.mjs');
  const db = database();
  seed(db, buildGameRecord, [games[0]]);
  const lookups = [];
  const lookup = (name) => lookupCardName(name, async (url) => {
    const params = new URL(url).searchParams;
    lookups.push(params.toString());
    if (params.get('exact') === 'Atraxa') return new Response('', { status: 404 });
    if (params.get('fuzzy') === 'Atraxa') return Response.json({ object: 'card', name: "Atraxa, Praetors' Voice" });
    return Response.json({ object: 'card', name: params.get('exact') });
  });
  const invalid = await validateLiveCommanders(db, [
    { player: 'Alex', commander: 'Atraxa' }, { player: 'Blair', commander: 'Korvold' },
  ], lookup);
  assert.match(invalid.error, /Did you mean "Atraxa, Praetors' Voice"/);
  assert.ok(lookups.some((query) => query === 'exact=Atraxa'));
  const valid = await validateLiveCommanders(db, [
    { player: 'Alex', commander: "Atraxa, Praetors' Voice" }, { player: 'Blair', commander: 'Korvold' },
  ], lookup);
  assert.equal(valid.rows[0].commander, "Atraxa, Praetors' Voice");
  assert.ok(lookups.some((query) => query === 'exact=Korvold'));
  const unavailable = await validateLiveCommanders(db, [
    { player: 'Alex', commander: 'Atraxa' }, { player: 'Blair', commander: 'Korvold' },
  ], async () => { throw new ScryfallError('unavailable'); });
  assert.equal(unavailable.status, 503);
});

test('live game API requires login and same-origin writes', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const db = database();
  const env = {
    SESSION_SECRET: 'test-secret-with-more-than-thirty-two-bytes',
    AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([{ username: 'alex', displayName: 'Alex' }])).toString('base64url'),
    AUDIT_DB: db, GAMES_DB: db, ASSETS: { fetch: async () => new Response('asset') },
    LOGIN_RATE_LIMITER: { limit: async () => ({ success: true }) },
  };
  const call = (path, init) => worker.fetch(new Request(`https://example.test${path}`, init), env);
  assert.equal((await call('/api/live-game')).status, 401);
  const login = await call('/api/auth/login', {
    method: 'POST', headers: { Origin: 'https://example.test', 'Content-Type': 'application/json', 'CF-Connecting-IP': '192.0.2.1' },
    body: JSON.stringify({ username: 'alex', password: 'commander-alex' }),
  });
  const cookie = await finishLogin(call, login);
  const body = JSON.stringify({ revision: null, game: null, undo: [] });
  assert.equal((await call('/api/live-game', { method: 'PUT', headers: { Cookie: cookie, 'Content-Type': 'application/json' }, body })).status, 403);
  const response = await call('/api/live-game', { method: 'PUT', headers: { Cookie: cookie, Origin: 'https://example.test', 'Content-Type': 'application/json' }, body });
  assert.equal(response.status, 200);
  assert.ok((await response.json()).revision);
  const active = await call('/api/live-game', { headers: { Cookie: cookie } });
  assert.equal(active.headers.get('Cache-Control'), 'private, no-store');
  const invalid = await call('/api/live-game/validate', {
    method: 'POST',
    headers: { Cookie: cookie, Origin: 'https://example.test', 'Content-Type': 'application/json' },
    body: JSON.stringify({ rows: [{ player: 'Alex', commander: '' }, { player: 'Blair', commander: 'Atraxa' }] }),
  });
  assert.equal(invalid.status, 400);
});

test('live and saved game commander validation uses the catalog and falls back for suggestions', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const db = database();
  const catalog = database();
  catalog.sqlite.exec(fs.readFileSync('migrations/scryfall-catalog.sql', 'utf8'));
  const insert = catalog.sqlite.prepare('INSERT INTO scryfall_cards VALUES (?, ?, ?, ?, ?, ?, ?, ?)');
  for (const [id, name] of [['one', 'Catalog Commander One'], ['two', 'Catalog Commander Two']]) {
    const card = { object: 'card', id, name, lang: 'en', released_at: '2025-01-01' };
    insert.run(id, null, null, name, 'en', 'set', id, JSON.stringify(card));
  }
  const env = {
    SESSION_SECRET: 'test-secret-with-more-than-thirty-two-bytes',
    AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([{ username: 'alex', displayName: 'Alex' }])).toString('base64url'),
    AUDIT_DB: db, GAMES_DB: db, SCRYFALL_DB: catalog, ASSETS: { fetch: async () => new Response('asset') },
    LOGIN_RATE_LIMITER: { limit: async () => ({ success: true }) },
  };
  const call = (path, init) => worker.fetch(new Request(`https://example.test${path}`, init), env);
  const login = await call('/api/auth/login', {
    method: 'POST', headers: { Origin: 'https://example.test', 'Content-Type': 'application/json', 'CF-Connecting-IP': '192.0.2.1' },
    body: JSON.stringify({ username: 'alex', password: 'commander-alex' }),
  });
  const cookie = await finishLogin(call, login);
  const headers = { Cookie: cookie, Origin: 'https://example.test', 'Content-Type': 'application/json' };
  const rows = [
    { player: 'Alex', commander: 'catalog commander one', place: 1, kills: 1, killed: ['Blair'] },
    { player: 'Blair', commander: 'Catalog Commander Two', place: 2, kills: 0, turnKilled: 3 },
  ];
  const originalFetch = globalThis.fetch;
  const requests = [];
  globalThis.fetch = async (target) => {
    const url = new URL(target);
    requests.push(url.searchParams.toString());
    if (url.searchParams.has('exact')) return new Response('', { status: 404 });
    return Response.json({ object: 'card', name: 'Suggested Commander' });
  };
  try {
    const live = await call('/api/live-game/validate', { method: 'POST', headers, body: JSON.stringify({ rows }) });
    assert.equal(live.status, 200);
    assert.equal((await live.json()).rows[0].commander, 'Catalog Commander One');
    const saved = await call('/api/games', { method: 'POST', headers, body: JSON.stringify({ date: '2026-01-02', rows }) });
    assert.equal(saved.status, 201);
    assert.equal(requests.length, 0);
    const missing = await call('/api/live-game/validate', {
      method: 'POST', headers, body: JSON.stringify({ rows: [rows[0], { ...rows[1], commander: 'Missing' }] }),
    });
    assert.equal(missing.status, 400);
    assert.match((await missing.json()).error, /Did you mean "Suggested Commander"/);
    assert.deepEqual(requests, ['exact=Missing', 'fuzzy=Missing']);
  } finally {
    globalThis.fetch = originalFetch;
    db.sqlite.close();
    catalog.sqlite.close();
  }
});

test('finishing a live game saves history once and rejects stale revisions', async () => {
  const { writeLiveGame, readLiveGame, finishLiveGame } = await import('./live-game-service.mjs');
  const { getGame } = await import('./game-entry-service.mjs');
  const db = database();
  const active = {
    id: 'live-1', date: '2026-01-02', turnOrder: ['a', 'b'], events: [],
    players: [
      { id: 'a', name: 'Alex', commander: 'Atraxa', life: 40 },
      { id: 'b', name: 'Blair', commander: 'Korvold', life: 0 },
    ],
  };
  const stored = await writeLiveGame(db, 'alex', { revision: null, game: active, undo: [] });
  const completed = {
    id: active.id, date: active.date,
    playerRows: [
      { player: 'Alex', commander: 'Atraxa', place: 1, kills: 1, turnKilled: null, killed: ['Blair'] },
      { player: 'Blair', commander: 'Korvold', place: 2, kills: 0, turnKilled: 3, killed: [] },
    ],
    finishOrder: ['Alex', 'Blair'], liveSummary: { turnNumber: 4, recordStats: { durationMinutes: 25 } },
  };
  assert.equal((await finishLiveGame(db, 'alex', { revision: crypto.randomUUID(), game: completed })).status, 409);
  assert.equal(await getGame(db, active.id), null);
  const result = await finishLiveGame(db, 'alex', { revision: stored.revision, game: completed });
  assert.equal(result.id, active.id);
  assert.equal((await getGame(db, active.id)).liveSummary.recordStats.durationMinutes, 25);
  assert.equal((await readLiveGame(db, 'alex')).game, null);
  assert.equal((await finishLiveGame(db, 'alex', { revision: stored.revision, game: completed })).id, active.id);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM games').get().count, 1);
});

test('a live draw preserves eliminations and is reflected in history, stats, rankings and records', async () => {
  const { writeLiveGame, finishLiveGame } = await import('./live-game-service.mjs');
  const { getGame, getGameForEdit, saveGame } = await import('./game-entry-service.mjs');
  const { listGames } = await import('./games-service.mjs');
  const { computePlayerStats } = await import('./stats-service.mjs');
  const { computeRankings, computeCommanderStats } = await import('./rankings-service.mjs');
  const { computeRecords } = await import('./records-service.mjs');
  const db = database();
  const active = {
    id: 'draw-test', date: '2026-01-02', turnOrder: ['a', 'b', 'c', 'd'], events: [],
    players: [
      { id: 'a', name: 'Alex', commander: 'Atraxa', life: 15 },
      { id: 'b', name: 'Blair', commander: 'Korvold', life: 30 },
      { id: 'c', name: 'Casey', commander: 'Breya', life: 0, eliminatedAt: '2026-01-02T00:01:00Z', place: 3 },
      { id: 'd', name: 'Dana', commander: 'Muldrotha', life: 0, eliminatedAt: '2026-01-02T00:00:00Z', place: 4 },
    ],
  };
  const stored = await writeLiveGame(db, 'alex', { revision: null, game: active, undo: [] });
  const rows = [
    { player: 'Alex', commander: 'Atraxa', place: 1, kills: 0, turnKilled: null, killed: [] },
    { player: 'Blair', commander: 'Korvold', place: 1, kills: 0, turnKilled: null, killed: [] },
    { player: 'Casey', commander: 'Breya', place: 3, kills: 0, turnKilled: 5, killed: [] },
    { player: 'Dana', commander: 'Muldrotha', place: 4, kills: 0, turnKilled: 3, killed: [] },
  ];
  const completed = {
    id: active.id, date: active.date, result: 'draw', playerRows: rows,
    finishOrder: rows.map((row) => row.player), liveSummary: { turnNumber: 8, durationMinutes: 45 },
  };
  const finish = (game) => finishLiveGame(db, 'alex', { revision: stored.revision, game });
  assert.equal((await finish({ ...completed, result: undefined })).status, 400);
  assert.equal((await finish({ ...completed, playerRows: rows.map((row) => row.player === 'Casey' ? { ...row, place: 1 } : row) })).status, 400);
  assert.equal((await finish({ ...completed, finishOrder: ['Blair', 'Alex', 'Casey', 'Dana'] })).status, 400);
  assert.equal((await finish(completed)).id, active.id);
  const saved = await getGame(db, active.id);
  const history = await listGames(db, new URLSearchParams());
  assert.equal(history.games[0].result, 'draw');
  assert.equal(history.games[0].winner, '');
  const stats = computePlayerStats([saved]);
  assert.deepEqual(stats.map((row) => [row.player, row.wins, row.draws]), [
    ['Alex', 0, 1], ['Blair', 0, 1], ['Casey', 0, 0], ['Dana', 0, 0],
  ]);
  const rankings = computeRankings([saved]);
  const alex = rankings.players.find((row) => row.name === 'Alex');
  const blair = rankings.players.find((row) => row.name === 'Blair');
  assert.deepEqual([alex.wins, alex.draws, alex.pointsPerGame, alex.avgPlace, alex.form[0]], [0, 1, 4, 1.5, 'D']);
  assert.equal(alex.rating, blair.rating);
  assert.equal(rankings.players.find((row) => row.name === 'Casey').form[0], 'L');
  const commander = computeCommanderStats([saved]).commanders.find((row) => row.name === 'Atraxa');
  assert.deepEqual([commander.wins, commander.draws, commander.pointsPerGame, commander.avgPlace], [0, 1, 4, 1.5]);
  const records = computeRecords([saved], []);
  assert.equal(records.find((row) => row.key === 'earliest-turn-win').value, '');
  assert.equal(records.find((row) => row.key === 'longest-game').holder, '');
  const edited = await saveGame(db, { date: saved.date, rows, winningTurn: 8, notes: 'Updated', editRevision: (await getGameForEdit(db, saved.id)).editRevision }, { existingId: saved.id });
  assert.equal(edited.id, saved.id);
  assert.equal((await getGame(db, saved.id)).result, 'draw');
  const decisiveRows = rows.map((row) => row.player === 'Blair' ? { ...row, place: 2, turnKilled: 7 } : row);
  assert.equal((await saveGame(db, { date: saved.date, rows: decisiveRows, winningTurn: 8, editRevision: (await getGameForEdit(db, saved.id)).editRevision }, { existingId: saved.id })).id, saved.id);
  assert.equal((await getGame(db, saved.id)).result, undefined);
  assert.equal((await listGames(db, new URLSearchParams())).games[0].winner, 'Alex');
});

test('a three-way draw splits all occupied placement points', async () => {
  const { writeLiveGame, finishLiveGame } = await import('./live-game-service.mjs');
  const { computeRankings } = await import('./rankings-service.mjs');
  const db = database();
  const active = {
    id: 'three-draw', date: '2026-01-03', turnOrder: ['a', 'b', 'c'], events: [],
    players: ['Alex', 'Blair', 'Casey'].map((name, index) => ({ id: String(index), name, commander: name, life: 40 })),
  };
  const saved = await writeLiveGame(db, 'alex', { revision: null, game: active, undo: [] });
  const rows = active.players.map((player) => ({ player: player.name, commander: player.commander, place: 1, kills: 0, turnKilled: null, killed: [] }));
  const game = { id: active.id, date: active.date, result: 'draw', playerRows: rows, finishOrder: rows.map((row) => row.player) };
  assert.equal((await finishLiveGame(db, 'alex', { revision: saved.revision, game })).id, active.id);
  const standings = computeRankings([game]).players;
  for (const player of standings) {
    assert.equal(player.draws, 1);
    assert.equal(player.wins, 0);
    assert.equal(player.pointsPerGame, 10 / 3);
    assert.equal(player.avgPlace, 2);
    assert.equal(player.rating, 1500);
  }
});

test('live game completion rolls back on a history ID collision', async () => {
  const { writeLiveGame, readLiveGame, finishLiveGame } = await import('./live-game-service.mjs');
  const { buildGameRecord } = await import('./games-service.mjs');
  const db = database();
  seed(db, buildGameRecord, [games[0]]);
  const active = {
    id: 'one', date: games[0].date, turnOrder: ['a', 'b'], events: [],
    players: [
      { id: 'a', name: 'Alex', commander: 'Atraxa', life: 40 },
      { id: 'b', name: 'Blair', commander: 'Korvold', life: 0 },
    ],
  };
  const stored = await writeLiveGame(db, 'alex', { revision: null, game: active, undo: [] });
  const completed = {
    ...games[0],
    playerRows: [
      { player: 'Alex', commander: 'Atraxa', place: 1, kills: 1, turnKilled: null, killed: ['Blair'] },
      { player: 'Blair', commander: 'Korvold', place: 2, kills: 0, turnKilled: 2, killed: [] },
    ],
  };
  await assert.rejects(finishLiveGame(db, 'alex', { revision: stored.revision, game: completed }));
  assert.equal((await readLiveGame(db, 'alex')).game.id, 'one');
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS count FROM game_participants').get().count, 2);
});

test('live game schema upgrades an existing table without deleting state', () => {
  const sqlite = new DatabaseSync(':memory:');
  sqlite.exec("CREATE TABLE live_games (username TEXT PRIMARY KEY, revision TEXT NOT NULL, state TEXT NOT NULL, undo TEXT NOT NULL); INSERT INTO live_games VALUES ('alex', 'old', 'null', '[]')");
  sqlite.exec(fs.readFileSync('migrations/games.sql', 'utf8'));
  assert.equal(sqlite.prepare('SELECT revision FROM live_games WHERE username = ?').get('alex').revision, 'old');
  assert.ok(sqlite.prepare("SELECT name FROM sqlite_master WHERE name = 'live_game_completions'").get());
});

test('draft sets and server-backed results validate, persist, import once, and delete', async () => {
  const { fetchDraftSets, listDraftResults, saveDraftResult, deleteDraftResult } = await import('./drafts-service.mjs');
  const sets = await fetchDraftSets(async () => Response.json({ data: [
    { code: 'abc', name: 'Example', set_type: 'expansion', released_at: '2025-01-01', digital: false },
    { code: 'dig', name: 'Digital', set_type: 'expansion', released_at: '2025-01-01', digital: true },
    { code: 'fut', name: 'Future', set_type: 'expansion', released_at: '2099-01-01' },
    { code: 'bad', name: 'Promos', set_type: 'promo', released_at: '2025-01-01' },
  ] }), Date.parse('2026-01-01'));
  assert.deepEqual(sets, [{ code: 'abc', name: 'Example', releasedAt: '2025-01-01' }]);
  const db = database();
  const entry = { date: '2026-01-02', player: 'Alex', setCode: 'abc', setName: 'Example', wins: 2, losses: 1, ties: 0, placement: 3, colors: ['W', 'U'] };
  assert.equal(await saveDraftResult(db, { ...entry, date: '2026-02-30' }), null);
  assert.equal(await saveDraftResult(db, { ...entry, colors: ['X'] }), null);
  const id = await saveDraftResult(db, entry);
  assert.equal((await listDraftResults(db)).results[0].player, 'Alex');
  const legacy = await saveDraftResult(db, entry, { importId: 'old-id' });
  assert.equal(await saveDraftResult(db, entry, { importId: 'old-id' }), legacy);
  const withoutCode = { ...entry, setCode: '', setName: 'Historical set' };
  assert.equal(await saveDraftResult(db, withoutCode), null);
  const historical = await saveDraftResult(db, withoutCode, { importId: 'old-without-code' });
  assert.ok(historical);
  assert.equal((await listDraftResults(db)).results.find((row) => row.id === historical).setCode, '');
  assert.equal((await listDraftResults(db)).results.length, 3);
  assert.equal(await deleteDraftResult(db, id), true);
  assert.equal(await deleteDraftResult(db, id), false);
  assert.equal((await listDraftResults(db)).results.length, 2);
});

test('draft API requires login and only administrators may delete', async () => {
  const { default: worker } = await import('./auth-worker.mjs');
  const db = database();
  const env = {
    SESSION_SECRET: 'test-secret-with-more-than-thirty-two-bytes',
    AUTH_PLAYERS_BASE64: Buffer.from(JSON.stringify([{ username: 'alex', displayName: 'Alex' }])).toString('base64url'),
    AUDIT_DB: db, GAMES_DB: db, ASSETS: { fetch: async () => new Response('asset') },
    LOGIN_RATE_LIMITER: { limit: async () => ({ success: true }) },
  };
  const call = (path, init) => worker.fetch(new Request(`https://example.test${path}`, init), env);
  assert.equal((await call('/api/drafts')).status, 401);
  const login = await call('/api/auth/login', { method: 'POST', headers: { Origin: 'https://example.test', 'Content-Type': 'application/json', 'CF-Connecting-IP': '192.0.2.1' }, body: JSON.stringify({ username: 'alex', password: 'commander-alex' }) });
  const cookie = await finishLogin(call, login);
  const headers = { Cookie: cookie, Origin: 'https://example.test', 'Content-Type': 'application/json' };
  const body = JSON.stringify({ date: '2026-01-02', player: 'Alex', setCode: 'abc', setName: 'Example', wins: 2, losses: 1, ties: 0, placement: 3, colors: [] });
  assert.equal((await call('/api/drafts', { method: 'POST', headers: { Cookie: cookie, 'Content-Type': 'application/json' }, body })).status, 403);
  assert.equal((await call('/api/drafts', { method: 'POST', headers, body })).status, 201);
  assert.equal((await call('/api/drafts', { headers })).status, 200);
  assert.equal((await call('/api/drafts?id=bad', { method: 'DELETE', headers })).status, 403);
});

test('records derive from games, accept manual values, and keep the best', async () => {
  const { buildGameRecord } = await import('./games-service.mjs');
  const { listRecords, saveRecord, createCustomRecord } = await import('./records-service.mjs');
  const db = database();
  seed(db, buildGameRecord, games.filter((game) => buildGameRecord(game)));
  const byKey = (list) => Object.fromEntries(list.records.map((record) => [record.id, record]));
  let records = byKey(await listRecords(db));
  assert.equal(records['earliest-turn-win'].value, '9');
  assert.equal(records['earliest-turn-win'].holder, 'Alex');
  assert.equal(records['most-kills-one-game'].value, '2');
  assert.equal(records['longest-game'].value, '');

  assert.equal(await saveRecord(db, { id: 'earliest-turn-win', value: '5', holder: 'Casey', date: '2026-04-01' }), true);
  assert.equal(await saveRecord(db, { id: 'most-kills-one-game', value: '1', holder: 'Casey' }), true);
  assert.equal(await saveRecord(db, { id: 'longest-game', value: 'abc' }), false);
  assert.equal(await saveRecord(db, { id: 'longest-game', value: '1,000.5' }), true);
  assert.equal(await saveRecord(db, { id: 'longest-game', value: '1,00' }), false);
  assert.equal(await saveRecord(db, { id: 'longest-game', value: '12minutes' }), false);
  assert.equal(await saveRecord(db, { id: 'missing-custom', value: '1' }), false);
  records = byKey(await listRecords(db));
  assert.equal(records['earliest-turn-win'].holder, 'Casey');
  assert.equal(records['earliest-turn-win'].source, 'manual');
  assert.equal(records['most-kills-one-game'].holder, 'Alex');
  assert.equal(records['longest-game'].value, '1000.5');

  const id = await createCustomRecord(db, { title: 'Most treasures', unit: 'treasures', value: '27', holder: 'Dana' });
  assert.ok(id);
  assert.equal(await createCustomRecord(db, { title: '', value: '1' }), null);
  assert.equal(await saveRecord(db, { id, value: '30', holder: 'Dana' }), true);
  const all = (await listRecords(db)).records;
  assert.equal(all.at(-1).title, 'Most treasures');
  assert.equal(all.at(-1).value, '30');
  assert.equal(all.at(-1).isCustom, true);
});

test('longest win streak counts consecutive wins and draws break streaks', async () => {
  const { computeRecords } = await import('./records-service.mjs');
  const games = [
    { id: 'one', date: '2026-01-01', playerRows: [{ player: 'Alex', place: 1, commander: 'Atraxa' }] },
    { id: 'two', date: '2026-01-02', playerRows: [{ player: 'Alex', place: 1, commander: 'Atraxa' }] },
    { id: 'three', date: '2026-01-03', result: 'draw', playerRows: [{ player: 'Alex', place: 1, commander: 'Atraxa' }] },
    { id: 'four', date: '2026-01-04', playerRows: [{ player: 'Alex', place: 1, commander: 'Atraxa' }] },
  ];

  const record = computeRecords(games, []).find((entry) => entry.key === 'longest-win-streak');
  assert.equal(record.value, '2');
  assert.equal(record.unit, 'games');
  assert.equal(record.holder, 'Alex');
  assert.equal(record.date, '2026-01-02');
});

test('drawn-game kill credits cannot exceed actual eliminations', async () => {
  const { validateGameEntry } = await import('./game-entry-service.mjs');
  const rows = [
    { player: 'Alex', place: 1, kills: 1, turnKilled: null, killed: [] },
    { player: 'Blair', place: 1, kills: 0, turnKilled: null, killed: [] },
  ];
  assert.match(validateGameEntry(rows, { isDraw: true }), /only 0 eliminations/);
  rows[0].kills = 0;
  assert.equal(validateGameEntry(rows, { isDraw: true }), '');
  rows.push({ player: 'Casey', place: 3, kills: 0, turnKilled: 4, killed: [] });
  rows[0].kills = 1;
  assert.equal(validateGameEntry(rows, { isDraw: true }), '');
  rows[1].kills = 1;
  assert.match(validateGameEntry(rows, { isDraw: true }), /only 1 elimination/);
});

test('game entry validates, canonicalizes names, saves, and edits games', async () => {
  const { buildGameRecord, listGames } = await import('./games-service.mjs');
  const { getGame, getGameForEdit, saveGame } = await import('./game-entry-service.mjs');
  const db = database();
  seed(db, buildGameRecord, games.slice(0, 1));
  const rows = [
    { player: 'alex', commander: 'atraxa', place: '1', kills: '1', killed: ['blair'] },
    { player: 'Blair', commander: 'Korvold', place: '2', kills: '0', turnKilled: '7' },
  ];
  const input = { date: '2026-04-01', firstBloodPlayer: 'alex', firstBloodTurn: '3', winningTurn: '9', notes: ' Fun ', rows };
  const created = await saveGame(db, input, { newId: () => 'new-game' });
  assert.equal(created.id, 'new-game');
  const stored = await getGame(db, 'new-game');
  assert.equal(stored.playerRows[0].player, 'Alex');
  assert.equal(stored.playerRows[0].commander, 'Atraxa');
  assert.deepEqual(stored.playerRows[0].killed, ['Blair']);
  assert.equal(stored.liveSummary.recordStats.fastestElimination.value, 7);
  assert.equal((await listGames(db, new URLSearchParams())).total, 2);

  assert.match((await saveGame(db, { ...input, rows: [rows[0]] })).error, /at least two players/);
  assert.match((await saveGame(db, { ...input, rows: [rows[0], { ...rows[1], turnKilled: '' }] })).error, /elimination turn/);
  assert.match((await saveGame(db, { ...input, rows: [rows[0], { ...rows[1], place: '1' }] })).error, /Finish places/);
  assert.match((await saveGame(db, { ...input, date: 'soon' })).error, /valid game date/);

  const edited = await saveGame(db, { ...input, notes: 'Changed', editRevision: (await getGameForEdit(db, 'new-game')).editRevision }, { existingId: 'new-game' });
  assert.equal(edited.id, 'new-game');
  assert.equal((await getGame(db, 'new-game')).notes, 'Changed');
  assert.equal((await listGames(db, new URLSearchParams())).total, 2);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS n FROM game_participants WHERE game_id = ?').get('new-game').n, 2);
  assert.equal((await saveGame(db, input, { existingId: 'missing' })).status, 404);
  assert.match((await saveGame(db, { ...input, rows: [rows[0], { ...rows[1], commander: '' }] })).error, /Enter a commander for Blair/);
  const cards = { 'Sheoldred, the Apocalypse': 'Sheoldred, the Apocalypse' };
  const lookupCard = async (name) => cards[name] ? { name: cards[name], suggestion: '' } : { name: '', suggestion: name === 'Sheoldred' ? 'Sheoldred, the Apocalypse' : '' };
  const withNew = (commander) => ({ ...input, rows: [rows[0], { ...rows[1], commander }] });
  assert.match((await saveGame(db, withNew('Not A Card'), { lookupCard })).error, /not a recognized card/);
  assert.match((await saveGame(db, withNew('Sheoldred'), { lookupCard })).error, /Did you mean "Sheoldred, the Apocalypse"/);
  const { ScryfallError } = await import('./commanders-service.mjs');
  const down = await saveGame(db, withNew('Sheoldred, the Apocalypse'), { lookupCard: async () => { throw new ScryfallError('down'); } });
  assert.equal(down.status, 503);
  assert.equal((await saveGame(db, { ...withNew('Sheoldred, the Apocalypse'), editRevision: (await getGameForEdit(db, 'new-game')).editRevision }, { existingId: 'new-game', lookupCard })).id, 'new-game');
  assert.equal((await getGame(db, 'new-game')).playerRows[1].commander, 'Sheoldred, the Apocalypse');

  const { deleteGame } = await import('./game-entry-service.mjs');
  assert.equal(await deleteGame(db, 'new-game'), true);
  assert.equal(await deleteGame(db, 'new-game'), false);
  assert.equal((await listGames(db, new URLSearchParams())).total, 1);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS n FROM game_participants WHERE game_id = ?').get('new-game').n, 0);
});

test('a concurrent game edit or deletion between read and write cannot be overwritten', async () => {
  const { buildGameRecord } = await import('./games-service.mjs');
  const { getGame, getGameForEdit, saveGame, deleteGame } = await import('./game-entry-service.mjs');
  for (const action of ['edit', 'delete']) {
    const db = database();
    seed(db, buildGameRecord, games.slice(0, 1));
    const editRevision = (await getGameForEdit(db, 'one')).editRevision;
    const input = {
      date: '2026-01-02', editRevision, notes: 'Stale',
      rows: [
        { player: 'Alex', commander: 'Atraxa', place: 1, kills: 1, killed: ['Blair'] },
        { player: 'Blair', commander: 'Korvold', place: 2, kills: 0, turnKilled: 7 },
      ],
    };
    const originalBatch = db.batch.bind(db);
    db.batch = async (statements) => {
      db.batch = originalBatch;
      if (action === 'edit') {
        const rows = input.rows.map((row) => ({ ...row, commander: row.commander === 'Atraxa' ? 'Korvold' : 'Atraxa' }));
        assert.equal((await saveGame(db, { ...input, rows, notes: 'Concurrent' }, { existingId: 'one' })).id, 'one');
      } else {
        assert.equal(await deleteGame(db, 'one'), true);
      }
      return originalBatch(statements);
    };
    assert.equal((await saveGame(db, input, { existingId: 'one' })).status, 409);
    const current = await getGame(db, 'one');
    const participants = db.sqlite.prepare('SELECT player, commander FROM game_participants WHERE game_id = ? ORDER BY position').all('one');
    if (action === 'edit') {
      assert.equal(current.notes, 'Concurrent');
      assert.deepEqual(participants.map((row) => row.commander), ['Korvold', 'Atraxa']);
    } else {
      assert.equal(current, null);
      assert.equal(participants.length, 0);
    }
  }
});

test('editing history preserves live record statistics while updating elimination data', async () => {
  const { buildGameRecord } = await import('./games-service.mjs');
  const { getGameForEdit, saveGame } = await import('./game-entry-service.mjs');
  const { computeRecords } = await import('./records-service.mjs');
  const db = database();
  const rows = [
    { player: 'Alex', commander: 'Atraxa', place: 1, kills: 1, killed: ['Blair'], turnKilled: null },
    { player: 'Blair', commander: 'Korvold', place: 2, kills: 0, killed: [], turnKilled: 5 },
  ];
  const recordStats = {
    highestSingleHit: { value: 40, holder: 'Alex', date: '2026-01-02' },
    highestLifeTotal: { value: 70, holder: 'Blair', date: '2026-01-02' },
    fastestElimination: { value: '5', holder: 'Alex', commander: 'Atraxa', date: '2026-01-02', notes: 'Eliminated Blair.' },
  };
  const game = { id: 'live-records', date: '2026-01-02', playerRows: rows, finishOrder: ['Alex', 'Blair'],
    liveSummary: { turnNumber: 8, durationMinutes: 45, recordStats } };
  seed(db, buildGameRecord, [game]);
  const save = async (changedRows) => saveGame(db, {
    date: game.date, rows: changedRows, winningTurn: 8, notes: 'Edited',
    editRevision: (await getGameForEdit(db, game.id)).editRevision,
  }, { existingId: game.id });
  assert.equal((await save(rows)).id, game.id);
  let edited = await getGameForEdit(db, game.id);
  assert.deepEqual(edited.liveSummary.recordStats, recordStats);
  assert.equal(computeRecords([edited], []).find((record) => record.key === 'highest-damage-dealt').value, '40');
  assert.equal((await save([{ ...rows[0], kills: 0, killed: [] }, rows[1]])).id, game.id);
  edited = await getGameForEdit(db, game.id);
  assert.equal(edited.liveSummary.recordStats.fastestElimination.holder, '');
  assert.equal((await save([rows[0], { ...rows[1], turnKilled: 6 }])).id, game.id);
  edited = await getGameForEdit(db, game.id);
  assert.equal(edited.liveSummary.recordStats.highestLifeTotal.value, 70);
  assert.equal(edited.liveSummary.recordStats.fastestElimination.value, 6);
  assert.equal(edited.liveSummary.recordStats.fastestElimination.holder, '');
  assert.equal(edited.liveSummary.durationMinutes, 45);
});

test('editing a draw with no eliminations preserves unrelated live statistics', async () => {
  const { buildGameRecord } = await import('./games-service.mjs');
  const { getGameForEdit, saveGame } = await import('./game-entry-service.mjs');
  const db = database();
  const rows = [
    { player: 'Alex', commander: 'Atraxa', place: 1, kills: 0, killed: [], turnKilled: null },
    { player: 'Blair', commander: 'Korvold', place: 1, kills: 0, killed: [], turnKilled: null },
    { player: 'Casey', commander: 'Breya', place: 3, kills: 0, killed: [], turnKilled: 5 },
  ];
  const game = { id: 'draw-records', date: '2026-01-02', result: 'draw', playerRows: rows, finishOrder: rows.map((row) => row.player),
    liveSummary: { durationMinutes: 45, recordStats: { highestSingleHit: { value: 20 }, fastestElimination: { value: 5 } } } };
  seed(db, buildGameRecord, [game]);
  const editRevision = (await getGameForEdit(db, game.id)).editRevision;
  const changedRows = rows.map((row) => ({ ...row, place: 1, turnKilled: null }));
  const invalidRows = changedRows.map((row, index) => ({ ...row, kills: index === 0 ? 1 : 0 }));
  assert.match((await saveGame(db, { date: game.date, rows: invalidRows, editRevision }, { existingId: game.id })).error, /only 0 eliminations/);
  assert.equal((await getGameForEdit(db, game.id)).editRevision, editRevision);
  assert.equal((await saveGame(db, { date: game.date, rows: changedRows, editRevision }, { existingId: game.id })).id, game.id);
  const summary = (await getGameForEdit(db, game.id)).liveSummary;
  assert.equal(summary.durationMinutes, 45);
  assert.equal(summary.recordStats.highestSingleHit.value, 20);
  assert.equal(summary.recordStats.fastestElimination, null);
});
