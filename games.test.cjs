const assert = require('node:assert/strict');
const { test } = require('node:test');
const { DatabaseSync } = require('node:sqlite');
const fs = require('node:fs');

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
      for (const statement of statements) await statement.run();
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
  };
  const call = (path, init) => worker.fetch(new Request(`https://example.test${path}`, init), env);
  assert.equal((await call('/api/games')).status, 401);
  assert.equal((await call('/api/games/options')).status, 401);
  const login = await call('/api/auth/login', {
    method: 'POST',
    headers: { Origin: 'https://example.test', 'Content-Type': 'application/json' },
    body: JSON.stringify({ username: 'alex', password: 'commander-alex' }),
  });
  const cookie = login.headers.get('Set-Cookie').split(';')[0];
  const response = await call('/api/games?limit=5', { headers: { Cookie: cookie } });
  assert.equal(response.status, 200);
  assert.equal((await response.json()).games[0].winner, 'Alex');
  assert.equal((await call('/api/games', { method: 'PATCH', headers: { Cookie: cookie } })).status, 405);
  assert.equal((await call('/api/games', { method: 'POST', headers: { Cookie: cookie, 'Content-Type': 'application/json' }, body: '{}' })).status, 403);
  const writeHeaders = { Origin: 'https://example.test', 'Content-Type': 'application/json' };
  assert.equal((await call('/api/games', { method: 'POST', headers: writeHeaders, body: '{}' })).status, 401);
  assert.equal((await call('/api/games', { method: 'POST', headers: { ...writeHeaders, Cookie: cookie }, body: '{}' })).status, 400);
  assert.equal((await call('/api/games?limit=500', { headers: { Cookie: cookie } })).status, 400);
  assert.equal((await call('/api/stats/players')).status, 401);
  const stats = await (await call('/api/stats/players', { headers: { Cookie: cookie } })).json();
  assert.equal(stats.players.find((player) => player.player === 'Alex').wins, 1);
  assert.equal((await call('/api/stats/rankings')).status, 401);
  const rankings = await (await call('/api/stats/rankings', { headers: { Cookie: cookie } })).json();
  assert.equal(rankings.players[0].rank, 1);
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
  const [listed] = (await listDecks(db)).decks;
  assert.equal(listed.status, '5/100 cards');
  assert.equal(listed.inRotation, false);
  assert.equal(typeof listed.pointsPerGame, 'number');
  assert.equal(listed.raw, undefined);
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
  };
  const call = (path, init) => worker.fetch(new Request(`https://example.test${path}`, init), env);
  assert.equal((await call('/api/drafts')).status, 401);
  const login = await call('/api/auth/login', { method: 'POST', headers: { Origin: 'https://example.test', 'Content-Type': 'application/json' }, body: JSON.stringify({ username: 'alex', password: 'commander-alex' }) });
  const cookie = login.headers.get('Set-Cookie').split(';')[0];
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
  assert.equal(await saveRecord(db, { id: 'missing-custom', value: '1' }), false);
  records = byKey(await listRecords(db));
  assert.equal(records['earliest-turn-win'].holder, 'Casey');
  assert.equal(records['earliest-turn-win'].source, 'manual');
  assert.equal(records['most-kills-one-game'].holder, 'Alex');

  const id = await createCustomRecord(db, { title: 'Most treasures', unit: 'treasures', value: '27', holder: 'Dana' });
  assert.ok(id);
  assert.equal(await createCustomRecord(db, { title: '', value: '1' }), null);
  assert.equal(await saveRecord(db, { id, value: '30', holder: 'Dana' }), true);
  const all = (await listRecords(db)).records;
  assert.equal(all.at(-1).title, 'Most treasures');
  assert.equal(all.at(-1).value, '30');
  assert.equal(all.at(-1).isCustom, true);
});
test('game entry validates, canonicalizes names, saves, and edits games', async () => {
  const { buildGameRecord, listGames } = await import('./games-service.mjs');
  const { getGame, saveGame } = await import('./game-entry-service.mjs');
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

  const edited = await saveGame(db, { ...input, notes: 'Changed' }, { existingId: 'new-game' });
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
  assert.equal((await saveGame(db, withNew('Sheoldred, the Apocalypse'), { existingId: 'new-game', lookupCard })).id, 'new-game');
  assert.equal((await getGame(db, 'new-game')).playerRows[1].commander, 'Sheoldred, the Apocalypse');

  const { deleteGame } = await import('./game-entry-service.mjs');
  assert.equal(await deleteGame(db, 'new-game'), true);
  assert.equal(await deleteGame(db, 'new-game'), false);
  assert.equal((await listGames(db, new URLSearchParams())).total, 1);
  assert.equal(db.sqlite.prepare('SELECT COUNT(*) AS n FROM game_participants WHERE game_id = ?').get('new-game').n, 0);
});
