import { buildGameRecord } from './games-service.mjs';
import { verifyCommanders } from './game-entry-service.mjs';
import { lookupCardName } from './commanders-service.mjs';
import { catalogCardName } from './scryfall-catalog-service.mjs';

const MAX_PLAYERS = 6;
const MAX_UNDO = 50;

function isGame(value) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  if (typeof value.id !== 'string' || !/^[a-zA-Z0-9_-]{1,100}$/.test(value.id)) return false;
  if (!Array.isArray(value.players) || value.players.length < 2 || value.players.length > MAX_PLAYERS) return false;
  if (!Array.isArray(value.events) || !Array.isArray(value.turnOrder)) return false;
  return value.players.every((player) => player && typeof player.id === 'string'
    && typeof player.name === 'string' && typeof player.commander === 'string'
    && Number.isFinite(player.life));
}

export async function readLiveGame(db, username) {
  const row = await db.prepare('SELECT revision, state, undo FROM live_games WHERE username = ?')
    .bind(username).first();
  return row ? { revision: row.revision, game: JSON.parse(row.state), undo: JSON.parse(row.undo) }
    : { revision: null, game: null, undo: [] };
}

export async function writeLiveGame(db, username, input) {
  if (!input || typeof input !== 'object' || Array.isArray(input)
    || (input.revision !== null && (typeof input.revision !== 'string' || !/^[a-f0-9-]{36}$/i.test(input.revision)))
    || (input.game !== null && !isGame(input.game))
    || !Array.isArray(input.undo) || input.undo.length > MAX_UNDO
    || input.undo.some((game) => !isGame(game))
    || (input.game === null && input.undo.length)) {
    return { error: 'Invalid live game state.', status: 400 };
  }
  const revision = crypto.randomUUID();
  const state = JSON.stringify(input.game);
  const undo = JSON.stringify(input.undo);
  const result = input.revision === null
    ? await db.prepare('INSERT OR IGNORE INTO live_games (username, revision, state, undo) VALUES (?, ?, ?, ?)')
      .bind(username, revision, state, undo).run()
    : await db.prepare('UPDATE live_games SET revision = ?, state = ?, undo = ? WHERE username = ? AND revision = ?')
      .bind(revision, state, undo, username, input.revision).run();
  if ((result.meta?.changes ?? result.changes ?? 0) !== 1) {
    return { error: 'This live game was changed in another session. Reload before continuing.', status: 409 };
  }
  return { revision };
}

export async function validateLiveCommanders(db, input, lookupCard, catalogDb) {
  if (!Array.isArray(input) || input.length < 2 || input.length > MAX_PLAYERS) {
    return { error: `Add between 2 and ${MAX_PLAYERS} players.`, status: 400 };
  }
  const rows = input.map((row) => ({
    player: typeof row?.player === 'string' ? row.player.trim() : '',
    commander: typeof row?.commander === 'string' ? row.commander.trim() : '',
  }));
  if (rows.some((row) => !row.player || row.player.length > 100 || row.commander.length > 150)) {
    return { error: 'Enter valid player and commander names.', status: 400 };
  }
  if (new Set(rows.map((row) => row.player.toLowerCase())).size !== rows.length) {
    return { error: 'Player names must be unique.', status: 400 };
  }
  let firstRequest = true;
  const rateLimitedFetch = async (...args) => {
    if (!firstRequest) await new Promise((resolve) => setTimeout(resolve, 500));
    firstRequest = false;
    return fetch(...args);
  };
  const fallback = lookupCard || ((name) => lookupCardName(name, rateLimitedFetch));
  const lookup = catalogDb ? async (name) => (await catalogCardName(catalogDb, name)) || fallback(name) : fallback;
  const error = await verifyCommanders(rows, [], lookup);
  return error || { rows };
}

export async function finishLiveGame(db, username, input) {
  if (!input || typeof input.revision !== 'string' || !input.game || typeof input.game !== 'object') {
    return { error: 'Invalid completed game.', status: 400 };
  }
  const current = await db.prepare('SELECT revision, state FROM live_games WHERE username = ?')
    .bind(username).first();
  if (!current) return { error: 'Live game not found.', status: 404 };
  const active = JSON.parse(current.state);
  if (!active) {
    const completed = await db.prepare('SELECT game_id FROM live_game_completions WHERE username = ? AND game_id = ?')
      .bind(username, input.game.id).first();
    if (completed) return { id: completed.game_id, revision: current.revision };
  }
  if (current.revision !== input.revision) {
    return { error: 'This live game was changed in another session. Reload before continuing.', status: 409 };
  }
  const game = buildGameRecord(input.game);
  const rows = input.game.playerRows;
  const players = active?.players;
  const isDraw = input.game.result === 'draw';
  const validRows = Array.isArray(rows) && Array.isArray(players) && rows.length === players.length
    && rows.every((row) => row && typeof row.player === 'string' && typeof row.commander === 'string'
      && players.some((player) => player.name === row.player && player.commander === row.commander)
      && Number.isSafeInteger(row.place) && row.place >= 1 && row.place <= rows.length
      && Number.isSafeInteger(row.kills) && row.kills >= 0 && row.kills < rows.length
      && (row.turnKilled === null || (Number.isSafeInteger(row.turnKilled) && row.turnKilled > 0))
      && Array.isArray(row.killed));
  if (!game || !active || game.id !== active.id || game.date !== active.date || !validRows
    || new Set(rows.map((row) => row.player)).size !== rows.length
    || !Array.isArray(input.game.finishOrder) || input.game.finishOrder.length !== rows.length
    || (input.game.result !== undefined && input.game.result !== 'draw')
    || (isDraw
      ? (() => {
        const alive = players.filter((player) => !player.eliminatedAt);
        const sorted = rows.slice().sort((a, b) => a.place - b.place);
        return alive.length < 2
          || sorted.some((row, index) => row.place !== (index < alive.length ? 1 : index + 1))
          || alive.some((player) => !rows.some((row) => row.player === player.name && row.place === 1 && row.turnKilled === null))
          || players.some((player) => player.eliminatedAt && !rows.some((row) => row.player === player.name && row.place === player.place))
          || input.game.finishOrder.some((name, index) => sorted[index].player !== name);
      })()
      : new Set(rows.map((row) => row.place)).size !== rows.length
        || input.game.finishOrder.some((name, index) => rows.find((row) => row.place === index + 1)?.player !== name))) {
    return { error: 'Invalid completed game.', status: 400 };
  }
  const revision = crypto.randomUUID();
  const guard = 'EXISTS (SELECT 1 FROM live_games WHERE username = ? AND revision = ?)';
  const statements = [
    db.prepare(`INSERT INTO games (id, date, winner, player_count, total_kills, view, raw) SELECT ?, ?, ?, ?, ?, ?, ? WHERE ${guard}`)
      .bind(game.id, game.date, game.winner, game.playerCount, game.totalKills, JSON.stringify(game.view), JSON.stringify(game.raw), username, input.revision),
    ...game.rows.map((row, position) => db.prepare(`INSERT INTO game_participants (game_id, position, player, commander) SELECT ?, ?, ?, ? WHERE ${guard}`)
      .bind(game.id, position, row.player, row.commander, username, input.revision)),
    db.prepare(`INSERT INTO live_game_completions (username, game_id) SELECT ?, ? WHERE ${guard}`)
      .bind(username, game.id, username, input.revision),
    db.prepare('UPDATE live_games SET revision = ?, state = ?, undo = ? WHERE username = ? AND revision = ?')
      .bind(revision, 'null', '[]', username, input.revision),
  ];
  const results = await db.batch(statements);
  const update = results[results.length - 1];
  if ((update.meta?.changes ?? update.changes ?? 0) !== 1) {
    return { error: 'This live game was changed in another session. Reload before continuing.', status: 409 };
  }
  return { id: game.id, revision };
}
