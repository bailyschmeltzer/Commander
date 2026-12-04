const SORT_COLUMNS = {
  date: 'date',
  winner: 'winner COLLATE NOCASE',
  players: 'player_count',
  totalKills: 'total_kills',
};
const DEFAULT_LIMIT = 20;
const MAX_LIMIT = 50;

function text(value) {
  return typeof value === 'string' ? value.trim().replace(/\s+/g, ' ') : '';
}

function positiveInteger(value) {
  return Number.isInteger(value) && value > 0 ? value : null;
}

function rowsFromGame(game) {
  if (Array.isArray(game.playerRows) && game.playerRows.length) {
    return game.playerRows.map((row) => ({
      player: text(row?.player),
      commander: text(row?.commander),
      place: positiveInteger(row?.place),
      kills: Number.isFinite(row?.kills) ? row.kills : 0,
      killed: (Array.isArray(row?.killed) ? row.killed : []).map(text).filter(Boolean),
    }));
  }
  const finishOrder = Array.isArray(game.finishOrder) ? game.finishOrder : [];
  const entries = Array.isArray(game.playerCommanders) && game.playerCommanders.length
    ? game.playerCommanders
    : (Array.isArray(game.players) ? game.players.map((player) => ({ player })) : []);
  return entries.map((entry) => ({
    player: text(entry?.player),
    commander: text(entry?.commander),
    place: positiveInteger(entry?.place) ?? (finishOrder.indexOf(entry?.player) + 1 || null),
    kills: Number.isFinite(entry?.kills) ? entry.kills : 0,
    killed: (Array.isArray(entry?.killed) ? entry.killed : []).map(text).filter(Boolean),
  }));
}

function firstBloodLabel(game) {
  const firstBlood = game.liveSummary?.firstBlood;
  const actor = text(firstBlood?.actorPlayer);
  if (!actor) return 'None';
  const commander = text(firstBlood.actorCommander);
  const target = text(firstBlood.targetPlayer);
  const turn = positiveInteger(firstBlood.turnNumber);
  return `${actor}${commander ? ` (${commander})` : ''}${target ? ` on ${target}` : ''}${turn ? ` on turn ${turn}` : ''}`;
}

export function buildGameRecord(game) {
  const id = text(game?.id);
  const date = text(game?.date);
  if (!id || !/^[A-Za-z0-9_-]{1,100}$/.test(id) || !/^\d{4}-\d{2}-\d{2}$/.test(date)) return null;
  const rows = rowsFromGame(game);
  const isDraw = game.result === 'draw';
  const winner = isDraw ? '' : text(Array.isArray(game.finishOrder) ? game.finishOrder[0] : '')
    || rows.find((row) => row.place === 1)?.player
    || rows[0]?.player
    || '';
  const totalKills = rows.reduce((sum, row) => sum + row.kills, 0);
  return {
    id, date, winner, playerCount: rows.length, totalKills, rows,
    view: {
      id, date, winner, totalKills, result: isDraw ? 'draw' : 'win',
      notes: typeof game.notes === 'string' ? game.notes : '',
      endingTurn: positiveInteger(game.liveSummary?.turnNumber),
      firstBlood: firstBloodLabel(game),
      rows,
    },
    raw: game,
  };
}

function readFilters(search) {
  const sort = search.get('sort') || 'date';
  const order = search.get('order') || 'desc';
  const limit = Number(search.get('limit') || DEFAULT_LIMIT);
  const offset = Number(search.get('offset') || '0');
  const filters = {
    from: search.get('from') || '',
    to: search.get('to') || '',
    winner: text(search.get('winner')).slice(0, 100),
    player: text(search.get('player')).slice(0, 100),
    commander: text(search.get('commander')).slice(0, 150),
  };
  if (!Object.hasOwn(SORT_COLUMNS, sort) || !['asc', 'desc'].includes(order)
    || !Number.isSafeInteger(limit) || limit < 1 || limit > MAX_LIMIT
    || !Number.isSafeInteger(offset) || offset < 0 || offset > 100000
    || (filters.from && !/^\d{4}-\d{2}-\d{2}$/.test(filters.from))
    || (filters.to && !/^\d{4}-\d{2}-\d{2}$/.test(filters.to))) return null;
  return { sort, order, limit, offset, filters };
}

export async function listGames(db, search) {
  const query = readFilters(search);
  if (!query) return null;
  const { filters } = query;
  const where = `WHERE (?1 = '' OR date >= ?1) AND (?2 = '' OR date <= ?2)
    AND (?3 = '' OR winner = ?3)
    AND (?4 = '' OR EXISTS (SELECT 1 FROM game_participants p WHERE p.game_id = games.id AND p.player = ?4))
    AND (?5 = '' OR EXISTS (SELECT 1 FROM game_participants p WHERE p.game_id = games.id AND p.commander = ?5))`;
  const params = [filters.from, filters.to, filters.winner, filters.player, filters.commander];
  const direction = query.order === 'asc' ? 'ASC' : 'DESC';
  const orderBy = query.sort === 'date'
    ? `date ${direction}, id`
    : `${SORT_COLUMNS[query.sort]} ${direction}, date DESC, id`;
  const [count, rows] = await Promise.all([
    db.prepare(`SELECT COUNT(*) AS total FROM games ${where}`).bind(...params).first(),
    db.prepare(`SELECT view FROM games ${where} ORDER BY ${orderBy} LIMIT ?6 OFFSET ?7`)
      .bind(...params, query.limit, query.offset).all(),
  ]);
  return {
    games: rows.results.map((row) => JSON.parse(row.view)),
    total: count.total, offset: query.offset, limit: query.limit,
  };
}

export async function listGameOptions(db) {
  const [winners, players, commanders] = await Promise.all([
    db.prepare("SELECT DISTINCT winner AS value FROM games WHERE winner <> '' ORDER BY winner COLLATE NOCASE").all(),
    db.prepare("SELECT DISTINCT player AS value FROM game_participants WHERE player <> '' ORDER BY player COLLATE NOCASE").all(),
    db.prepare("SELECT DISTINCT commander AS value FROM game_participants WHERE commander <> '' ORDER BY commander COLLATE NOCASE").all(),
  ]);
  const values = (result) => result.results.map((row) => row.value);
  return { winners: values(winners), players: values(players), commanders: values(commanders) };
}
