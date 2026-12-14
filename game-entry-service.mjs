import { buildGameRecord, listGameOptions } from './games-service.mjs';
import { ScryfallError, lookupCardName } from './commanders-service.mjs';

const MAX_PLAYERS = 12;

// Commanders already in saved games are trusted; anything new must be a real card on Scryfall.
export async function verifyCommanders(rows, knownCommanders, lookupCard) {
  const known = new Set(knownCommanders.map((name) => name.toLowerCase()));
  const resolved = new Map();
  for (const row of rows) {
    if (!row.commander) return { error: `Enter a commander for ${row.player}.` };
    const key = row.commander.toLowerCase();
    if (known.has(key)) continue;
    if (!resolved.has(key)) {
      let result;
      try {
        result = await lookupCard(row.commander);
      } catch (error) {
        if (!(error instanceof ScryfallError)) throw error;
        return { error: 'Commander names could not be verified right now. Try again in a moment.', status: 503 };
      }
      resolved.set(key, result);
    }
    const match = resolved.get(key);
    if (!match.name) {
      return { error: match.suggestion
        ? `"${row.commander}" is not a card. Did you mean "${match.suggestion}"?`
        : `"${row.commander}" is not a recognized card. Enter the exact commander name.` };
    }
    row.commander = match.name;
  }
  return null;
}

function text(value, limit) {
  const cleaned = typeof value === 'string' ? value.trim().replace(/\s+/g, ' ') : '';
  return limit ? cleaned.slice(0, limit) : cleaned;
}

function optionalInteger(value, minimum) {
  if (value === null || value === undefined || value === '') return { value: null };
  const number = typeof value === 'number' ? value : Number(String(value).trim());
  return Number.isInteger(number) && number >= minimum && number <= 10000 ? { value: number } : { invalid: true };
}

function canonicalizer(values) {
  const known = new Map();
  values.forEach((value) => { if (!known.has(value.toLowerCase())) known.set(value.toLowerCase(), value); });
  return (value) => known.get(value.toLowerCase()) || value;
}

function parseRows(input, canonicalPlayer, canonicalCommander) {
  if (!Array.isArray(input) || input.length > MAX_PLAYERS) return { error: `Add between 2 and ${MAX_PLAYERS} players.` };
  const rows = [];
  for (const entry of input) {
    const player = canonicalPlayer(text(entry?.player, 100));
    if (!player) continue;
    const place = optionalInteger(entry.place, 1);
    const kills = optionalInteger(entry.kills, 0);
    const turnKilled = optionalInteger(entry.turnKilled, 1);
    if (place.invalid) return { error: `Place for ${player} must be a whole number greater than 0.` };
    if (kills.invalid) return { error: `Kills for ${player} must be a whole number 0 or greater.` };
    if (turnKilled.invalid) return { error: `Turn killed for ${player} must be a whole number greater than 0.` };
    const killed = (Array.isArray(entry.killed) ? entry.killed : []).map((name) => text(name, 100)).filter(Boolean);
    rows.push({
      player, commander: canonicalCommander(text(entry.commander, 150)),
      place: place.value, kills: kills.value ?? 0, turnKilled: turnKilled.value, killed,
    });
  }
  return { rows };
}

export function validateGameEntry(rows, { firstBloodPlayer, firstBloodTurn, winningTurn, isDraw = false }) {
  if (rows.length < 2) return 'Please add at least two players before saving a game.';
  const byName = new Map();
  for (const row of rows) {
    const key = row.player.toLowerCase();
    if (byName.has(key)) return `Player names must be unique within a game. Duplicate entry: ${row.player}.`;
    byName.set(key, row);
  }
  if (!rows.every((row) => row.place !== null)) return 'Enter a finish place for every player before saving the game.';
  const places = rows.map((row) => row.place).sort((a, b) => a - b);
  const tied = isDraw ? places.filter((place) => place === 1).length : 1;
  if ((isDraw && tied < 2) || places.some((place, index) => place !== (index < tied ? 1 : index + 1))) {
    return `Finish places must ${isDraw ? 'tie for first, then ' : 'be unique and '}run through ${rows.length}.`;
  }
  if (firstBloodPlayer && !byName.has(firstBloodPlayer.toLowerCase())) return 'First blood must match one of the players in this game.';
  if (firstBloodTurn && !firstBloodPlayer) return 'Enter the player who got first blood before adding a first blood turn.';
  if (firstBloodTurn && winningTurn && firstBloodTurn > winningTurn) return 'First blood turn cannot be later than the ending turn.';
  const eliminated = rows.filter((row) => row.place !== 1).sort((a, b) => b.place - a.place);
  for (const row of eliminated) {
    if (row.turnKilled === null) return `${row.player} finished in place ${row.place} and must have an elimination turn.`;
  }
  for (let index = 1; index < eliminated.length; index += 1) {
    if (eliminated[index].turnKilled < eliminated[index - 1].turnKilled) {
      return `${eliminated[index].player} finished ahead of ${eliminated[index - 1].player} but is marked eliminated earlier.`;
    }
  }
  if (winningTurn && eliminated.some((row) => row.turnKilled > winningTurn)) return 'Ending turn cannot be earlier than any recorded elimination turn.';
  if (firstBloodPlayer && firstBloodTurn) {
    const row = byName.get(firstBloodPlayer.toLowerCase());
    if (row.turnKilled !== null && firstBloodTurn > row.turnKilled) {
      return `${firstBloodPlayer} cannot be credited with first blood on turn ${firstBloodTurn} after dying on turn ${row.turnKilled}.`;
    }
  }
  const victimToKiller = new Map();
  let totalKills = 0;
  for (const row of rows) {
    if (row.kills > rows.length - 1) return `${row.player} cannot record more kills than there were opponents in the game.`;
    if (row.kills > rows.length - row.place) return `${row.player} cannot record ${row.kills} kills from place ${row.place}.`;
    if (row.place === rows.length && row.kills > 0) return `${row.player} finished last and must have 0 kills.`;
    if (row.place === 1 && row.turnKilled !== null) return `${row.player} is marked as the winner and cannot also have an elimination turn.`;
    const seen = new Set();
    for (const victim of row.killed) {
      const key = victim.toLowerCase();
      const victimRow = byName.get(key);
      if (key === row.player.toLowerCase()) return `${row.player} cannot list themselves in the killed field.`;
      if (!victimRow) return `${row.player} lists ${victim} as killed, but that player is not in this game.`;
      if (victimToKiller.has(key)) return `${victim} is already credited as a kill for ${victimToKiller.get(key)}.`;
      if (victimRow.place <= row.place) return `${row.player} cannot be credited with killing ${victim} because ${victim} finished ahead of them.`;
      if (row.turnKilled !== null && victimRow.turnKilled !== null && victimRow.turnKilled > row.turnKilled) {
        return `${row.player} cannot be credited with killing ${victim} on turn ${victimRow.turnKilled} after dying on turn ${row.turnKilled}.`;
      }
      if (seen.has(key)) return `${row.player} lists ${victim} more than once in the killed field.`;
      seen.add(key);
      victimToKiller.set(key, row.player);
    }
    if (row.killed.length > row.kills) return `${row.player} lists more killed players than their kill total.`;
    totalKills += row.kills;
  }
  if (totalKills > eliminated.length) return `This game has ${totalKills} credited kills, but only ${eliminated.length} elimination${eliminated.length === 1 ? ' was' : 's were'} possible.`;
  return '';
}

function fastestElimination(rows) {
  return (Array.isArray(rows) ? rows : []).filter((row) => typeof row?.player === 'string' && Number.isInteger(row.turnKilled) && row.turnKilled > 0)
    .sort((a, b) => a.turnKilled - b.turnKilled || a.player.localeCompare(b.player))[0];
}

function creditedEliminator(rows, player) {
  return (Array.isArray(rows) ? rows : []).find((row) =>
    Array.isArray(row?.killed) && row.killed.some((name) => String(name).toLowerCase() === player.toLowerCase()));
}

function buildLiveSummary(rows, date, firstBloodPlayer, firstBloodTurn, winningTurn, existingGame) {
  const existing = existingGame?.liveSummary;
  const fastest = fastestElimination(rows);
  const previousFastest = fastestElimination(existingGame?.playerRows);
  const recordStats = existing?.recordStats && typeof existing.recordStats === 'object'
    ? { ...existing.recordStats } : {};
  const previousKiller = previousFastest && creditedEliminator(existingGame.playerRows, previousFastest.player);
  const currentKiller = fastest && creditedEliminator(rows, fastest.player);
  const holder = recordStats.fastestElimination?.holder;
  const previousHolder = Array.isArray(existingGame?.playerRows) ? existingGame.playerRows.find((row) => row?.player === holder) : null;
  const currentHolder = rows.find((row) => row.player === holder);
  if (fastest && !(previousFastest?.player === fastest.player && previousFastest.turnKilled === fastest.turnKilled
    && existingGame.date === date && Number(recordStats.fastestElimination?.value) === fastest.turnKilled
    && previousKiller?.player === currentKiller?.player && previousKiller?.commander === currentKiller?.commander
    && (!holder || (previousHolder && currentHolder && previousHolder.commander === currentHolder.commander)))) {
    recordStats.fastestElimination = {
      value: fastest.turnKilled, holder: '', commander: '', date, notes: `${fastest.player} was eliminated on turn ${fastest.turnKilled}.`,
    };
  } else if (!fastest && previousFastest) {
    recordStats.fastestElimination = null;
  }
  const hasRecordStats = Object.keys(recordStats).length > 0;
  if (!firstBloodPlayer && !winningTurn && !hasRecordStats && !existing) return null;
  const previous = existing?.firstBlood;
  const actor = rows.find((row) => row.player === firstBloodPlayer);
  return {
    ...(existing && typeof existing === 'object' ? existing : {}),
    firstBlood: firstBloodPlayer
      ? { ...previous, actorPlayer: firstBloodPlayer, actorCommander: actor?.commander || '', targetPlayer: previous?.targetPlayer || '', turnNumber: firstBloodTurn }
      : null,
    recordStats: hasRecordStats ? recordStats : null,
    turnNumber: winningTurn,
  };
}

async function getGameRow(db, id) {
  return typeof id === 'string' && /^[A-Za-z0-9_-]{1,100}$/.test(id)
    ? await db.prepare('SELECT raw FROM games WHERE id = ?1').bind(id).first()
    : null;
}

async function gameRevision(raw) {
  const hash = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(raw));
  return Array.from(new Uint8Array(hash), (byte) => byte.toString(16).padStart(2, '0')).join('');
}

export async function getGame(db, id) {
  const row = await getGameRow(db, id);
  return row ? JSON.parse(row.raw) : null;
}

export async function getGameForEdit(db, id) {
  const row = await getGameRow(db, id);
  return row ? { ...JSON.parse(row.raw), editRevision: await gameRevision(row.raw) } : null;
}

export async function deleteGame(db, id) {
  if (typeof id !== 'string' || !/^[A-Za-z0-9_-]{1,100}$/.test(id)) return false;
  const deletedAt = new Date();
  const deletionId = crypto.randomUUID();
  const results = await db.batch([
    db.prepare(`INSERT OR IGNORE INTO deleted_games
      (id, deletion_id, deleted_at, expires_at, date, winner, player_count, total_kills, view, raw)
      SELECT id, ?, ?, ?, date, winner, player_count, total_kills, view, raw FROM games WHERE id = ?`)
      .bind(deletionId, deletedAt.toISOString(), new Date(deletedAt.getTime() + 90 * 86400000).toISOString(), id),
    db.prepare(`DELETE FROM game_participants WHERE game_id = ? AND EXISTS
      (SELECT 1 FROM deleted_games WHERE id = ? AND deletion_id = ?)`).bind(id, id, deletionId),
    db.prepare(`DELETE FROM games WHERE id = ? AND EXISTS
      (SELECT 1 FROM deleted_games WHERE id = ? AND deletion_id = ?)`).bind(id, id, deletionId),
  ]);
  return (results[0].meta?.changes ?? results[0].changes ?? 0) === 1;
}

export async function listDeletedGames(db) {
  const { results } = await db.prepare(`SELECT id, deleted_at, expires_at, date, winner
    FROM deleted_games WHERE expires_at > ? ORDER BY deleted_at DESC`).bind(new Date().toISOString()).all();
  return { games: results };
}

export async function restoreDeletedGame(db, id) {
  if (typeof id !== 'string' || !/^[A-Za-z0-9_-]{1,100}$/.test(id)) return { error: 'Invalid game ID.', status: 400 };
  const now = new Date().toISOString();
  const row = await db.prepare('SELECT deletion_id, raw FROM deleted_games WHERE id = ? AND expires_at > ?').bind(id, now).first();
  if (!row) return { error: 'Deleted game not found or recovery period expired.', status: 404 };
  const game = buildGameRecord(JSON.parse(row.raw));
  if (!game || game.id !== id) return { error: 'Deleted game data is invalid.', status: 409 };
  const token = crypto.randomUUID();
  const guard = 'EXISTS (SELECT 1 FROM deleted_games WHERE id = ? AND deletion_id = ? AND restore_token = ?)';
  const results = await db.batch([
    db.prepare(`UPDATE deleted_games SET restore_token = ? WHERE id = ? AND deletion_id = ? AND expires_at > ?
      AND NOT EXISTS (SELECT 1 FROM games WHERE id = ?)`).bind(token, id, row.deletion_id, now, id),
    db.prepare(`INSERT INTO games (id, date, winner, player_count, total_kills, view, raw)
      SELECT id, date, winner, player_count, total_kills, view, raw FROM deleted_games
      WHERE id = ? AND deletion_id = ? AND restore_token = ?`)
      .bind(id, row.deletion_id, token),
    ...game.rows.map((participant, position) => db.prepare(`INSERT INTO game_participants (game_id, position, player, commander)
      SELECT ?, ?, ?, ? WHERE ${guard}`).bind(id, position, participant.player, participant.commander, id, row.deletion_id, token)),
    db.prepare('DELETE FROM deleted_games WHERE id = ? AND deletion_id = ? AND restore_token = ?').bind(id, row.deletion_id, token),
  ]);
  if ((results[0].meta?.changes ?? results[0].changes ?? 0) !== 1) return { error: 'Game was restored, expired, or its ID is already in use.', status: 409 };
  return { ok: true };
}

export async function saveGame(db, input, { existingId = '', newId = () => crypto.randomUUID(), lookupCard = lookupCardName } = {}) {
  const date = text(input?.date);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || Number.isNaN(Date.parse(date))) return { error: 'Enter a valid game date.' };
  const options = await listGameOptions(db);
  const parsed = parseRows(input.rows, canonicalizer(options.players), canonicalizer(options.commanders));
  if (parsed.error) return { error: parsed.error };
  const { rows } = parsed;
  const canonicalPlayer = canonicalizer(rows.map((row) => row.player));
  rows.forEach((row) => { row.killed = row.killed.map(canonicalPlayer); });
  const firstBloodPlayer = canonicalPlayer(text(input.firstBloodPlayer, 100));
  const firstBloodTurn = optionalInteger(input.firstBloodTurn, 1);
  const winningTurn = optionalInteger(input.winningTurn, 1);
  if (firstBloodTurn.invalid || winningTurn.invalid) return { error: 'Turn numbers must be whole numbers greater than 0.' };
  let existing = null;
  let existingRaw = null;
  if (existingId) {
    const row = await getGameRow(db, existingId);
    if (!row) return { error: 'That game no longer exists.', status: 404 };
    if (typeof input.editRevision !== 'string' || !/^[a-f0-9]{64}$/.test(input.editRevision)) {
      return { error: 'Reload this game before saving changes.', status: 400 };
    }
    if (input.editRevision !== await gameRevision(row.raw)) {
      return { error: 'This game changed in another session. Reload before saving.', status: 409 };
    }
    existingRaw = row.raw;
    existing = JSON.parse(row.raw);
  }
  const isDraw = existing?.result === 'draw' && rows.filter((row) => row.place === 1).length > 1;
  const error = validateGameEntry(rows, { firstBloodPlayer, firstBloodTurn: firstBloodTurn.value, winningTurn: winningTurn.value, isDraw });
  if (error) return { error };
  const commanderError = await verifyCommanders(rows, options.commanders, lookupCard);
  if (commanderError) return commanderError;
  const sorted = rows.slice().sort((a, b) => a.place - b.place);
  const game = buildGameRecord({
    id: existingId || newId(),
    date,
    ...(isDraw ? { result: 'draw' } : {}),
    playerRows: sorted,
    players: sorted.map((row) => row.player),
    playerCommanders: sorted.map((row) => ({ player: row.player, commander: row.commander })),
    finishOrder: sorted.map((row) => row.player),
    liveSummary: buildLiveSummary(rows, date, firstBloodPlayer, firstBloodTurn.value, winningTurn.value, existing),
    notes: text(input.notes, 2000),
  });
  const values = [game.date, game.winner, game.playerCount, game.totalKills, JSON.stringify(game.view), JSON.stringify(game.raw)];
  let statements;
  if (existingId) {
    const guard = 'EXISTS (SELECT 1 FROM games WHERE id = ? AND raw = ?)';
    statements = [
      db.prepare(`DELETE FROM game_participants WHERE game_id = ? AND ${guard}`).bind(game.id, game.id, existingRaw),
      ...game.rows.map((row, position) => db.prepare(`INSERT INTO game_participants (game_id, position, player, commander)
        SELECT ?, ?, ?, ? WHERE ${guard}`).bind(game.id, position, row.player, row.commander, game.id, existingRaw)),
      db.prepare('UPDATE games SET date = ?, winner = ?, player_count = ?, total_kills = ?, view = ?, raw = ? WHERE id = ? AND raw = ?')
        .bind(...values, game.id, existingRaw),
    ];
  } else {
    statements = [
      db.prepare('INSERT INTO games (id, date, winner, player_count, total_kills, view, raw) VALUES (?, ?, ?, ?, ?, ?, ?)')
        .bind(game.id, ...values),
      ...game.rows.map((row, position) => db.prepare('INSERT INTO game_participants (game_id, position, player, commander) VALUES (?, ?, ?, ?)')
        .bind(game.id, position, row.player, row.commander)),
    ];
  }
  const results = await db.batch(statements);
  if (existingId) {
    const result = results[results.length - 1];
    if ((result.meta?.changes ?? result.changes ?? 0) !== 1) {
      return { error: 'This game changed in another session. Reload before saving.', status: 409 };
    }
  }
  return { id: game.id };
}
