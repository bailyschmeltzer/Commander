import { buildGameRecord } from './games-service.mjs';

const RECENT_GAME_LIMIT = 10;
const ELO_K_FACTOR = 28;
const ELO_KILL_BONUS = 2;
const STREAK_BONUS_STEP = 3;
const MAX_STREAK_BONUS = 18;

function identityLabel(value) {
  return String(value || '')
    .normalize('NFKD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function identityKey(value) {
  const label = identityLabel(value);
  return label ? label.toLocaleLowerCase() : '';
}

function displayScore(value) {
  const label = identityLabel(value);
  if (!label) return 0;
  let score = 0;
  if (label !== label.toLocaleLowerCase()) score += 2;
  if (/\b[A-Z]/.test(label)) score += 1;
  if (/[^a-zA-Z0-9\s]/.test(String(value))) score += 2;
  return score;
}

// Maps each normalized commander key to its preferred spelling across all games.
function buildCanonicalMap(values) {
  const buckets = new Map();
  values.forEach((value) => {
    const key = identityKey(value);
    if (!key || !value) return;
    if (!buckets.has(key)) buckets.set(key, new Map());
    const variants = buckets.get(key);
    variants.set(value, (variants.get(value) || 0) + 1);
  });
  const canonical = new Map();
  buckets.forEach((variants, key) => {
    let preferred = '';
    let count = -1;
    let score = -1;
    variants.forEach((variantCount, value) => {
      const variantScore = displayScore(value);
      if (variantScore > score || (variantScore === score && variantCount > count)
        || (variantScore === score && variantCount === count && value.localeCompare(preferred) < 0)) {
        preferred = value;
        count = variantCount;
        score = variantScore;
      }
    });
    canonical.set(key, preferred);
  });
  return canonical;
}

function placementPoints(place) {
  return { 1: 5, 2: 3, 3: 2, 4: 1 }[place] || 0;
}

function pointsForRow(row, game) {
  if (!row.draw) return placementPoints(row.place);
  return Array.from({ length: game.tiedCount }, (_, index) => placementPoints(index + 1))
    .reduce((sum, points) => sum + points, 0) / game.tiedCount;
}

function averagePlace(row, game) {
  return row.draw ? (game.tiedCount + 1) / 2 : row.place;
}

function turnWinScore(turn, threshold = 18) {
  const value = Number(turn);
  if (!Number.isFinite(value) || value <= 0) return 0;
  const clamped = Math.min(threshold, Math.max(1, value));
  return ((threshold - clamped) / (threshold - 1)) ** 1.2;
}

const NEUTRAL_TURN_SCORE = turnWinScore(12);

function singleWinBonus(turn) {
  return (turnWinScore(turn) - NEUTRAL_TURN_SCORE) * 14;
}

function averageWinBonus(averageTurn, winCount) {
  const weight = Math.min(1, Math.max(0, (Number(winCount) || 0) / 6));
  return weight ? (turnWinScore(averageTurn) - NEUTRAL_TURN_SCORE) * 30 * weight : 0;
}

function recentWinBonus(turns) {
  if (!turns.length) return 0;
  const recent = turns.slice(-3).reverse();
  const weights = [0.5, 0.3, 0.2];
  const weighted = recent.reduce((sum, turn, index) => sum + turnWinScore(turn) * (weights[index] || 0.1), 0);
  const total = recent.reduce((sum, _, index) => sum + (weights[index] || 0.1), 0);
  return total ? (weighted / total - NEUTRAL_TURN_SCORE) * 22 : 0;
}

function compareRankings(a, b) {
  return (b.rating - a.rating) || (b.pointsPerGame - a.pointsPerGame) || (b.winRate - a.winRate)
    || ((a.avgPlace || 999) - (b.avgPlace || 999)) || (b.games - a.games) || a.name.localeCompare(b.name);
}

function compareAggregates(a, b) {
  return (b.points - a.points) || (b.wins - a.wins) || (b.pointsPerGame - a.pointsPerGame)
    || (b.kills - a.kills) || ((a.avgPlace || 999) - (b.avgPlace || 999)) || (b.games - a.games)
    || a.name.localeCompare(b.name);
}

function prepareGames(rawGames) {
  return rawGames.map((raw, index) => ({ game: buildGameRecord(raw), index })).filter((entry) => entry.game)
    .sort((a, b) => a.game.date.localeCompare(b.game.date) || a.index - b.index)
    .map(({ game }) => {
      const finishOrder = Array.isArray(game.raw.finishOrder) ? game.raw.finishOrder : [];
      const actor = typeof game.raw.liveSummary?.firstBlood?.actorPlayer === 'string'
        ? game.raw.liveSummary.firstBlood.actorPlayer.trim() : '';
      const tiedCount = game.view.result === 'draw' ? game.rows.filter((row) => row.place === 1).length : 0;
      return {
        id: game.id,
        date: game.date,
        turn: game.view.endingTurn,
        playerCount: finishOrder.length || game.rows.length,
        firstBloodActor: actor,
        tiedCount,
        rows: game.rows.map((row) => ({
          ...row,
          place: row.place || (finishOrder.indexOf(row.player) + 1 || null),
          draw: tiedCount > 1 && row.place === 1,
        })),
      };
    });
}

function computePlayerEntries(games, commanderMap) {
  const appearances = new Map();
  games.forEach((game) => game.rows.forEach((row) => {
    if (!row.player) return;
    if (!appearances.has(row.player)) appearances.set(row.player, []);
    appearances.get(row.player).push(game.id);
  }));
  const windows = new Map([...appearances].map(([player, ids]) => [player, new Set(ids.slice(-RECENT_GAME_LIMIT))]));

  const stats = {};
  games.forEach((game) => {
    const participants = [];
    game.rows.forEach((row) => {
      const player = row.player;
      if (!player) return;
      const entry = stats[player] ||= {
        name: player, games: 0, wins: 0, draws: 0, kills: 0, firstBloods: 0, points: 0, rating: 1500,
        currentWinStreak: 0, placementTotal: 0, placementGames: 0, winTurnTotal: 0, winTurnCount: 0,
        winTurns: [], commanders: {},
      };
      const place = row.place;
      const commander = commanderMap.get(identityKey(row.commander)) || row.commander;
      const firstBlood = game.firstBloodActor === player ? 1 : 0;
      const inWindow = windows.get(player)?.has(game.id) ?? true;
      if (inWindow) {
        entry.games += 1;
        entry.kills += row.kills;
        entry.firstBloods += firstBlood;
        entry.points += pointsForRow(row, game) + row.kills + firstBlood;
        if (row.draw) entry.draws += 1;
        if (place === 1 && !row.draw) {
          entry.wins += 1;
          if (game.turn) {
            entry.winTurnTotal += game.turn;
            entry.winTurnCount += 1;
            entry.winTurns.push(game.turn);
          }
        }
        if (place) {
          entry.placementTotal += averagePlace(row, game);
          entry.placementGames += 1;
        }
        if (commander) entry.commanders[commander] = (entry.commanders[commander] || 0) + 1;
      }
      participants.push({ player, place, draw: row.draw, kills: row.kills, inWindow });
    });
    if (participants.length < 2) return;

    const before = Object.fromEntries(participants.map(({ player }) => [player, stats[player].rating]));
    participants.forEach(({ player, place, draw, kills, inWindow }) => {
      if (!inWindow) return;
      let delta = 0;
      participants.forEach((opponent) => {
        if (opponent.player === player) return;
        const actual = !place || !opponent.place || place === opponent.place ? 0.5 : (place < opponent.place ? 1 : 0);
        delta += actual - 1 / (1 + 10 ** ((before[opponent.player] - before[player]) / 400));
      });
      const entry = stats[player];
      entry.currentWinStreak = place === 1 && !draw ? entry.currentWinStreak + 1 : 0;
      const streakBonus = entry.currentWinStreak > 1
        ? Math.min(MAX_STREAK_BONUS, (entry.currentWinStreak - 1) * STREAK_BONUS_STEP) : 0;
      const speedBonus = place === 1 && !draw && game.turn ? singleWinBonus(game.turn) : 0;
      entry.rating += ELO_K_FACTOR * (delta / (participants.length - 1)) + streakBonus + kills * ELO_KILL_BONUS + speedBonus;
    });
  });

  return Object.values(stats).filter((entry) => entry.games > 0).map((entry) => {
    const avgWinTurn = entry.winTurnCount ? entry.winTurnTotal / entry.winTurnCount : 0;
    let favoriteCommander = '';
    let favoriteCount = 0;
    Object.entries(entry.commanders).forEach(([commander, count]) => {
      if (count > favoriteCount || (count === favoriteCount && commander < favoriteCommander)) {
        favoriteCommander = commander;
        favoriteCount = count;
      }
    });
    return {
      name: entry.name,
      games: entry.games,
      wins: entry.wins,
      draws: entry.draws,
      kills: entry.kills,
      firstBloods: entry.firstBloods,
      points: entry.points,
      rating: Math.round(entry.rating + averageWinBonus(avgWinTurn, entry.winTurnCount) + recentWinBonus(entry.winTurns)),
      avgPlace: entry.placementGames ? entry.placementTotal / entry.placementGames : null,
      pointsPerGame: entry.points / entry.games,
      winRate: (entry.wins / entry.games) * 100,
      favoriteCommander,
    };
  }).sort(compareRankings);
}

function computeCommanderEntries(games, commanderMap) {
  const stats = {};
  games.forEach((game) => game.rows.forEach((row) => {
    const commander = commanderMap.get(identityKey(row.commander)) || row.commander;
    if (!commander) return;
    const entry = stats[commander] ||= {
      name: commander, games: 0, wins: 0, draws: 0, kills: 0, firstBloods: 0, points: 0, placementTotal: 0, placementGames: 0,
    };
    const firstBlood = game.firstBloodActor === row.player ? 1 : 0;
    entry.games += 1;
    entry.kills += row.kills;
    entry.firstBloods += firstBlood;
    entry.points += pointsForRow(row, game) + row.kills + firstBlood;
    if (row.draw) entry.draws += 1;
    if (row.place === 1 && !row.draw) entry.wins += 1;
    if (row.place) {
      entry.placementTotal += averagePlace(row, game);
      entry.placementGames += 1;
    }
  }));
  return Object.values(stats).map((entry) => ({
    name: entry.name,
    games: entry.games,
    wins: entry.wins,
    draws: entry.draws,
    kills: entry.kills,
    firstBloods: entry.firstBloods,
    points: entry.points,
    avgPlace: entry.placementGames ? entry.placementTotal / entry.placementGames : null,
    placementGames: entry.placementGames,
    pointsPerGame: entry.points / entry.games,
    winRate: (entry.wins / entry.games) * 100,
  })).sort(compareAggregates);
}

function computeStreaks(games, keyOf) {
  const appearances = {};
  games.forEach((game) => game.rows.forEach((row) => {
    const key = keyOf(row);
    if (!key) return;
    (appearances[key] ||= []).push({ date: game.date, win: row.place === 1 && !row.draw });
  }));
  return Object.entries(appearances).map(([name, played]) => {
    let currentWinStreak = 0;
    for (let i = played.length - 1; i >= 0 && played[i].win; i -= 1) currentWinStreak += 1;
    let bestWinStreak = 0;
    let running = 0;
    played.forEach((entry) => {
      running = entry.win ? running + 1 : 0;
      bestWinStreak = Math.max(bestWinStreak, running);
    });
    const lastWinIndex = played.map((entry) => entry.win).lastIndexOf(true);
    return {
      name,
      games: played.length,
      currentWinStreak,
      bestWinStreak,
      drought: lastWinIndex >= 0 ? played.length - 1 - lastWinIndex : played.length,
      lastWinDate: lastWinIndex >= 0 ? played[lastWinIndex].date : '',
    };
  }).sort((a, b) => (b.currentWinStreak - a.currentWinStreak) || (b.bestWinStreak - a.bestWinStreak)
    || (b.games - a.games) || a.name.localeCompare(b.name));
}

export function computeRankings(rawGames) {
  const games = prepareGames(rawGames);
  const commanderMap = buildCanonicalMap(games.flatMap((game) => game.rows.map((row) => row.commander)));
  const canonicalCommander = (row) => commanderMap.get(identityKey(row.commander)) || row.commander;
  const recent = games.slice(-RECENT_GAME_LIMIT);

  const form = new Map();
  games.forEach((game) => game.rows.forEach((row) => {
    if (!row.player) return;
    if (!form.has(row.player)) form.set(row.player, []);
    form.get(row.player).push(row.draw ? 'D' : row.place === 1 ? 'W' : 'L');
  }));

  const playerStreaks = computeStreaks(games, (row) => row.player);
  const streaksByName = new Map(playerStreaks.map((entry) => [entry.name, entry]));
  const players = computePlayerEntries(games, commanderMap).map((entry, index) => {
    const streak = streaksByName.get(entry.name);
    return {
      ...entry,
      rank: index + 1,
      currentWinStreak: streak?.currentWinStreak || 0,
      bestWinStreak: streak?.bestWinStreak || 0,
      form: (form.get(entry.name) || []).slice(-5),
    };
  });

  return {
    gameCount: games.length,
    recentWindow: { games: recent.length, from: recent[0]?.date || '', to: recent[recent.length - 1]?.date || '' },
    players,
    commanders: computeCommanderEntries(games, commanderMap),
    recentPlayers: computePlayerEntries(recent, commanderMap),
    recentCommanders: computeCommanderEntries(recent, commanderMap),
    playerStreaks,
    commanderStreaks: computeStreaks(games, canonicalCommander),
  };
}

// Per-commander stats plus a relative "actual power" score (0-10). Calibration against
// user-entered EDHPowerLevel values stays in the browser because those values are local.
function clamp(value, min, max) {
  return Math.min(max, Math.max(min, value));
}

// Rescales the relative scores onto the spread of the entered EDHPowerLevel values.
function calibratePower(relative, expectedByName) {
  const names = Object.keys(relative);
  const overlap = names.filter((name) => typeof expectedByName[name] === 'number');
  const mean = (values) => (values.length ? values.reduce((sum, value) => sum + value, 0) / values.length : 0);
  const std = (values, average) => (values.length < 2 ? 0
    : Math.sqrt(values.reduce((sum, value) => sum + (value - average) ** 2, 0) / values.length));
  const round = (value) => Math.round(clamp(value, 0, 10) * 10) / 10;
  const result = {};
  if (overlap.length >= 2) {
    const relativeValues = overlap.map((name) => relative[name]);
    const expectedValues = overlap.map((name) => expectedByName[name]);
    const relativeMean = mean(relativeValues);
    const expectedMean = mean(expectedValues);
    const relativeStd = std(relativeValues, relativeMean);
    const expectedStd = std(expectedValues, expectedMean) || 1;
    names.forEach((name) => {
      const normalized = relativeStd > 0 ? (relative[name] - relativeMean) / relativeStd : 0;
      result[name] = round(expectedMean + normalized * expectedStd);
    });
  } else if (overlap.length === 1) {
    const shift = expectedByName[overlap[0]] - relative[overlap[0]];
    names.forEach((name) => { result[name] = round(relative[name] + shift); });
  } else {
    names.forEach((name) => { result[name] = relative[name]; });
  }
  return result;
}

export function computeCommanderStats(rawGames, powerRows = []) {
  const games = prepareGames(rawGames);
  const commanderMap = buildCanonicalMap(games.flatMap((game) => game.rows.map((row) => row.commander)));
  const stats = {};
  games.forEach((game) => game.rows.forEach((row) => {
    const commander = commanderMap.get(identityKey(row.commander)) || row.commander;
    if (!commander) return;
    const entry = stats[commander] ||= {
      name: commander, games: 0, wins: 0, draws: 0, kills: 0, firstBloods: 0, points: 0,
      placementTotal: 0, placementGames: 0, placementScoreTotal: 0, winTurns: [],
    };
    entry.games += 1;
    entry.kills += row.kills;
    const firstBlood = game.firstBloodActor === row.player ? 1 : 0;
    entry.firstBloods += firstBlood;
    if (row.draw) entry.draws += 1;
    if (row.place === 1 && !row.draw) {
      entry.wins += 1;
      if (game.turn) entry.winTurns.push(game.turn);
    }
    if (row.place) {
      entry.points += pointsForRow(row, game);
      entry.placementTotal += averagePlace(row, game);
      entry.placementGames += 1;
      entry.placementScoreTotal += game.playerCount > 1 ? 1 - (averagePlace(row, game) - 1) / (game.playerCount - 1) : 1;
    }
  }));

  const list = Object.values(stats);
  const maxKillsPerGame = Math.max(0, ...list.map((entry) => entry.kills / entry.games));
  const mean = (values) => (values.length ? values.reduce((sum, value) => sum + value, 0) / values.length : 0);
  const commanders = list.map((entry) => {
    const avgWinTurn = mean(entry.winTurns);
    const killScore = maxKillsPerGame ? entry.kills / entry.games / maxKillsPerGame : 0;
    const placementScore = entry.placementGames ? entry.placementScoreTotal / entry.placementGames : 0;
    const turnSpeedScore = entry.winTurns.length
      ? mean(entry.winTurns.map((turn) => turnWinScore(turn))) * 0.65 + turnWinScore(avgWinTurn) * 0.35
      : (entry.wins ? NEUTRAL_TURN_SCORE : 0);
    const raw = 0.4 * (entry.wins / entry.games) + 0.2 * killScore + 0.2 * placementScore + 0.2 * turnSpeedScore;
    return {
      name: entry.name,
      games: entry.games,
      wins: entry.wins,
      draws: entry.draws,
      kills: entry.kills,
      firstBloods: entry.firstBloods,
      avgWinTurn,
      pointsPerGame: entry.points / entry.games,
      winRate: (entry.wins / entry.games) * 100,
      killsPerGame: entry.kills / entry.games,
      avgPlace: entry.placementGames ? entry.placementTotal / entry.placementGames : null,
      relativeActual: Math.round(raw * 100) / 10,
    };
  }).sort((a, b) => b.games - a.games || a.name.localeCompare(b.name));
  const powerByKey = new Map(powerRows.map((row) => [row.commander_key, row.power]));
  const expectedByName = {};
  const relativeByName = {};
  commanders.forEach((entry) => {
    const power = powerByKey.get(identityKey(entry.name));
    if (typeof power === 'number') expectedByName[entry.name] = power;
    relativeByName[entry.name] = entry.relativeActual;
  });
  const calibrated = calibratePower(relativeByName, expectedByName);
  commanders.forEach((entry) => {
    entry.expected = typeof expectedByName[entry.name] === 'number' ? expectedByName[entry.name] : null;
    entry.calibratedActual = calibrated[entry.name];
  });
  return { gameCount: games.length, commanders };
}

export async function listCommanderStats(db) {
  const rows = await db.prepare('SELECT raw FROM games ORDER BY date, id').all();
  const power = await db.prepare('SELECT commander_key, power FROM commander_power').all();
  return computeCommanderStats(rows.results.map((row) => JSON.parse(row.raw)), power.results);
}

export async function setCommanderPower(db, commander, power) {
  const name = String(commander || '').trim();
  const key = identityKey(name);
  if (!key || name.length > 120) return false;
  if (power === null) {
    await db.prepare('DELETE FROM commander_power WHERE commander_key = ?').bind(key).run();
    return true;
  }
  if (typeof power !== 'number' || !Number.isFinite(power)) return false;
  const value = Math.round(clamp(power, 0, 10) * 10) / 10;
  await db.prepare('INSERT INTO commander_power (commander_key, commander, power) VALUES (?, ?, ?) ON CONFLICT(commander_key) DO UPDATE SET commander = excluded.commander, power = excluded.power')
    .bind(key, name, value).run();
  return true;
}

export async function listRankings(db) {
  const rows = await db.prepare('SELECT raw FROM games ORDER BY date, id').all();
  return computeRankings(rows.results.map((row) => JSON.parse(row.raw)));
}

function comparisonKey(type, value) {
  return type === 'player'
    ? String(value || '').trim().replace(/\s+/g, ' ').toLowerCase()
    : identityKey(value);
}

export function computeHeadToHead(rawGames, type, first, second) {
  const firstKey = comparisonKey(type, first);
  const secondKey = comparisonKey(type, second);
  if (!['player', 'commander'].includes(type) || !firstKey || !secondKey || firstKey === secondKey
    || first.length > 150 || second.length > 150) return null;
  const result = { games: 0, firstWins: 0, secondWins: 0, otherWins: 0, draws: 0, firstKills: 0, secondKills: 0 };
  for (const raw of rawGames) {
    const game = buildGameRecord(raw);
    if (!game) continue;
    const keyOf = (row) => comparisonKey(type, row[type]);
    const firstRows = game.rows.filter((row) => keyOf(row) === firstKey);
    const secondRows = game.rows.filter((row) => keyOf(row) === secondKey);
    if (!firstRows.length || !secondRows.length) continue;
    result.games += 1;
    const countKills = (attackers, defenders) => {
      const targets = new Set(defenders.map((row) => comparisonKey('player', row.player)).filter(Boolean));
      return attackers.reduce((sum, row) => sum + new Set(row.killed
        .map((name) => comparisonKey('player', name)).filter((name) => targets.has(name))).size, 0);
    };
    result.firstKills += countKills(firstRows, secondRows);
    result.secondKills += countKills(secondRows, firstRows);
    if (game.view.result === 'draw') {
      result.draws += 1;
      continue;
    }
    const winnerKey = comparisonKey('player', game.winner);
    const winner = winnerKey && game.rows.find((row) => comparisonKey('player', row.player) === winnerKey);
    const winnerSelectionKey = winner ? keyOf(winner) : '';
    if (winnerSelectionKey === firstKey) result.firstWins += 1;
    else if (winnerSelectionKey === secondKey) result.secondWins += 1;
    else result.otherWins += 1;
  }
  return result;
}

export async function listHeadToHead(db, search) {
  const type = search.get('type') || '';
  const first = search.get('first') || '';
  const second = search.get('second') || '';
  if (!['player', 'commander'].includes(type) || !comparisonKey(type, first) || !comparisonKey(type, second)
    || comparisonKey(type, first) === comparisonKey(type, second) || first.length > 150 || second.length > 150) return null;
  const rows = await db.prepare('SELECT raw FROM games ORDER BY date, id').all();
  return computeHeadToHead(rows.results.map((row) => JSON.parse(row.raw)), type, first, second);
}
