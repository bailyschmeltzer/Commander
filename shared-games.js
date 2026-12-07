// Shared game-row and commander-ranking helpers used by several pages.
// Classic script: loaded before app.js, which provides the lookups these call.
function getCleanKilledList(killed) {
  if (Array.isArray(killed)) {
    return killed.map((name) => (name || '').trim()).filter(Boolean);
  }
  return normalizeList(String(killed || ''));
}

function formatPercent(value) {
  return `${Number.isFinite(value) ? value.toFixed(1) : 0}%`;
}

function clamp(value, min, max) {
  return Math.min(max, Math.max(min, value));
}

function getGameRows(game) {
  const normalizedGame = normalizeSavedGameEntry(game, loadDecks());

  if (Array.isArray(normalizedGame.playerRows) && normalizedGame.playerRows.length) {
    return normalizedGame.playerRows;
  }

  if (Array.isArray(normalizedGame.playerCommanders) && normalizedGame.playerCommanders.length) {
    return normalizedGame.playerCommanders.map((entry) => ({
      player: entry.player || '',
      commander: entry.commander || '',
      place: typeof entry.place !== 'undefined'
        ? entry.place
        : (Array.isArray(normalizedGame.finishOrder) ? normalizedGame.finishOrder.indexOf(entry.player) + 1 : null),
      kills: typeof entry.kills === 'number' ? entry.kills : 0,
      killed: entry.killed ?? [],
    }));
  }

  if (Array.isArray(normalizedGame.players) && normalizedGame.players.length) {
    return normalizedGame.players.map((player) => ({
      player,
      commander: '',
      place: Array.isArray(normalizedGame.finishOrder) ? normalizedGame.finishOrder.indexOf(player) + 1 : null,
      kills: 0,
      killed: [],
    }));
  }

  return [];
}

function getGameFirstBloodInfo(game) {
  const firstBlood = game?.liveSummary?.firstBlood;
  if (!firstBlood || typeof firstBlood !== 'object') {
    return null;
  }

  const actorPlayer = String(firstBlood.actorPlayer || '').trim();
  const actorCommander = String(firstBlood.actorCommander || '').trim();
  const targetPlayer = String(firstBlood.targetPlayer || '').trim();
  const turnNumber = typeof firstBlood.turnNumber === 'number' ? firstBlood.turnNumber : null;

  if (!actorPlayer) {
    return null;
  }

  return {
    actorPlayer,
    actorCommander,
    targetPlayer,
    turnNumber,
  };
}

function getGameRowPlace(row, game) {
  if (typeof row?.place === 'number' && row.place > 0) {
    return row.place;
  }

  if (Array.isArray(game?.finishOrder) && row?.player) {
    const finishIndex = game.finishOrder.indexOf(row.player);
    if (finishIndex >= 0) {
      return finishIndex + 1;
    }
  }

  return null;
}

function getPlacementPoints(place) {
  if (place === 1) {
    return 5;
  }
  if (place === 2) {
    return 3;
  }
  if (place === 3) {
    return 2;
  }
  if (place === 4) {
    return 1;
  }
  return 0;
}

function getNormalizedTurnWinScore(turnNumber, slowTurnThreshold = 18) {
  const normalizedTurn = Number(turnNumber);
  if (!Number.isFinite(normalizedTurn) || normalizedTurn <= 0) {
    return 0;
  }

  const cappedThreshold = Math.max(2, Number(slowTurnThreshold) || 18);
  const clampedTurn = clamp(normalizedTurn, 1, cappedThreshold);
  const linearScore = (cappedThreshold - clampedTurn) / (cappedThreshold - 1);
  return linearScore ** 1.2;
}

function getNeutralTurnWinScore() {
  return getNormalizedTurnWinScore(12);
}

function getRowKills(row) {
  const killedList = getCleanKilledList(row?.killed);
  if (typeof row?.kills === 'number' && !Number.isNaN(row.kills)) {
    return row.kills;
  }
  return killedList.length;
}

function formatPointsPerGame(value) {
  return Number.isFinite(value) ? value.toFixed(2) : '0.00';
}

function compareAggregateEntries(a, b) {
  if (b.points !== a.points) {
    return b.points - a.points;
  }
  if (b.wins !== a.wins) {
    return b.wins - a.wins;
  }
  if (b.pointsPerGame !== a.pointsPerGame) {
    return b.pointsPerGame - a.pointsPerGame;
  }
  if (b.kills !== a.kills) {
    return b.kills - a.kills;
  }
  if ((a.avgPlace || 999) !== (b.avgPlace || 999)) {
    return (a.avgPlace || 999) - (b.avgPlace || 999);
  }
  if (b.games !== a.games) {
    return b.games - a.games;
  }
  return a.name.localeCompare(b.name);
}

function buildCommanderRankingEntries(games) {
  const cacheBucket = getDerivedCacheBucket(games);
  if (cacheBucket.commanderRankingEntries) {
    return cacheBucket.commanderRankingEntries;
  }

  const rawCommanders = [];
  games.forEach((game) => {
    getGameRows(game).forEach((row) => {
      const commander = String(row.commander || '').trim();
      if (commander) {
        rawCommanders.push(commander);
      }
    });
  });

  const commanderMap = buildCanonicalIdentityMapFromValues([
    ...getKnownCommanderOptions(),
    ...rawCommanders,
  ]);

  const stats = {};

  games.forEach((game) => {
    const rows = getGameRows(game);
    const firstBlood = getGameFirstBloodInfo(game);

    rows.forEach((row) => {
      const commander = canonicalizeIdentityValue(String(row.commander || '').trim(), commanderMap);
      if (!commander) {
        return;
      }

      if (!stats[commander]) {
        stats[commander] = {
          name: commander,
          games: 0,
          wins: 0,
          kills: 0,
          firstBloods: 0,
          points: 0,
          placementTotal: 0,
          placementGames: 0,
        };
      }

      const entry = stats[commander];
      const place = getGameRowPlace(row, game);
      const kills = getRowKills(row);
      const firstBloodBonus = firstBlood?.actorPlayer === row.player ? 1 : 0;

      entry.games += 1;
      entry.kills += kills;
      entry.firstBloods += firstBloodBonus;
      entry.points += getPlacementPoints(place) + kills + firstBloodBonus;
      if (place === 1) {
        entry.wins += 1;
      }
      if (place) {
        entry.placementTotal += place;
        entry.placementGames += 1;
      }
    });
  });

  const commanderRankingEntries = Object.values(stats)
    .map((entry) => ({
      ...entry,
      avgPlace: entry.placementGames ? entry.placementTotal / entry.placementGames : null,
      pointsPerGame: entry.games ? entry.points / entry.games : 0,
      winRate: entry.games ? (entry.wins / entry.games) * 100 : 0,
    }))
    .sort(compareAggregateEntries);

  cacheBucket.commanderRankingEntries = commanderRankingEntries;
  return commanderRankingEntries;
}
