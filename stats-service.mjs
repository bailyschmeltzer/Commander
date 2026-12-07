import { buildGameRecord } from './games-service.mjs';

function topKey(counts) {
  let best = '';
  let bestCount = 0;
  Object.entries(counts).forEach(([key, count]) => {
    if (count > bestCount || (count === bestCount && key.localeCompare(best, undefined, { sensitivity: 'base' }) < 0)) {
      best = key;
      bestCount = count;
    }
  });
  return best;
}

export function computePlayerStats(rawGames) {
  const stats = new Map();
  const ensure = (name) => {
    if (!stats.has(name)) {
      stats.set(name, {
        player: name, games: 0, wins: 0, draws: 0, kills: 0, firstBloods: 0, winTurnTotal: 0, winTurnCount: 0,
        commanders: {}, commanderStats: {}, victims: {}, killers: {},
      });
    }
    return stats.get(name);
  };

  rawGames.forEach((raw) => {
    const game = buildGameRecord(raw);
    if (!game) return;
    const winningTurn = game.view.endingTurn;
    const actor = typeof raw.liveSummary?.firstBlood?.actorPlayer === 'string' ? raw.liveSummary.firstBlood.actorPlayer.trim() : '';
    if (actor) ensure(actor).firstBloods += 1;

    game.rows.forEach((row) => {
      if (!row.player) return;
      const stat = ensure(row.player);
      const won = game.winner === row.player;
      stat.games += 1;
      if (game.view.result === 'draw' && row.place === 1) stat.draws += 1;
      stat.kills += row.kills;
      if (won) {
        stat.wins += 1;
        if (winningTurn) {
          stat.winTurnTotal += winningTurn;
          stat.winTurnCount += 1;
        }
      }
      if (row.commander) {
        stat.commanders[row.commander] = (stat.commanders[row.commander] || 0) + 1;
        const deck = stat.commanderStats[row.commander] ||= { played: 0, wins: 0 };
        deck.played += 1;
        if (won) deck.wins += 1;
      }
      row.killed.forEach((target) => {
        stat.victims[target] = (stat.victims[target] || 0) + 1;
        const targetStat = ensure(target);
        targetStat.killers[row.player] = (targetStat.killers[row.player] || 0) + 1;
      });
    });
  });

  return [...stats.values()].filter((stat) => stat.games > 0).map((stat) => {
    let bestDeck = null;
    Object.entries(stat.commanderStats).forEach(([commander, deck]) => {
      const rate = (deck.wins / deck.played) * 100;
      if (!bestDeck || rate > bestDeck.winRate || (rate === bestDeck.winRate && deck.played > bestDeck.games)
        || (rate === bestDeck.winRate && deck.played === bestDeck.games && commander.localeCompare(bestDeck.commander) < 0)) {
        bestDeck = { commander, winRate: rate, games: deck.played };
      }
    });
    return {
      player: stat.player,
      games: stat.games,
      wins: stat.wins,
      draws: stat.draws,
      winRate: (stat.wins / stat.games) * 100,
      firstBloods: stat.firstBloods,
      favoriteCommander: topKey(stat.commanders),
      nemesis: topKey(stat.killers),
      victim: topKey(stat.victims),
      kills: stat.kills,
      killsPerGame: stat.kills / stat.games,
      avgWinTurn: stat.winTurnCount ? stat.winTurnTotal / stat.winTurnCount : 0,
      bestDeck,
    };
  });
}

export async function listPlayerStats(db) {
  const rows = await db.prepare('SELECT raw FROM games').all();
  return { players: computePlayerStats(rows.results.map((row) => JSON.parse(row.raw))) };
}
