(function () {
  const summary = document.getElementById('rankings-summary');
  const tableBody = document.getElementById('rankings-table-body');
  const trendsSummary = document.getElementById('recent-trends-summary');
  const recentPlayerBody = document.getElementById('recent-player-trends-body');
  const recentCommanderBody = document.getElementById('recent-commander-trends-body');
  const streaksSummary = document.getElementById('streaks-summary');
  const playerStreaksBody = document.getElementById('player-streaks-body');
  const commanderStreaksBody = document.getElementById('commander-streaks-body');
  const comparisonType = document.getElementById('head-to-head-type');
  const comparisonFirst = document.getElementById('head-to-head-first');
  const comparisonSecond = document.getElementById('head-to-head-second');
  const comparisonButton = document.getElementById('head-to-head-compare');
  const comparisonResult = document.getElementById('head-to-head-result');
  const hasView = Boolean(summary || tableBody || recentPlayerBody || recentCommanderBody || playerStreaksBody || commanderStreaksBody);

  let user;
  let data = null;
  let requestId = 0;
  let comparisonRequestId = 0;

  function populateComparison() {
    if (!comparisonType || !comparisonFirst || !comparisonSecond) return;
    const entries = comparisonType.value === 'commander' ? data?.commanders : data?.players;
    const names = (Array.isArray(entries) ? entries : []).map((entry) => entry.name).filter(Boolean)
      .sort((a, b) => a.localeCompare(b));
    for (const select of [comparisonFirst, comparisonSecond]) {
      select.replaceChildren();
      const placeholder = document.createElement('option');
      placeholder.value = '';
      placeholder.textContent = 'Choose one';
      select.appendChild(placeholder);
      for (const name of names) {
        const option = document.createElement('option');
        option.value = name;
        option.textContent = name;
        select.appendChild(option);
      }
    }
    comparisonRequestId += 1;
    comparisonResult.textContent = 'Choose two different entries to compare.';
  }

  function invalidateComparison() {
    comparisonRequestId += 1;
    comparisonResult.textContent = 'Choose two different entries to compare.';
  }

  async function compareHeadToHead() {
    const first = comparisonFirst.value;
    const second = comparisonSecond.value;
    if (!first || !second || first === second) {
      comparisonResult.textContent = 'Choose two different entries to compare.';
      return;
    }
    const current = ++comparisonRequestId;
    comparisonResult.textContent = 'Loading comparison...';
    const query = new URLSearchParams({ type: comparisonType.value, first, second });
    try {
      const response = await fetch(`/api/stats/head-to-head?${query}`, { credentials: 'same-origin', cache: 'no-store' });
      const result = await response.json();
      if (!response.ok) throw new Error(result.error || 'Comparison unavailable.');
      if (current !== comparisonRequestId) return;
      const rate = (wins) => result.games ? `${(wins * 100 / result.games).toFixed(1)}%` : '—';
      comparisonResult.textContent = `${result.games} shared games: ${first} won ${result.firstWins} (${rate(result.firstWins)}); ${second} won ${result.secondWins} (${rate(result.secondWins)}); other winners ${result.otherWins}; drawn games ${result.draws}. Recorded kills: ${first} → ${second}: ${result.firstKills}; ${second} → ${first}: ${result.secondKills}.`;
    } catch (error) {
      if (current === comparisonRequestId) comparisonResult.textContent = error instanceof TypeError ? 'Unable to reach the comparison service.' : error.message;
    }
  }

  function esc(value) {
    return String(value ?? '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function historyLink(label, params) {
    if (!label) return '—';
    return `<a class="history-drilldown-link" href="history.html?${esc(new URLSearchParams(params))}">${esc(label)}</a>`;
  }

  const percent = (value) => `${Number.isFinite(value) ? value.toFixed(1) : '0.0'}%`;
  const perGame = (value) => (Number.isFinite(value) ? value.toFixed(2) : '0.00');
  const avgPlace = (value) => (Number.isFinite(value) ? value.toFixed(2) : '—');
  const rating = (value) => (Number.isFinite(value) ? String(Math.round(value)) : '1500');

  function sampleLabel(count) {
    if (count >= 10) return 'Robust sample';
    if (count >= 4) return 'Moderate sample';
    return 'Small sample';
  }

  function renderCards(container, cards) {
    if (!container) return;
    container.innerHTML = cards.map(({ title, body }) => `<div class="stats-card"><h3>${esc(title)}</h3><p>${esc(body)}</p></div>`).join('');
  }

  function skeletonCards(count) {
    return Array.from({ length: count }, () => `
      <article class="stats-card stats-card--skeleton" aria-hidden="true">
        <span class="stats-skeleton stats-skeleton--title"></span>
        <span class="stats-skeleton stats-skeleton--body"></span>
      </article>`).join('');
  }

  function skeletonRows(columns, rows) {
    return Array.from({ length: rows }, () => `<tr>${Array.from({ length: columns }, () => '<td><span class="table-skeleton"></span></td>').join('')}</tr>`).join('');
  }

  function setBodies(html) {
    [[tableBody, 14], [recentPlayerBody, 7], [recentCommanderBody, 7], [playerStreaksBody, 6], [commanderStreaksBody, 6]]
      .forEach(([body, columns]) => {
        if (body) body.innerHTML = typeof html === 'function' ? html(columns) : `<tr><td colspan="${columns}">${esc(html)}</td></tr>`;
      });
  }

  function showLoading() {
    if (summary) summary.innerHTML = skeletonCards(6);
    if (trendsSummary) trendsSummary.innerHTML = skeletonCards(4);
    if (streaksSummary) streaksSummary.innerHTML = skeletonCards(4);
    setBodies((columns) => skeletonRows(columns, 4));
  }

  function showMessage(message) {
    [summary, trendsSummary, streaksSummary].forEach((container) => {
      if (container) container.innerHTML = '';
    });
    setBodies(message);
  }

  function sortRows(rows, tableKey, defaultColumn, defaultDescending, valueOf, tieBreak) {
    const sort = getTableSort(tableKey, defaultColumn, defaultDescending);
    const sorted = [...rows].sort((a, b) => {
      const first = valueOf(a, sort.column);
      const second = valueOf(b, sort.column);
      let result = typeof first === 'string' || typeof second === 'string'
        ? compareTextValues(first ?? '', second ?? '')
        : compareNumberValues(first, second);
      if (result === 0) result = tieBreak(a, b);
      return finalizeSortResult(result, sort.descending);
    });
    updateSortableTableIndicators(tableKey);
    return sorted;
  }

  function mainValue(row, column) {
    switch (column) {
      case 'player': return row.name;
      case 'rating': return row.rating;
      case 'perfGame': return row.pointsPerGame;
      case 'games': return row.games;
      case 'wins': return row.wins;
      case 'draws': return row.draws;
      case 'currentStreak': return row.currentWinStreak;
      case 'longestStreak': return row.bestWinStreak;
      case 'kills': return row.kills;
      case 'firstBlood': return row.firstBloods;
      case 'avgPlace': return row.avgPlace;
      case 'favoriteCommander': return row.favoriteCommander || '';
      default: return row.rank;
    }
  }

  function trendValue(row, column) {
    switch (column) {
      case 'player':
      case 'commander': return row.name;
      case 'games': return row.games;
      case 'winRate': return row.winRate;
      case 'kills': return row.kills;
      case 'firstBlood': return row.firstBloods;
      case 'avgPlace': return row.avgPlace;
      default: return row.points;
    }
  }

  function streakValue(row, column) {
    switch (column) {
      case 'player':
      case 'commander': return row.name;
      case 'games': return row.games;
      case 'bestWinStreak': return row.bestWinStreak;
      case 'drought': return row.drought;
      case 'lastWin': return row.lastWinDate || '';
      default: return row.currentWinStreak;
    }
  }

  const byName = (a, b) => compareTextValues(a.name, b.name);
  const byRank = (a, b) => compareNumberValues(a.rank, b.rank);

  function renderMain() {
    if (!summary || !tableBody) return;
    const { players, commanders, recentPlayers, playerStreaks } = data;
    if (!players.length) {
      renderCards(summary, [{ title: 'No rankings yet', body: 'Save a few games to generate pod standings.' }]);
      tableBody.innerHTML = '<tr><td colspan="14">No rankings available yet.</td></tr>';
      return;
    }

    const top = players[0];
    const efficient = players.filter((entry) => entry.games >= 3).sort((a, b) => b.pointsPerGame - a.pointsPerGame)[0] || top;
    const hottest = recentPlayers[0] || top;
    const streakLeader = playerStreaks.find((entry) => entry.currentWinStreak > 0);
    const topCommander = commanders.filter((entry) => entry.games >= 3).sort((a, b) => b.pointsPerGame - a.pointsPerGame)[0] || commanders[0];

    renderCards(summary, [
      { title: '#1 Player', body: `${top.name} leads at ${rating(top.rating)} ELO across ${top.games} games.` },
      { title: 'Best Efficiency', body: `${efficient.name} averages ${perGame(efficient.pointsPerGame)} placement points per game.` },
      { title: 'Hottest Last 10', body: `${hottest.name} tops the last 10 at ${rating(hottest.rating)} ELO.` },
      { title: 'Best Commander Form', body: topCommander ? `${topCommander.name} averages ${perGame(topCommander.pointsPerGame)} placement points per game.` : 'No commander data yet.' },
      { title: 'Active Win Streak', body: streakLeader ? `${streakLeader.name} is on ${streakLeader.currentWinStreak} straight wins.` : 'No active player win streak right now.' },
      { title: 'Read With Caution', body: `${sampleLabel(top.games)}. Pod standings still react quickly when only a few dated games are on file.` },
    ]);

    tableBody.innerHTML = sortRows(players, 'rankingsMain', 'rank', false, mainValue, byRank).map((entry) => `
      <tr>
        <td>${entry.rank}</td>
        <td>${historyLink(entry.name, { player: entry.name })}</td>
        <td>${rating(entry.rating)}</td>
        <td>${perGame(entry.pointsPerGame)}</td>
        <td class="rankings-games-cell">${entry.games}</td>
        <td>${entry.wins}</td>
        <td>${entry.draws}</td>
        <td>${entry.currentWinStreak}</td>
        <td>${entry.bestWinStreak}</td>
        <td>${entry.kills}</td>
        <td>${entry.firstBloods}</td>
        <td>${avgPlace(entry.avgPlace)}</td>
        <td>${buildCommanderDeckLink(entry.favoriteCommander)}</td>
        <td><span class="form-dots">${entry.form.map((result) => `<span class="form-dot form-dot--${result === 'W' ? 'win' : result === 'D' ? 'draw' : 'loss'}" title="${result === 'W' ? 'Win' : result === 'D' ? 'Draw' : 'Loss'}">${result}</span>`).join('')}</span></td>
      </tr>`).join('');
  }

  function trendRow(entry, label) {
    return `
      <tr>
        <td>${label}</td>
        <td>${entry.games}</td>
        <td>${Number.isInteger(entry.points) ? entry.points : entry.points.toFixed(2)}</td>
        <td>${percent(entry.winRate)}</td>
        <td>${entry.kills}</td>
        <td>${entry.firstBloods}</td>
        <td>${avgPlace(entry.avgPlace)}</td>
      </tr>`;
  }

  function renderTrends() {
    if (!trendsSummary || !recentPlayerBody || !recentCommanderBody) return;
    const { recentPlayers, recentCommanders, recentWindow } = data;
    if (!recentWindow.games) {
      renderCards(trendsSummary, [{ title: 'No recent trend data', body: 'Play a few games and the last-10-game view will appear here.' }]);
      recentPlayerBody.innerHTML = '<tr><td colspan="7">No recent player trend data yet.</td></tr>';
      recentCommanderBody.innerHTML = '<tr><td colspan="7">No recent commander trend data yet.</td></tr>';
      return;
    }

    const leader = (rows, key, minGames = 0) => rows.filter((entry) => entry.games >= minGames)
      .sort((a, b) => b[key] - a[key] || b.points - a.points || a.name.localeCompare(b.name))[0] || null;
    const hotPlayer = leader(recentPlayers, 'winRate', 2) || recentPlayers[0];
    const hotCommander = leader(recentCommanders, 'winRate', 2) || recentCommanders[0];
    const killLeader = leader(recentPlayers, 'kills');
    const bloodLeader = leader(recentPlayers, 'firstBloods');

    renderCards(trendsSummary, [
      { title: 'Hottest Player', body: hotPlayer ? `${hotPlayer.name} is at ${percent(hotPlayer.winRate)} over the last 10 games.` : 'No player trend data yet.' },
      { title: 'Hottest Commander', body: hotCommander ? `${hotCommander.name} is at ${percent(hotCommander.winRate)} lately.` : 'No commander trend data yet.' },
      { title: 'Recent Kill Leader', body: killLeader ? `${killLeader.name} logged ${killLeader.kills} kills in the last 10 games.` : 'No recent kills logged yet.' },
      { title: 'First Blood Leader', body: bloodLeader ? `${bloodLeader.name} opened ${bloodLeader.firstBloods} games with first blood.` : 'No recent first blood leader yet.' },
      { title: 'Trend Window', body: `Recent views use the ${recentWindow.games} most recent game dates, from ${recentWindow.from || 'unknown'} to ${recentWindow.to || 'unknown'}. Backfilled older dates can move games in or out of this window.` },
    ]);

    const fallbackOrder = (a, b) => b.points - a.points || b.wins - a.wins || a.name.localeCompare(b.name);
    recentPlayerBody.innerHTML = sortRows(recentPlayers, 'recentPlayerTrends', 'points', true, trendValue, fallbackOrder)
      .map((entry) => trendRow(entry, historyLink(entry.name, { player: entry.name }))).join('')
      || '<tr><td colspan="7">No recent player trend data yet.</td></tr>';
    recentCommanderBody.innerHTML = sortRows(recentCommanders, 'recentCommanderTrends', 'points', true, trendValue, fallbackOrder)
      .map((entry) => trendRow(entry, buildCommanderDeckLink(entry.name))).join('')
      || '<tr><td colspan="7">No recent commander trend data yet.</td></tr>';
  }

  function streakRow(entry, label) {
    return `
        <tr>
          <td>${label}</td>
          <td>${entry.games}</td>
          <td>${entry.currentWinStreak}</td>
          <td>${entry.bestWinStreak}</td>
          <td>${entry.drought}</td>
          <td>${esc(entry.lastWinDate || '—')}</td>
        </tr>`;
  }

  function renderStreaks() {
    if (!streaksSummary || !playerStreaksBody || !commanderStreaksBody) return;
    const { playerStreaks, commanderStreaks } = data;
    if (!playerStreaks.length && !commanderStreaks.length) {
      renderCards(streaksSummary, [{ title: 'No streak data yet', body: 'Streaks appear once you have saved a few games.' }]);
      playerStreaksBody.innerHTML = '<tr><td colspan="6">No player streaks available yet.</td></tr>';
      commanderStreaksBody.innerHTML = '<tr><td colspan="6">No commander streaks available yet.</td></tr>';
      return;
    }

    const activePlayer = playerStreaks.find((entry) => entry.currentWinStreak > 0);
    const bestPlayer = [...playerStreaks].sort((a, b) => b.bestWinStreak - a.bestWinStreak || a.name.localeCompare(b.name))[0];
    const activeCommander = commanderStreaks.find((entry) => entry.currentWinStreak > 0);
    const drought = [...playerStreaks].sort((a, b) => b.drought - a.drought || a.name.localeCompare(b.name))[0];

    renderCards(streaksSummary, [
      { title: 'Active Player Streak', body: activePlayer ? `${activePlayer.name} has ${activePlayer.currentWinStreak} consecutive wins.` : 'No active player win streak right now.' },
      { title: 'Best Player Run', body: bestPlayer ? `${bestPlayer.name} peaked at ${bestPlayer.bestWinStreak} straight wins.` : 'No player win streaks yet.' },
      { title: 'Active Commander Streak', body: activeCommander ? `${activeCommander.name} has ${activeCommander.currentWinStreak} consecutive wins.` : 'No active commander streak right now.' },
      { title: 'Longest Drought', body: drought ? `${drought.name} has gone ${drought.drought} appearances without a win.` : 'No drought data yet.' },
    ]);

    playerStreaksBody.innerHTML = sortRows(playerStreaks, 'playerStreaks', 'currentWins', true, streakValue, byName)
      .map((entry) => streakRow(entry, historyLink(entry.name, { player: entry.name }))).join('')
      || '<tr><td colspan="6">No player streaks available yet.</td></tr>';
    commanderStreaksBody.innerHTML = sortRows(commanderStreaks, 'commanderStreaks', 'currentWins', true, streakValue, byName)
      .map((entry) => streakRow(entry, buildCommanderDeckLink(entry.name))).join('')
      || '<tr><td colspan="6">No commander streaks available yet.</td></tr>';
  }

  function render() {
    if (!hasView || !user || !data) return;
    renderMain();
    renderTrends();
    renderStreaks();
    applyResponsiveTableLabels();
  }

  async function load() {
    if (!user) return;
    const currentRequest = ++requestId;
    data = null;
    showLoading();
    try {
      const response = await fetch('/api/stats/rankings', { credentials: 'same-origin', cache: 'no-store' });
      let body = null;
      try {
        body = await response.json();
      } catch (error) {
        if (!(error instanceof SyntaxError)) throw error;
      }
      if (currentRequest !== requestId) return;
      if (response.status === 401) {
        user = null;
        showMessage('Log in to view rankings.');
        return;
      }
      if (!response.ok || !Array.isArray(body?.players)) throw new Error(body?.error || 'Rankings are unavailable.');
      await loadCommanderDeckKeys();
      if (currentRequest !== requestId) return;
      data = body;
      populateComparison();
      render();
    } catch (error) {
      if (currentRequest !== requestId) return;
      showMessage(error instanceof TypeError ? 'Unable to reach the rankings service.' : error.message);
    }
  }

  window.addEventListener('commander:auth', (event) => {
    const next = event.detail?.user || null;
    if ((next?.username || null) === (user?.username || null) && user !== undefined) return;
    user = next;
    requestId += 1;
    data = null;
    comparisonRequestId += 1;
    if (!user) {
      if (comparisonResult) comparisonResult.textContent = 'Log in to compare shared games.';
      comparisonFirst?.replaceChildren();
      comparisonSecond?.replaceChildren();
      showMessage('Log in to view rankings.');
      return;
    }
    load();
  });

  if (hasView) showMessage('Checking login...');
  comparisonType?.addEventListener('change', populateComparison);
  comparisonFirst?.addEventListener('change', invalidateComparison);
  comparisonSecond?.addEventListener('change', invalidateComparison);
  comparisonButton?.addEventListener('click', () => { void compareHeadToHead(); });

  window.CommanderRankings = {
    hasView: () => hasView,
    render,
  };
})();
