(function () {
  const tableBody = document.getElementById('player-stats-body');
  const COLUMNS = 13;
  let user;
  let players = null;
  let requestId = 0;

  function esc(value) {
    return String(value ?? '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function historyLink(label, params) {
    if (!label) return '—';
    return `<a class="history-drilldown-link" href="history.html?${esc(new URLSearchParams(params))}">${esc(label)}</a>`;
  }

  function percent(value) {
    return `${Number.isFinite(value) ? value.toFixed(1) : '0.0'}%`;
  }

  function showMessage(message) {
    if (tableBody) tableBody.innerHTML = `<tr><td colspan="${COLUMNS}">${esc(message)}</td></tr>`;
  }

  function sortValue(row, column) {
    switch (column) {
      case 'player': return row.player;
      case 'wins': return row.wins;
      case 'draws': return row.draws;
      case 'winRate': return row.winRate;
      case 'firstBlood': return row.firstBloods;
      case 'favoriteCommander': return row.favoriteCommander;
      case 'nemesis': return row.nemesis;
      case 'victim': return row.victim;
      case 'kills': return row.kills;
      case 'kd': return row.killsPerGame;
      case 'avgWinTurn': return row.avgWinTurn;
      case 'bestDeck': return row.bestDeck?.commander || '';
      default: return row.games;
    }
  }

  function render() {
    if (!tableBody || !user || !players) return;
    if (!players.length) {
      showMessage('No player stats available.');
      return;
    }
    const sort = getTableSort('playerStats', 'games', true);
    const rows = [...players].sort((a, b) => {
      const first = sortValue(a, sort.column);
      const second = sortValue(b, sort.column);
      let result = typeof first === 'string' ? compareTextValues(first, second) : compareNumberValues(first, second);
      if (result === 0) result = compareTextValues(a.player, b.player);
      return finalizeSortResult(result, sort.descending);
    });
    tableBody.innerHTML = rows.map((row) => `
        <tr>
          <td>${historyLink(row.player, { player: row.player })}</td>
          <td>${row.games}</td>
          <td>${row.wins}</td>
          <td>${row.draws}</td>
          <td>${percent(row.winRate)}</td>
          <td>${row.firstBloods}</td>
          <td>${buildCommanderDeckLink(row.favoriteCommander)}</td>
          <td>${esc(row.nemesis) || '—'}</td>
          <td>${esc(row.victim) || '—'}</td>
          <td>${row.kills}</td>
          <td>${row.killsPerGame.toFixed(1)}</td>
          <td>${row.avgWinTurn ? row.avgWinTurn.toFixed(2) : '—'}</td>
          <td><span>${row.bestDeck ? `${buildCommanderDeckLink(row.bestDeck.commander)} (${percent(row.bestDeck.winRate)} from ${row.bestDeck.games})` : '—'}</span></td>
        </tr>`).join('');
    updateSortableTableIndicators('playerStats');
    applyResponsiveTableLabels();
  }

  async function load() {
    if (!user) return;
    const currentRequest = ++requestId;
    players = null;
    showMessage('Loading player stats...');
    try {
      const response = await fetch('/api/stats/players', { credentials: 'same-origin', cache: 'no-store' });
      let data = null;
      try {
        data = await response.json();
      } catch (error) {
        if (!(error instanceof SyntaxError)) throw error;
      }
      if (currentRequest !== requestId) return;
      if (response.status === 401) {
        user = null;
        showMessage('Log in to view player stats.');
        return;
      }
      if (!response.ok || !Array.isArray(data?.players)) throw new Error(data?.error || 'Player stats are unavailable.');
      await loadCommanderDeckKeys();
      if (currentRequest !== requestId) return;
      players = data.players;
      render();
    } catch (error) {
      if (currentRequest !== requestId) return;
      showMessage(error instanceof TypeError ? 'Unable to reach the player stats service.' : error.message);
    }
  }

  window.addEventListener('commander:auth', (event) => {
    const next = event.detail?.user || null;
    if ((next?.username || null) === (user?.username || null) && user !== undefined) return;
    user = next;
    requestId += 1;
    players = null;
    if (!user) {
      showMessage('Log in to view player stats.');
      return;
    }
    load();
  });

  if (tableBody) showMessage('Checking login...');

  window.CommanderPlayerStats = {
    hasView: () => Boolean(tableBody),
    render,
  };
})();
