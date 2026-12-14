(function () {
  const PAGE_SIZE = 20;
  const list = document.getElementById('history-list');
  const sortSelect = document.getElementById('history-sort');
  const sortOrderButton = document.getElementById('history-sort-order');
  const winnerFilter = document.getElementById('history-filter-winner');
  const commanderFilter = document.getElementById('history-filter-commander');
  const playerFilter = document.getElementById('history-filter-player');
  const dateFromFilter = document.getElementById('history-filter-date-from');
  const dateToFilter = document.getElementById('history-filter-date-to');
  const resetFiltersButton = document.getElementById('history-reset-filters');
  const activeFilters = document.getElementById('history-active-filters');
  const filterControls = [sortSelect, sortOrderButton, winnerFilter, commanderFilter, playerFilter, dateFromFilter, dateToFilter, resetFiltersButton];

  const state = { winner: '', commander: '', player: '', from: '', to: '', sort: 'date', descending: true };
  const SORT_KEYS = ['date', 'winner', 'players', 'totalKills'];
  let user;
  let games = [];
  let total = 0;
  let optionsUser = null;
  let requestId = 0;
  let applyDefaultPlayer = false;

  function esc(value) {
    return String(value ?? '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function readQuery() {
    const query = new URLSearchParams(window.location.search);
    const sort = query.get('sort');
    state.winner = query.get('winner') || '';
    state.commander = query.get('commander') || '';
    state.player = query.get('player') === 'all' ? '' : (query.get('player') || '');
    applyDefaultPlayer = !['winner', 'commander', 'player', 'from', 'to'].some((key) => query.has(key));
    state.from = query.get('from') || '';
    state.to = query.get('to') || '';
    state.sort = SORT_KEYS.includes(sort) ? sort : 'date';
    state.descending = query.get('order') !== 'asc';
  }

  function writeControls() {
    if (winnerFilter) winnerFilter.value = state.winner || 'all';
    if (commanderFilter) commanderFilter.value = state.commander || 'all';
    if (playerFilter) playerFilter.value = state.player || 'all';
    if (dateFromFilter) dateFromFilter.value = state.from;
    if (dateToFilter) dateToFilter.value = state.to;
    if (sortSelect) sortSelect.value = state.sort;
    updateSortOrderLabel();
  }

  function readControls() {
    const value = (element) => (element?.value && element.value !== 'all' ? element.value : '');
    state.winner = value(winnerFilter);
    state.commander = value(commanderFilter);
    state.player = value(playerFilter);
    state.from = dateFromFilter?.value || '';
    state.to = dateToFilter?.value || '';
    state.sort = SORT_KEYS.includes(sortSelect?.value) ? sortSelect.value : 'date';
  }

  function getCurrentFilters() {
    return { winner: state.winner, commander: state.commander, player: state.player, from: state.from, to: state.to };
  }

  function updateSortOrderLabel() {
    if (!sortOrderButton) return;
    sortOrderButton.textContent = state.sort === 'date'
      ? (state.descending ? 'Newest first' : 'Oldest first')
      : (state.descending ? 'Descending' : 'Ascending');
  }

  function buildParams(offset) {
    const params = new URLSearchParams();
    Object.entries(getCurrentFilters()).forEach(([key, value]) => { if (value) params.set(key, value); });
    params.set('sort', state.sort);
    params.set('order', state.descending ? 'desc' : 'asc');
    if (offset) params.set('offset', String(offset));
    params.set('limit', String(PAGE_SIZE));
    return params;
  }

  function syncQuery() {
    const params = buildParams(0);
    if (!state.player) params.set('player', 'all');
    params.delete('limit');
    const isDefaultSort = state.sort === 'date' && state.descending;
    if (isDefaultSort) { params.delete('sort'); params.delete('order'); }
    const query = params.toString();
    const next = `${window.location.pathname}${query ? `?${query}` : ''}`;
    if (next !== `${window.location.pathname}${window.location.search}`) window.history.replaceState({}, '', next);
  }

  async function getJson(url) {
    const response = await fetch(url, { credentials: 'same-origin', cache: 'no-store' });
    let data = null;
    try {
      data = await response.json();
    } catch (error) {
      if (!(error instanceof SyntaxError)) throw error;
    }
    if (response.status === 401) {
      const error = new Error('Login required.');
      error.status = 401;
      throw error;
    }
    if (!response.ok || !data) throw new Error(data?.error || 'Game history is unavailable.');
    return data;
  }

  function setControlsDisabled(disabled) {
    filterControls.forEach((control) => { if (control) control.disabled = disabled; });
  }

  function buildFilterOptions(select, values, label, selected) {
    if (!select) return;
    const options = [...values];
    if (selected && !options.includes(selected)) options.unshift(selected);
    select.innerHTML = [`<option value="all">All ${label}</option>`,
      ...options.map((value) => `<option value="${esc(value)}">${esc(value)}</option>`)].join('');
    select.value = selected || 'all';
  }

  async function loadOptions() {
    if (optionsUser === user.username) return;
    const options = await getJson('/api/games/options');
    if (applyDefaultPlayer) {
      applyDefaultPlayer = false;
      const own = options.players.find((name) => name.toLowerCase() === String(user.username).toLowerCase());
      if (own) { state.player = own; writeControls(); }
    }
    buildFilterOptions(winnerFilter, options.winners, 'winners', state.winner);
    buildFilterOptions(commanderFilter, options.commanders, 'commanders', state.commander);
    buildFilterOptions(playerFilter, options.players, 'players', state.player);
    optionsUser = user.username;
  }

  function showMessage(message) {
    activeFilters.innerHTML = '';
    list.innerHTML = `<p class="history-empty-state">${esc(message)}</p>`;
  }

  function renderActiveFilters() {
    const filters = getCurrentFilters();
    const active = [
      filters.winner ? `Winner: ${filters.winner}` : '',
      filters.commander ? `Commander: ${filters.commander}` : '',
      filters.player ? `Player: ${filters.player}` : '',
      filters.from ? `From: ${filters.from}` : '',
      filters.to ? `To: ${filters.to}` : '',
    ].filter(Boolean);
    const summary = `Showing ${games.length} of ${total} ${active.length ? 'matching ' : ''}game${total === 1 ? '' : 's'}.`;
    activeFilters.innerHTML = `<p class="history-active-filter-summary">${summary}</p>${active.length
      ? `<div class="history-active-filter-list" aria-label="Active history filters">${active.map((label) => `<span class="history-active-filter-chip">${esc(label)}</span>`).join('')}</div>`
      : ''}`;
  }

  function renderGame(game) {
    const date = esc(game.date || 'Unknown date');
    const rows = Array.isArray(game.rows) ? game.rows : [];
    const playerRows = rows.map((row) => `
        <tr>
          <td>${esc(row.player)}</td>
          <td>${esc(row.commander)}</td>
          <td>${row.place || '—'}</td>
          <td>${typeof row.kills === 'number' ? row.kills : 0}</td>
          <td>${esc((row.killed || []).join(', '))}</td>
        </tr>`).join('');
    return `
    <article class="history-item">
      <div class="row history-item-meta">
        <h3>${date}</h3>
        <div class="history-item-facts" aria-label="Game summary">
          <span class="history-item-fact">${game.result === 'draw' ? 'Result: Draw' : `Winner: ${esc(game.winner || '—')}`}</span>
          <span class="history-item-fact">${rows.length} players</span>
          <span class="history-item-fact">${game.totalKills || 0} kills</span>
          ${game.endingTurn ? `<span class="history-item-fact">Ended on turn ${game.endingTurn}</span>` : ''}
          <span class="history-item-fact">First blood: ${esc(game.firstBlood || 'None')}</span>
        </div>
      </div>
      <p>${game.notes ? esc(game.notes) : 'No notes recorded.'}</p>
      <div class="actions history-item-actions">
        <a class="secondary-button" href="index.html?editId=${encodeURIComponent(game.id)}">Edit</a>
        ${user?.isAdmin ? `<button type="button" class="secondary-button history-delete" data-game-id="${esc(game.id)}">Delete</button>` : ''}
      </div>
      <table class="player-table history-game-table" aria-label="Players for game on ${date}">
        <thead>
          <tr>
            <th scope="col">Player</th>
            <th scope="col">Commander</th>
            <th scope="col">Place</th>
            <th scope="col">Kills</th>
            <th scope="col">Killed</th>
          </tr>
        </thead>
        <tbody>${playerRows}</tbody>
      </table>
    </article>`;
  }

  function render() {
    renderActiveFilters();
    if (!games.length) {
      list.innerHTML = '<p class="history-empty-state">No games match the current filters.</p>';
      return;
    }
    list.innerHTML = games.map(renderGame).join('')
      + (games.length < total ? '<button type="button" id="history-load-more" class="secondary-button">Show more games</button>' : '');
  }

  async function load(append = false) {
    if (!user) return;
    const currentRequest = ++requestId;
    if (!append) {
      games = [];
      total = 0;
      activeFilters.innerHTML = '';
      list.innerHTML = '<p>Loading saved games...</p>';
    }
    setControlsDisabled(true);
    try {
      await loadOptions();
      const result = await getJson(`/api/games?${buildParams(append ? games.length : 0)}`);
      if (currentRequest !== requestId) return;
      games = append ? [...games, ...result.games] : result.games;
      total = result.total;
      syncQuery();
      render();
    } catch (error) {
      if (currentRequest !== requestId) return;
      if (error.status === 401) {
        user = null;
        showMessage('Log in to view the game history.');
      } else {
        showMessage(error instanceof TypeError ? 'Unable to reach the game history service.' : error.message);
      }
    } finally {
      if (currentRequest === requestId) setControlsDisabled(false);
    }
  }

  function reloadFromControls() {
    readControls();
    updateSortOrderLabel();
    load();
  }

  [sortSelect, winnerFilter, commanderFilter, playerFilter, dateFromFilter, dateToFilter].forEach((control) => {
    control?.addEventListener('change', reloadFromControls);
  });
  sortOrderButton?.addEventListener('click', () => {
    state.descending = !state.descending;
    updateSortOrderLabel();
    load();
  });
  resetFiltersButton?.addEventListener('click', () => {
    Object.assign(state, { winner: '', commander: '', player: '', from: '', to: '', sort: 'date', descending: true });
    applyDefaultPlayer = true;
    optionsUser = null;
    writeControls();
    load();
  });
  async function deleteGame(button) {
    const game = games.find((entry) => entry.id === button.dataset.gameId);
    if (!game) return;
    const confirmed = await promptLiveConfirm(`Delete the ${game.date} ${game.result === 'draw' ? 'drawn game' : `game won by ${game.winner || 'unknown'}`}? An administrator can restore it from Deck Lists for 90 days.`, {
      title: 'Delete game?', confirmLabel: 'Delete game',
    });
    if (!confirmed) return;
    button.disabled = true;
    try {
      const response = await fetch(`/api/games?id=${encodeURIComponent(game.id)}`, { method: 'DELETE', credentials: 'same-origin' });
      if (!response.ok) {
        const data = await response.json().catch(() => ({}));
        await promptLiveAlert(data.error || 'The game could not be deleted.', 'Unable to delete game');
        button.disabled = false;
        return;
      }
      optionsUser = null;
      load();
    } catch {
      await promptLiveAlert('The game could not be deleted. Check your connection and try again.', 'Unable to delete game');
      button.disabled = false;
    }
  }

  list?.addEventListener('click', (event) => {
    if (event.target.closest('#history-load-more')) load(true);
    const deleteButton = event.target.closest('.history-delete');
    if (deleteButton) deleteGame(deleteButton);
  });
  window.addEventListener('commander:auth', (event) => {
    const next = event.detail?.user || null;
    if ((next?.username || null) === (user?.username || null) && user !== undefined) return;
    user = next;
    requestId += 1;
    if (!user) {
      optionsUser = null;
      games = [];
      total = 0;
      setControlsDisabled(false);
      showMessage('Log in to view the game history.');
      return;
    }
    load();
  });
  window.addEventListener('popstate', () => {
    readQuery();
    optionsUser = null;
    writeControls();
    load();
  });

  if (list) {
    readQuery();
    writeControls();
    list.innerHTML = '<p>Checking login...</p>';
  }

  window.CommanderHistory = {
    hasView: () => Boolean(list),
    getCurrentFilters,
  };
})();
