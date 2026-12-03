(function () {
  const createButton = document.getElementById('deck-library-create');
  const playerFilter = document.getElementById('deck-library-player-filter');
  const rotationFilter = document.getElementById('deck-library-rotation-filter');
  const clearFiltersButton = document.getElementById('deck-library-player-filter-clear');
  const tableBody = document.getElementById('deck-library-body');
  const columns = 7;

  let user;
  let decks = null;
  let requestId = 0;
  let applyDefaultOwner = false;

  if (createButton) {
    createButton.disabled = true;
    createButton.title = 'Deck editing is unavailable while the backend is being rebuilt.';
  }

  function esc(value) {
    return String(value ?? '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function showMessage(message) {
    if (tableBody) tableBody.innerHTML = `<tr><td colspan="${columns}">${esc(message)}</td></tr>`;
  }

  function showLoading() {
    if (!tableBody) return;
    tableBody.innerHTML = Array.from({ length: 6 }, () => `<tr>${Array.from({ length: columns }, () => '<td><span class="table-skeleton"></span></td>').join('')}</tr>`).join('');
  }

  function fillOwnerOptions(owners, selected) {
    if (!playerFilter) return;
    playerFilter.innerHTML = ['<option value="">All players</option>', ...owners.map((owner) => `<option value="${esc(owner)}"${owner === selected ? ' selected' : ''}>${esc(owner)}</option>`)].join('');
  }

  function sortDecks(list) {
    const sort = getTableSort('decks', 'updatedAt', true);
    return [...list].sort((first, second) => {
      let result;
      switch (sort.column) {
        case 'name': result = compareTextValues(first.name, second.name); break;
        case 'owner': result = compareTextValues(first.owner, second.owner); break;
        case 'commander': result = compareTextValues(first.commander?.name, second.commander?.name); break;
        case 'powerLevel': result = compareNumberValues(first.powerLevel, second.powerLevel); break;
        default: result = compareDateValues(first.updatedAt, second.updatedAt);
      }
      if (result === 0) result = compareTextValues(first.name, second.name);
      return finalizeSortResult(result, sort.descending);
    });
  }

  function render() {
    if (!tableBody || !user || !decks) return;

    const owners = [...new Set(decks.map((deck) => deck.owner).filter(Boolean))].sort((a, b) => a.localeCompare(b));
    let ownerFilter = owners.includes(playerFilter?.value) ? playerFilter.value : '';
    if (applyDefaultOwner) {
      applyDefaultOwner = false;
      const names = [user.displayName, user.username].filter(Boolean).map((name) => String(name).toLowerCase());
      ownerFilter = owners.find((owner) => owner === user.displayName)
        || owners.find((owner) => names.includes(owner.toLowerCase())) || '';
    }
    fillOwnerOptions(owners, ownerFilter);
    const status = rotationFilter?.value || 'all';

    const visible = sortDecks(decks.filter((deck) => (!ownerFilter || deck.owner === ownerFilter)
      && (status === 'all' || (status === 'active') === deck.inRotation)));
    updateSortableTableIndicators('decks');

    if (!decks.length) {
      showMessage('No built decks yet. Deck creation is unavailable while the backend is being rebuilt.');
      return;
    }
    if (!visible.length) {
      showMessage(ownerFilter ? 'No built decks found for that player and deck status.'
        : status === 'active' ? 'No active decks found.'
          : status === 'inactive' ? 'No inactive decks found.' : 'No built decks found for that filter.');
      return;
    }

    tableBody.innerHTML = visible.map((deck) => {
      const power = Number.isFinite(deck.powerLevel) ? deck.powerLevel.toFixed(1).replace(/\.0$/, '') : '—';
      const rotation = deck.inRotation ? 'In rotation' : 'Out of rotation';
      return `
      <tr>
        <td data-label="Deck">
          <span class="deck-library-name-cell">
            ${esc(deck.name)}
            <span class="deck-rotation-indicator ${deck.inRotation ? 'is-in' : 'is-out'}" role="img" aria-label="${rotation}" title="${rotation}">${deck.inRotation ? '✓' : 'X'}</span>
          </span>
        </td>
        <td data-label="Owner">${esc(deck.owner || '—')}</td>
        <td data-label="Commander">${deck.commander ? buildCommanderTextHtml(deck.commander.name, { colorIdentity: deck.commander.colorIdentity }) : '—'}</td>
        <td data-label="Power Level">${esc(power)}</td>
        <td data-label="Avg Points/Game">${deck.commander ? formatPointsPerGame(deck.pointsPerGame ?? 0) : '—'}</td>
        <td data-label="Status">${esc(deck.status)}${deck.bannedCount ? `<div class="deck-library-warning-text">${deck.bannedCount} banned</div>` : ''}</td>
        <td data-label="Actions"><a class="secondary-button deck-library-open" href="${esc(getDeckBuilderHref(deck.id))}">Open</a></td>
      </tr>`;
    }).join('');
    applyResponsiveTableLabels();
  }

  async function load() {
    if (!user) return;
    const currentRequest = ++requestId;
    decks = null;
    showLoading();
    try {
      const response = await fetch('/api/decks', { credentials: 'same-origin', cache: 'no-store' });
      let body = null;
      try {
        body = await response.json();
      } catch (error) {
        if (!(error instanceof SyntaxError)) throw error;
      }
      if (currentRequest !== requestId) return;
      if (response.status === 401) {
        user = null;
        showMessage('Log in to view decks.');
        return;
      }
      if (!response.ok || !Array.isArray(body?.decks)) throw new Error(body?.error || 'Decks are unavailable.');
      decks = body.decks;
      render();
    } catch (error) {
      if (currentRequest !== requestId) return;
      showMessage(error instanceof TypeError ? 'Unable to reach the deck service.' : error.message);
    }
  }

  function resetFilterForUserChange({ clearSelection = false } = {}) {
    if (clearSelection && playerFilter) playerFilter.value = '';
  }

  createButton?.addEventListener('click', () => {
    window.location.href = 'deckbuilder.html?new=1';
  });
  playerFilter?.addEventListener('change', render);
  rotationFilter?.addEventListener('change', render);
  clearFiltersButton?.addEventListener('click', () => {
    if (playerFilter) playerFilter.value = '';
    if (rotationFilter) rotationFilter.value = 'all';
    render();
  });

  window.addEventListener('commander:auth', (event) => {
    const next = event.detail?.user || null;
    if ((next?.username || null) === (user?.username || null) && user !== undefined) return;
    user = next;
    requestId += 1;
    decks = null;
    applyDefaultOwner = Boolean(user);
    if (!user) {
      showMessage('Log in to view decks.');
      return;
    }
    load();
  });

  if (tableBody) showMessage('Checking login...');

  window.CommanderDeckLibrary = {
    hasView: () => Boolean(tableBody),
    render,
    resetFilterForUserChange,
  };
})();
