(function () {
  const createButton = document.getElementById('deck-library-create');
  const importLocalButton = document.getElementById('deck-library-import-local');
  const importLocalStatus = document.getElementById('deck-library-import-status');
  const playerFilter = document.getElementById('deck-library-player-filter');
  const commanderFilter = document.getElementById('deck-library-commander-filter');
  const partnerStatus = document.getElementById('deck-library-partner-status');
  const rotationFilter = document.getElementById('deck-library-rotation-filter');
  const clearFiltersButton = document.getElementById('deck-library-player-filter-clear');
  const tableBody = document.getElementById('deck-library-body');
  const recoveryRefresh = document.getElementById('recovery-refresh');
  const recoveryStatus = document.getElementById('recovery-status');
  const recoveryList = document.getElementById('recovery-list');
  const columns = 10;

  let user;
  let decks = null;
  let requestId = 0;
  let recoveryRequestId = 0;
  let applyDefaultOwner = false;
  const linkedCommander = new URLSearchParams(window.location.search).get('commander') || '';
  if (commanderFilter) commanderFilter.value = linkedCommander;

  if (createButton) {
    createButton.disabled = true;
    createButton.title = 'Log in to create a deck.';
  }
  if (importLocalButton) importLocalButton.disabled = true;

  async function loadRecovery() {
    if (!recoveryList || !recoveryStatus) return;
    const request = ++recoveryRequestId;
    recoveryList.replaceChildren();
    if (!user) {
      recoveryStatus.textContent = 'Log in to view recoverable items.';
      return;
    }
    recoveryStatus.textContent = 'Loading deleted items...';
    try {
      const response = await fetch('/api/recovery', { credentials: 'same-origin', cache: 'no-store' });
      const data = await response.json();
      if (!response.ok) throw new Error(data.error || 'Unable to load deleted items.');
      if (request !== recoveryRequestId) return;
      const entries = [
        ...data.decks.map((deck) => ({ type: 'deck', id: deck.id, label: `${deck.name} (${deck.owner_user_id})`, expires: deck.expires_at })),
        ...data.games.map((game) => ({ type: 'game', id: game.id, label: `${game.date}, winner: ${game.winner || 'draw'}`, expires: game.expires_at })),
      ];
      recoveryStatus.textContent = entries.length ? `${entries.length} recoverable item(s).` : 'No recoverable items.';
      for (const entry of entries) {
        const row = document.createElement('div');
        const label = document.createElement('span');
        label.textContent = `${entry.type === 'game' ? 'Game' : 'Deck'}: ${entry.label} — expires ${new Date(entry.expires).toLocaleString()} `;
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'secondary-button';
        button.textContent = 'Restore';
        button.addEventListener('click', async () => {
          const confirmed = await promptLiveConfirm(`Restore ${entry.type} "${entry.label}"?`, { title: 'Restore deleted item', confirmLabel: 'Restore' });
          if (!confirmed) return;
          button.disabled = true;
          try {
            const result = await fetch('/api/recovery', {
              method: 'POST', credentials: 'same-origin', headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({ type: entry.type, id: entry.id }),
            });
            const body = await result.json();
            if (!result.ok) throw new Error(body.error || 'Restore failed.');
            await loadRecovery();
            if (entry.type === 'deck') await load();
          } catch (error) {
            recoveryStatus.textContent = error.message || 'Restore failed.';
            button.disabled = false;
          }
        });
        row.append(label, button);
        recoveryList.appendChild(row);
      }
    } catch (error) {
      if (request === recoveryRequestId) recoveryStatus.textContent = error.message || 'Unable to load deleted items.';
    }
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
        case 'efficiency': result = compareNumberValues(first.efficiency, second.efficiency); break;
        case 'bracket': result = compareNumberValues(first.bracket, second.bracket); break;
        case 'score': result = compareNumberValues(first.score, second.score); break;
        default: result = compareDateValues(first.updatedAt, second.updatedAt);
      }
      if (result === 0 || Number.isNaN(result)) result = compareTextValues(first.name, second.name);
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
    const commander = getIdentityKey(commanderFilter?.value || '');
    const exactCommander = commander && commander === getIdentityKey(linkedCommander);
    if (partnerStatus) {
      partnerStatus.hidden = !commander || !decks.some((deck) => deck.partnerMetadataMissing);
      partnerStatus.textContent = partnerStatus.hidden ? '' : 'Some partner commanders have not been indexed yet; results may be incomplete.';
    }

    const visible = sortDecks(decks.filter((deck) => (!ownerFilter || deck.owner === ownerFilter)
      && (status === 'all' || (status === 'active') === deck.inRotation)
      && (!commander || [deck.commander?.name, deck.secondCommanderName]
        .some((name) => exactCommander ? getIdentityKey(name) === commander : getIdentityKey(name).includes(commander)))));
    updateSortableTableIndicators('decks');

    if (!decks.length) {
      showMessage('No built decks yet. Create a deck to get started.');
      return;
    }
    if (!visible.length) {
      showMessage(commander ? 'No built decks found for that commander and the selected filters.'
        : ownerFilter ? 'No built decks found for that player and deck status.'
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
        <td data-label="Commander">${deck.commander ? buildCommanderTextHtml(deck.commander.name, { colorIdentity: deck.commander.colorIdentity }) : '—'}${deck.secondCommanderName ? ` / ${buildCommanderTextHtml(deck.secondCommanderName)}` : ''}</td>
        <td data-label="Power Level">${esc(power)}</td>
        <td data-label="Efficiency">${esc(deck.efficiency ?? '—')}</td>
        <td data-label="Bracket">${esc(deck.bracket ?? '—')}</td>
        <td data-label="Score">${esc(deck.score ?? '—')}</td>
        <td data-label="Avg Points/Game">${deck.commander ? formatPointsPerGame(deck.pointsPerGame ?? 0) : '—'}</td>
        <td data-label="Status">${esc(deck.status === 'Banned cards found' ? 'Saved ban flag — verify in Deck Builder' : deck.status)}${deck.bannedCount ? `<div class="deck-library-warning-text">${deck.bannedCount} saved ban flag(s)</div>` : ''}</td>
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
      const message = error instanceof TypeError ? 'Unable to reach the deck service.' : error.message;
      showMessage(message);
    }
  }

  function resetFilterForUserChange({ clearSelection = false } = {}) {
    if (clearSelection && playerFilter) playerFilter.value = '';
  }

  createButton?.addEventListener('click', () => {
    window.location.href = 'deckbuilder.html?new=1';
  });
  importLocalButton?.addEventListener('click', async () => {
    if (!user || !importLocalStatus) return;
    let records;
    try {
      const state = JSON.parse(localStorage.getItem('commanderTrackerGames') || 'null');
      const separate = JSON.parse(localStorage.getItem('commanderDeckRecords') || 'null');
      if (state !== null && typeof state !== 'object') {
        throw new Error('The saved browser state is not a deck record.');
      }
      if (state?.decks != null && !Array.isArray(state.decks)) throw new Error('The saved browser state has an invalid deck list.');
      if (separate !== null && !Array.isArray(separate)) throw new Error('The saved browser deck list is invalid.');
      records = [...(Array.isArray(state?.decks) ? state.decks : []), ...(separate || [])];
    } catch (error) {
      importLocalStatus.textContent = error instanceof Error ? `Cannot read browser decks: ${error.message}` : 'Cannot read browser decks.';
      return;
    }
    const importingUsername = user.username;
    const byId = new Map();
    const ambiguous = new Set();
    records.forEach((deck) => {
      if (!deck?.id || deck.ownerUserId !== importingUsername) return;
      if (byId.has(deck.id) && JSON.stringify(byId.get(deck.id)) !== JSON.stringify(deck)) ambiguous.add(deck.id);
      else byId.set(deck.id, deck);
    });
    const owned = [...byId.values()].filter((deck) => !ambiguous.has(deck.id));
    if (!owned.length) {
      importLocalStatus.textContent = ambiguous.size
        ? `${ambiguous.size} deck(s) have conflicting browser copies; none were imported.`
        : 'No browser decks owned by this account were found.';
      return;
    }
    const confirmed = await promptLiveConfirm(
      `Import up to ${owned.length} browser deck(s)? Existing server decks will not be overwritten. Browser copies will be kept.`,
      { title: 'Import browser decks', confirmLabel: 'Import decks' },
    );
    if (!confirmed) return;
    importLocalButton.disabled = true;
    let imported = 0;
    let skipped = 0;
    try {
      for (const deck of owned) {
        if (user?.username !== importingUsername) throw new Error('Login changed; import stopped.');
        const response = await fetch('/api/decks/detail', {
          method: 'PUT', credentials: 'same-origin', cache: 'no-store',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ deck, revision: null }),
        });
        const result = await response.json();
        if (response.status === 409) { skipped += 1; continue; }
        if (!response.ok) throw new Error(result.error || 'Unable to import a browser deck.');
        imported += 1;
      }
      importLocalStatus.textContent = `Imported ${imported} deck(s); ${skipped} already exist on the server; ${ambiguous.size} have conflicting browser copies. Browser copies were kept.`;
      await load();
    } catch (error) {
      importLocalStatus.textContent = `Imported ${imported} deck(s); ${skipped} already existed. ${error instanceof Error ? error.message : 'Import failed.'} Browser copies were kept.`;
      await load();
    } finally {
      importLocalButton.disabled = !user;
    }
  });
  playerFilter?.addEventListener('change', render);
  commanderFilter?.addEventListener('input', render);
  rotationFilter?.addEventListener('change', render);
  clearFiltersButton?.addEventListener('click', () => {
    if (playerFilter) playerFilter.value = '';
    if (commanderFilter) commanderFilter.value = '';
    if (rotationFilter) rotationFilter.value = 'all';
    render();
  });
  recoveryRefresh?.addEventListener('click', () => { void loadRecovery(); });

  window.addEventListener('commander:auth', (event) => {
    const next = event.detail?.user || null;
    if ((next?.username || null) === (user?.username || null) && user !== undefined) return;
    user = next;
    recoveryRequestId += 1;
    if (recoveryList) recoveryList.replaceChildren();
    if (recoveryStatus) recoveryStatus.textContent = user ? 'Load deleted items to view available recovery.' : 'Log in to view recoverable items.';
    if (createButton) {
      createButton.disabled = !user;
      createButton.title = user ? '' : 'Log in to create a deck.';
    }
    if (importLocalButton) importLocalButton.disabled = !user;
    requestId += 1;
    decks = null;
    applyDefaultOwner = Boolean(user) && !commanderFilter?.value;
    if (!user) {
      if (partnerStatus) partnerStatus.hidden = true;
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
