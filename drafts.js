(function () {
  const draftEntryForm = document.getElementById('draft-entry-form');
  const draftPlayerInput = document.getElementById('draft-player');
  const draftSetInput = document.getElementById('draft-set');
  const draftSetStatus = document.getElementById('draft-set-status');
  const draftDateInput = document.getElementById('draft-date');
  const draftPlacementInput = document.getElementById('draft-placement');
  const draftWinsInput = document.getElementById('draft-wins');
  const draftLossesInput = document.getElementById('draft-losses');
  const draftTiesInput = document.getElementById('draft-ties');
  const draftEntryStatus = document.getElementById('draft-entry-status');
  const draftSummaryBody = document.getElementById('draft-summary-body');
  const draftSummaryEmpty = document.getElementById('draft-summary-empty');
  const draftResultsBody = document.getElementById('draft-results-body');
  const draftResultsEmpty = document.getElementById('draft-results-empty');
  const draftFilterPlayer = document.getElementById('draft-filter-player');
  const draftFilterSet = document.getElementById('draft-filter-set');
  const draftClearFiltersButton = document.getElementById('draft-clear-filters');
  const draftPodEvents = document.getElementById('draft-pod-events');
  const draftPodPlayers = document.getElementById('draft-pod-players');
  const draftPodRecord = document.getElementById('draft-pod-record');
  const draftPodPoints = document.getElementById('draft-pod-points');
  const submitButton = draftEntryForm.querySelector('button[type="submit"]');
  const importButton = document.getElementById('draft-import');
  let officialSets = [];
  let results = [];
  let user = null;
  let generation = 0;
  let busy = false;
  let browserResults = [];
  let playerOptions = [];
  let browserStorageError = '';
  const colorOptions = [
    { code: 'W', name: 'White' },
    { code: 'U', name: 'Blue' },
    { code: 'B', name: 'Black' },
    { code: 'R', name: 'Red' },
    { code: 'G', name: 'Green' },
  ];

  function getLocalDateValue() {
    const now = new Date();
    const month = String(now.getMonth() + 1).padStart(2, '0');
    const day = String(now.getDate()).padStart(2, '0');
    return `${now.getFullYear()}-${month}-${day}`;
  }

  function escapeHtml(value) {
    return String(value ?? '').replace(/[&<>"']/g, (char) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[char]);
  }

  async function requestJson(url, options = {}) {
    const response = await fetch(url, {
      credentials: 'same-origin', cache: 'no-store', ...options,
      headers: { Accept: 'application/json', ...(options.body ? { 'Content-Type': 'application/json' } : {}) },
    });
    const body = await response.json();
    if (!response.ok) throw new Error(body.error || `Request failed (${response.status}).`);
    return body;
  }

  function setBusy(value) {
    busy = value;
    submitButton.disabled = value || !user || !officialSets.length;
    importButton.disabled = value || !user;
    draftResultsBody.querySelectorAll('button').forEach((button) => { button.disabled = value; });
  }

  function getEventPoints(result) {
    return (result.wins * 3) + result.ties;
  }

  function getPlayerKey(player) {
    return String(player || '').trim().toLocaleLowerCase();
  }

  function updateFilterOptions(results) {
    if (draftFilterPlayer) {
      const selectedPlayer = draftFilterPlayer.value;
      const players = new Map();
      results.forEach((result) => {
        const key = getPlayerKey(result.player);
        if (key && !players.has(key)) {
          players.set(key, result.player);
        }
      });
      const playerOptions = [...players.entries()].sort((first, second) => first[1].localeCompare(second[1]));
      draftFilterPlayer.innerHTML = [
        '<option value="">All players</option>',
        ...playerOptions.map(([key, name]) => `<option value="${escapeHtml(key)}">${escapeHtml(name)}</option>`),
      ].join('');
      if (players.has(selectedPlayer)) {
        draftFilterPlayer.value = selectedPlayer;
      }
    }

  }

  function getFilteredResults(results) {
    const selectedPlayer = draftFilterPlayer?.value || '';
    const selectedSet = String(draftFilterSet?.value || '').trim().toLocaleLowerCase();
    return results.filter((result) => {
      if (selectedPlayer && getPlayerKey(result.player) !== selectedPlayer) {
        return false;
      }
      return !selectedSet || String(result.setName || '').toLocaleLowerCase().includes(selectedSet);
    });
  }

  function formatRecord(wins, losses, ties) {
    return `${wins}-${losses}-${ties}`;
  }

  function formatAverage(value) {
    return Number(value).toFixed(1);
  }

  function renderColorChips(colors) {
    const selectedColors = colorOptions.filter((option) => colors.includes(option.code));
    if (!selectedColors.length) {
      return '<span aria-label="No colors recorded">—</span>';
    }

    return `<span class="draft-color-list">${selectedColors.map((option) => `<span class="draft-color-chip draft-color-chip-${option.code}" title="${option.name}" aria-label="${option.name}">${option.code}</span>`).join('')}</span>`;
  }

  function groupResultsByPlayer(results) {
    const groups = new Map();
    results.forEach((result) => {
      const player = String(result.player || '').trim();
      if (!player) {
        return;
      }

      const playerKey = getPlayerKey(player);
      if (!groups.has(playerKey)) {
        groups.set(playerKey, {
          player,
          events: 0,
          wins: 0,
          losses: 0,
          ties: 0,
          totalPlacement: 0,
          bestPlacement: Infinity,
          totalPoints: 0,
          bestRecord: null,
          colorCounts: new Map(),
        });
      }

      const group = groups.get(playerKey);
      const eventPoints = getEventPoints(result);
      group.events += 1;
      group.wins += result.wins;
      group.losses += result.losses;
      group.ties += result.ties;
      group.totalPlacement += result.placement;
      group.bestPlacement = Math.min(group.bestPlacement, result.placement);
      group.totalPoints += eventPoints;
      result.colors.forEach((color) => group.colorCounts.set(color, (group.colorCounts.get(color) || 0) + 1));

      const currentBest = group.bestRecord;
      if (
        !currentBest
        || eventPoints > currentBest.points
        || (eventPoints === currentBest.points && result.wins > currentBest.wins)
        || (eventPoints === currentBest.points && result.wins === currentBest.wins && result.losses < currentBest.losses)
      ) {
        group.bestRecord = {
          wins: result.wins,
          losses: result.losses,
          ties: result.ties,
          points: eventPoints,
        };
      }
    });

    return [...groups.values()];
  }

  function getFavoriteColors(group) {
    const highestFrequency = Math.max(0, ...group.colorCounts.values());
    return colorOptions
      .filter((option) => highestFrequency > 0 && group.colorCounts.get(option.code) === highestFrequency)
      .map((option) => option.code);
  }

  function renderSummary(results) {
    if (!draftSummaryBody) {
      return;
    }

    const groups = groupResultsByPlayer(results)
      .sort((first, second) => {
        const firstAveragePoints = first.totalPoints / first.events;
        const secondAveragePoints = second.totalPoints / second.events;
        return secondAveragePoints - firstAveragePoints
          || (first.totalPlacement / first.events) - (second.totalPlacement / second.events)
          || first.player.localeCompare(second.player);
      });

    draftSummaryBody.innerHTML = groups.map((group) => {
      const averageRecord = [group.wins, group.losses, group.ties]
        .map((value) => formatAverage(value / group.events))
        .join('-');
      const bestRecord = group.bestRecord
        ? `${formatRecord(group.bestRecord.wins, group.bestRecord.losses, group.bestRecord.ties)} (${group.bestRecord.points} pts)`
        : '—';

      return `<tr>
        <td data-label="Player">${escapeHtml(group.player)}</td>
        <td data-label="Events">${group.events}</td>
        <td data-label="Average record">${averageRecord}</td>
        <td data-label="Average placement">${formatAverage(group.totalPlacement / group.events)}</td>
        <td data-label="Best placement">${group.bestPlacement}</td>
        <td data-label="Best record" class="draft-best-record">${bestRecord}</td>
        <td data-label="Favorite colors">${renderColorChips(getFavoriteColors(group))}</td>
        <td data-label="Average points">${formatAverage(group.totalPoints / group.events)}</td>
      </tr>`;
    }).join('');

    draftSummaryEmpty.hidden = groups.length > 0;
  }

  function renderResults(results) {
    if (!draftResultsBody) {
      return;
    }

    const sortedResults = results.slice().sort((first, second) =>
      String(second.date || '').localeCompare(String(first.date || ''))
      || first.setName.localeCompare(second.setName)
      || first.player.localeCompare(second.player));

    draftResultsBody.innerHTML = sortedResults.map((result) => `
      <tr>
        <td data-label="Date">${escapeHtml(result.date || '—')}</td>
        <td data-label="Player">${escapeHtml(result.player)}</td>
        <td data-label="Set">${escapeHtml(result.setName)}</td>
        <td data-label="Record">${formatRecord(result.wins, result.losses, result.ties)}</td>
        <td data-label="Placement">${result.placement}</td>
        <td data-label="Colors">${renderColorChips(result.colors)}</td>
        <td data-label="Points">${getEventPoints(result)}</td>
        ${user?.isAdmin ? `<td data-label="Actions"><button type="button" class="draft-delete-button" data-draft-delete="${escapeHtml(result.id)}" aria-label="Delete ${escapeHtml(result.player)}'s ${escapeHtml(result.setName)} result">Delete</button></td>` : '<td></td>'}
      </tr>`).join('');

    draftResultsEmpty.textContent = (draftFilterPlayer.value || draftFilterSet.value.trim()) ? 'No events match these filters.' : 'No events recorded yet.';
    draftResultsEmpty.hidden = sortedResults.length > 0;
  }

  function renderPodOverview(results) {
    if (!draftPodEvents) {
      return;
    }

    const players = new Set(results.map((result) => getPlayerKey(result.player)).filter(Boolean));
    const wins = results.reduce((total, result) => total + result.wins, 0);
    const losses = results.reduce((total, result) => total + result.losses, 0);
    const ties = results.reduce((total, result) => total + result.ties, 0);
    const points = results.reduce((total, result) => total + getEventPoints(result), 0);
    draftPodEvents.textContent = String(results.length);
    draftPodPlayers.textContent = String(players.size);
    draftPodRecord.textContent = formatRecord(wins, losses, ties);
    draftPodPoints.textContent = String(points);
  }

  function render() {
    const allResults = results;
    updateFilterOptions(allResults);
    const filteredResults = getFilteredResults(allResults);
    renderPodOverview(filteredResults);
    renderSummary(filteredResults);
    renderResults(filteredResults);
  }

  function setStatus(message, tone = 'muted') {
    if (!draftEntryStatus) {
      return;
    }

    draftEntryStatus.textContent = message;
    draftEntryStatus.className = `draft-entry-status status-${tone}`;
  }

  async function handleEntrySubmit(event) {
    event.preventDefault();
    const wins = Number(draftWinsInput?.value);
    const losses = Number(draftLossesInput?.value);
    const ties = Number(draftTiesInput?.value);
    const placement = Number(draftPlacementInput?.value);
    const player = String(draftPlayerInput?.value || '').trim();
    const requestedSetName = String(draftSetInput?.value || '').trim();
    const selectedSet = officialSets.find((set) => set.name.toLocaleLowerCase() === requestedSetName.toLocaleLowerCase());
    const setCode = selectedSet?.code || '';
    const setName = selectedSet?.name || '';

    const validationReason = !player ? 'draft-player'
      : !setName || !setCode ? 'draft-set'
        : !Number.isSafeInteger(wins) || wins < 0
          || !Number.isSafeInteger(losses) || losses < 0
          || !Number.isSafeInteger(ties) || ties < 0 ? 'draft-record'
          : !Number.isSafeInteger(placement) || placement < 1 ? 'draft-placement' : '';
    if (validationReason) {
      window.CommanderAudit?.failure('validation', { reason: validationReason });
      setStatus('Check the player, set, record, and placement values.', 'error');
      return;
    }

    const colors = Array.from(draftEntryForm.querySelectorAll('input[name="draft-color"]:checked'))
      .map((input) => input.value);
    setBusy(true);
    let saved = false;
    try {
      await requestJson('/api/drafts', { method: 'POST', body: JSON.stringify({
      date: draftDateInput?.value || getLocalDateValue(),
      player,
      setCode,
      setName,
      wins,
      losses,
      ties,
      placement,
      colors,
      }) });
      saved = true;
      results = (await requestJson('/api/drafts')).results;
      draftEntryForm.reset();
      draftDateInput.value = getLocalDateValue();
      draftPlayerInput.value = user.displayName;
      render();
      setStatus(`Saved ${formatRecord(wins, losses, ties)} for ${player}.`, 'success');
    } catch (error) {
      setStatus(saved ? `Result was saved, but refreshing failed: ${error.message}` : error.message, 'error');
    } finally {
      setBusy(false);
    }
  }

  async function handleResultsClick(event) {
    const deleteButton = event.target.closest('[data-draft-delete]');
    if (!deleteButton) {
      return;
    }

    const resultId = deleteButton.dataset.draftDelete || '';
    const result = results.find((entry) => entry.id === resultId);
    if (!result) {
      return;
    }

    const shouldDelete = window.confirm(`Delete ${result.player}'s ${result.setName} result?`);
    if (!shouldDelete) {
      return;
    }

    setBusy(true);
    try {
      await requestJson(`/api/drafts?id=${encodeURIComponent(resultId)}`, { method: 'DELETE' });
      results = results.filter((entry) => entry.id !== resultId);
      render();
      setStatus(`Deleted ${result.player}'s ${result.setName} result.`, 'success');
    } catch (error) {
      setStatus(error.message, 'error');
    } finally {
      setBusy(false);
    }
  }

  async function load() {
    const current = ++generation;
    setBusy(true);
    setStatus('Loading draft results...');
    draftSetStatus.textContent = 'Loading official sets...';
    const [resultResponse, setResponse, optionsResponse] = await Promise.allSettled([
      requestJson('/api/drafts'), requestJson('/api/drafts/sets'), requestJson('/api/games/options'),
    ]);
    if (current !== generation) return;
    if (resultResponse.status === 'fulfilled') {
      results = resultResponse.value.results;
      render();
      setStatus(browserStorageError || (browserResults.length ? `${browserResults.length} older browser result(s) available to import.` : ''), browserStorageError ? 'error' : 'muted');
    } else {
      setStatus(`Unable to load draft results: ${resultResponse.reason.message}`, 'error');
    }
    if (setResponse.status === 'fulfilled') {
      officialSets = setResponse.value.sets;
      draftSetStatus.textContent = `${officialSets.length} draftable sets`;
      draftSetStatus.className = 'status-muted';
      updateFilterOptions(results);
    } else {
      draftSetStatus.textContent = `Unable to load sets: ${setResponse.reason.message} Refresh to retry.`;
      draftSetStatus.className = 'status-error';
    }
    if (optionsResponse.status === 'fulfilled') {
      playerOptions = optionsResponse.value.players || [];
    } else {
      setStatus(`Player suggestions unavailable: ${optionsResponse.reason.message}`, 'error');
    }
    setBusy(false);
  }

  async function importBrowserResults() {
    if (!browserResults.length || !user || busy) return;
    setBusy(true);
    let imported = 0;
    try {
      for (const [index, result] of browserResults.entries()) {
        await requestJson('/api/drafts', {
          method: 'POST',
          body: JSON.stringify({
            ...result, setCode: result.setCode || '',
            wins: Number(result.wins), losses: Number(result.losses), ties: Number(result.ties), placement: Number(result.placement),
            legacyId: String(result.id || `draft-result-${index}`),
          }),
        });
        imported += 1;
      }
      results = (await requestJson('/api/drafts')).results;
      render();
      setStatus(`Imported ${imported} browser result(s). Original browser data remains unchanged.`, 'success');
    } catch (error) {
      setStatus(`Imported ${imported} of ${browserResults.length}; import stopped: ${error.message}. Browser data remains unchanged.`, 'error');
    } finally {
      setBusy(false);
    }
  }

  draftDateInput.value = getLocalDateValue();
  draftEntryForm.addEventListener('submit', handleEntrySubmit);
  draftResultsBody.addEventListener('click', handleResultsClick);
  draftFilterPlayer.addEventListener('change', render);
  draftFilterSet.addEventListener('input', render);
  draftClearFiltersButton.addEventListener('click', () => {
    draftFilterPlayer.value = '';
    draftFilterSet.value = '';
    render();
  });
  importButton.addEventListener('click', importBrowserResults);
  window.CommanderLookupMenu.attach(draftPlayerInput, () => [...new Set([user?.displayName, ...playerOptions, ...results.map((result) => result.player)].filter(Boolean))]);
  window.CommanderLookupMenu.attach(draftSetInput, () => officialSets.map((set) => set.name));
  window.CommanderLookupMenu.attach(draftFilterSet, () => [...new Set([...officialSets.map((set) => set.name), ...results.map((result) => result.setName)])]);
  try {
    const saved = JSON.parse(localStorage.getItem('commanderTrackerGames') || '{}');
    browserResults = Array.isArray(saved.draftResults) ? saved.draftResults : [];
    importButton.hidden = !browserResults.length;
  } catch (error) {
    browserStorageError = `Unable to read older browser results: ${error.message}`;
  }
  setBusy(true);
  setStatus('Checking login...');
  window.addEventListener('commander:auth', (event) => {
    user = event.detail?.user || null;
    if (!user) {
      generation += 1;
      results = [];
      officialSets = [];
      render();
      setBusy(true);
      draftSetStatus.textContent = 'Log in to load official sets.';
      setStatus('Log in to view and save draft results.');
      return;
    }
    draftPlayerInput.value = user.displayName;
    void load();
  });
})();