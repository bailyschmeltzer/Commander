(function () {
  function getCommanderConfidence(games) {
    if (games >= 15) {
      return { label: 'High', levelClass: 'high', score: 3, percent: 100 };
    }
    if (games >= 6) {
      return { label: 'Medium', levelClass: 'medium', score: 2, percent: 65 };
    }
    return { label: 'Low', levelClass: 'low', score: 1, percent: 35 };
  }

  function renameIdentityValue(value, sourceKey, replacementValue) {
    const rawValue = String(value || '').trim();
    if (!rawValue) {
      return '';
    }

    return getIdentityKey(rawValue) === sourceKey ? replacementValue : rawValue;
  }

  function renameIdentityList(value, sourceKey, replacementValue) {
    const values = Array.isArray(value) ? value : String(value || '').split(',');
    return values
      .map((entry) => renameIdentityValue(entry, sourceKey, replacementValue))
      .filter(Boolean);
  }

  function renameIdentityValues(value, { sourceKey, replacementValue, type }, parentKey = '') {
    if (Array.isArray(value)) {
      if (type === 'player' && isPlayerIdentityListParent(parentKey)) {
        return renameIdentityList(value, sourceKey, replacementValue);
      }

      return value.map((entry) => renameIdentityValues(entry, { sourceKey, replacementValue, type }, parentKey));
    }

    if (!value || typeof value !== 'object') {
      return value;
    }

    const renamedValue = {};
    Object.entries(value).forEach(([key, nestedValue]) => {
      if (type === 'player' && isPlayerIdentityField(key)) {
        renamedValue[key] = renameIdentityValue(nestedValue, sourceKey, replacementValue);
        return;
      }

      if (type === 'commander' && isCommanderIdentityField(key)) {
        renamedValue[key] = renameIdentityValue(nestedValue, sourceKey, replacementValue);
        return;
      }

      renamedValue[key] = renameIdentityValues(nestedValue, { sourceKey, replacementValue, type }, key);
    });

    return renamedValue;
  }

  function mergeDeckListsByCommander(deckLists) {
    const mergedDeckLists = new Map();

    (Array.isArray(deckLists) ? deckLists : [])
      .map(normalizeDeckListEntry)
      .filter(Boolean)
      .forEach((entry) => {
        const commanderKey = getIdentityKey(entry.commander);
        if (!commanderKey) {
          return;
        }

        if (!mergedDeckLists.has(commanderKey)) {
          mergedDeckLists.set(commanderKey, entry);
          return;
        }

        const existingEntry = mergedDeckLists.get(commanderKey);
        mergedDeckLists.set(commanderKey, {
          ...existingEntry,
          commander: existingEntry.commander || entry.commander,
          owner: existingEntry.owner || entry.owner,
          url: existingEntry.url || entry.url,
        });
      });

    return Array.from(mergedDeckLists.values());
  }

  function renameCommanderPowerLevels(powerLevels, sourceKey, replacementValue) {
    const renamedPowerLevels = {};
    const replacementKey = getIdentityKey(replacementValue);
    let sourceValue = null;
    let replacementExistingValue = null;

    Object.entries(powerLevels && typeof powerLevels === 'object' ? powerLevels : {}).forEach(([commander, value]) => {
      if (typeof value !== 'number' || Number.isNaN(value)) {
        return;
      }

      const commanderKey = getIdentityKey(commander);
      if (!commanderKey) {
        return;
      }

      if (commanderKey === sourceKey) {
        sourceValue = value;
        return;
      }

      if (commanderKey === replacementKey) {
        replacementExistingValue = value;
        return;
      }

      renamedPowerLevels[normalizeIdentityLabel(commander)] = value;
    });

    if (replacementExistingValue !== null || sourceValue !== null) {
      renamedPowerLevels[replacementValue] = replacementExistingValue !== null ? replacementExistingValue : sourceValue;
    }

    return renamedPowerLevels;
  }

  function renameAppStateIdentity(state, { type, sourceKey, replacementValue }) {
    const renamedDeckLists = renameIdentityValues(Array.isArray(state?.deckLists) ? state.deckLists : [], {
      sourceKey,
      replacementValue,
      type,
    }, 'deckLists');

    return {
      games: renameIdentityValues(Array.isArray(state?.games) ? state.games : [], {
        sourceKey,
        replacementValue,
        type,
      }, 'games'),
      powerLevels: type === 'commander'
        ? renameCommanderPowerLevels(state?.powerLevels, sourceKey, replacementValue)
        : { ...(state?.powerLevels && typeof state.powerLevels === 'object' ? state.powerLevels : {}) },
      deckLists: type === 'commander' ? mergeDeckListsByCommander(renamedDeckLists) : renamedDeckLists,
      records: renameIdentityValues(Array.isArray(state?.records) ? state.records : [], {
        sourceKey,
        replacementValue,
        type,
      }, 'records'),
      draftResults: renameIdentityValues(Array.isArray(state?.draftResults) ? state.draftResults : [], {
        sourceKey,
        replacementValue,
        type,
      }, 'draftResults'),
    };
  }

  function renameActiveGameStateIdentity(state, { type, sourceKey, replacementValue }) {
    if (!state || typeof state !== 'object') {
      return null;
    }

    return normalizeActiveGameStateData({
      ...state,
      players: (Array.isArray(state.players) ? state.players : []).map((player) => ({
        ...player,
        name: type === 'player' ? renameIdentityValue(player?.name, sourceKey, replacementValue) : player?.name,
        commander: type === 'commander' ? renameIdentityValue(player?.commander, sourceKey, replacementValue) : player?.commander,
        killedPlayers: type === 'player' ? renameIdentityList(player?.killedPlayers || [], sourceKey, replacementValue) : player?.killedPlayers || [],
      })),
    });
  }

  function setIdentityRenameStatus(element, message, tone = 'muted') {
    if (!element) {
      return;
    }

    element.textContent = message;
    element.classList.remove('status-muted', 'status-success', 'status-error', 'status-neutral');
    element.classList.add(`status-${tone}`);
  }

  async function handleIdentityRenameSubmit({ type, currentInput, nextInput, statusElement }) {
    const subjectLabel = type === 'player' ? 'player' : 'commander';
    const currentValue = String(currentInput?.value || '').trim();
    const nextValue = String(nextInput?.value || '').trim();

    if (!currentValue || !nextValue) {
      setIdentityRenameStatus(statusElement, `Enter both the current ${subjectLabel} name and the new one.`, 'error');
      return;
    }

    const sourceKey = getIdentityKey(currentValue);
    const replacementKey = getIdentityKey(nextValue);
    const knownOptions = type === 'player' ? getKnownPlayerOptions() : getKnownCommanderOptions();
    const matchingCurrentValue = knownOptions.find((value) => getIdentityKey(value) === sourceKey) || '';
    const matchingReplacementValue = knownOptions.find((value) => getIdentityKey(value) === replacementKey) || '';

    if (!matchingCurrentValue) {
      setIdentityRenameStatus(statusElement, `Couldn't find that ${subjectLabel} in saved data.`, 'error');
      return;
    }

    const mergeNotice = matchingReplacementValue && replacementKey !== sourceKey
      ? ` Existing ${subjectLabel} data for ${matchingReplacementValue} will be merged into the renamed identity.`
      : '';
    const confirmed = await promptLiveConfirm(
      `Rename ${matchingCurrentValue} to ${nextValue}? This updates saved games, records, deck lists${type === 'commander' ? ', commander power levels,' : ''} and any live game saved on this device.${mergeNotice}`,
      {
        title: `Rename ${subjectLabel}`,
        confirmLabel: `Rename ${subjectLabel}`,
        cancelLabel: 'Cancel',
      },
    );

    if (!confirmed) {
      setIdentityRenameStatus(statusElement, `Rename cancelled. ${matchingCurrentValue} was not changed.`, 'muted');
      return;
    }

    appState = normalizeAppStateData(renameAppStateIdentity(appState, {
      type,
      sourceKey,
      replacementValue: nextValue,
    }));
    persistLocalState(appState);

    persistActiveGameState(renameActiveGameStateIdentity(activeGameState, {
      type,
      sourceKey,
      replacementValue: nextValue,
    }));
    persistActiveGameUndoState(activeGameUndoState.map((snapshot) => renameActiveGameStateIdentity(snapshot, {
      type,
      sourceKey,
      replacementValue: nextValue,
    })).filter(Boolean));

    refresh();

    if (currentInput) {
      currentInput.value = nextValue;
    }
    if (nextInput) {
      nextInput.value = '';
    }

    setIdentityRenameStatus(statusElement, `${matchingCurrentValue} is now stored as ${nextValue}.`, 'success');
  }

  const searchInput = document.getElementById('commander-search');
  const tableBody = document.getElementById('commander-stats-body');
  const renameForm = document.getElementById('commander-rename-form');
  const renameCurrentInput = document.getElementById('commander-rename-current');
  const renameNextInput = document.getElementById('commander-rename-next');
  const renameStatus = document.getElementById('commander-rename-status');
  const renameDatalist = document.getElementById('commander-rename-list');
  const renameMenu = document.getElementById('commander-rename-menu');

  function updateRenameOptions(values) {
    const options = Array.isArray(values) ? values : [];
    buildDatalistOptions(renameDatalist, options);
    if (renameMenu) {
      buildDropdownMenu(renameMenu, options);
      attachLookupWrapperHandlers(renameForm || document);
    }
  }

  if (renameStatus) {
    renameStatus.setAttribute('role', 'status');
    renameStatus.setAttribute('aria-live', 'polite');
  }

  renameForm?.addEventListener('submit', async (event) => {
    event.preventDefault();
    await handleIdentityRenameSubmit({
      type: 'commander',
      currentInput: renameCurrentInput,
      nextInput: renameNextInput,
      statusElement: renameStatus,
    });
  });

  let user;
  let data = null;
  let requestId = 0;

  function commanderLabel(commander) {
    return buildCommanderDisplayHtml(commander, buildCommanderDeckLink(commander));
  }

  function renderMessage(message) {
    if (!tableBody) return;
    tableBody.innerHTML = '<tr><td colspan="16"></td></tr>';
    tableBody.querySelector('td').textContent = message;
  }

  function renderLoading() {
    if (!tableBody) return;
    tableBody.innerHTML = Array.from({ length: 6 }, () => `<tr>${Array.from({ length: 16 }, () => '<td><span class="table-skeleton"></span></td>').join('')}</tr>`).join('');
  }

  function render() {
    if (!tableBody || !user || !data) return;

    const sortState = getTableSort('commanderStats', 'games', true);
    const searchTerm = searchInput?.value.trim().toLowerCase() || '';
    const actualPowers = {};
    data.commanders.forEach((entry) => { actualPowers[entry.name] = entry.relativeActual; });

    const entries = data.commanders
      .filter((stat) => stat.name.toLowerCase().includes(searchTerm))
      .map((stat) => {
        const commander = stat.name;
        const expected = typeof stat.expected === 'number' ? stat.expected : '';
        const actual = stat.relativeActual || 0;
        const actualCal = typeof stat.calibratedActual === 'number' ? stat.calibratedActual : 0;
        return {
          commander,
          games: stat.games,
          wins: stat.wins,
          draws: stat.draws,
          avgWinTurn: stat.avgWinTurn,
          pointsPerGame: stat.pointsPerGame,
          winRate: stat.winRate,
          kills: stat.kills,
          firstBloods: stat.firstBloods,
          kd: stat.killsPerGame,
          averagePlacement: stat.avgPlace || 0,
          expected,
          actual,
          actualCal,
          delta: typeof expected === 'number' ? actualCal - expected : 0,
          confidence: getCommanderConfidence(stat.games),
          stat,
        };
      });

    entries.sort((first, second) => {
      let firstValue;
      let secondValue;
      switch (sortState.column) {
        case 'commander': {
          firstValue = first.commander.toLowerCase();
          secondValue = second.commander.toLowerCase();
          return sortState.descending ? secondValue.localeCompare(firstValue) : firstValue.localeCompare(secondValue);
        }
        case 'games': firstValue = first.games; secondValue = second.games; break;
        case 'wins': firstValue = first.wins; secondValue = second.wins; break;
        case 'draws': firstValue = first.draws; secondValue = second.draws; break;
        case 'avgWinTurn': firstValue = first.avgWinTurn; secondValue = second.avgWinTurn; break;
        case 'pointsPerGame': firstValue = first.pointsPerGame; secondValue = second.pointsPerGame; break;
        case 'winRate': firstValue = first.winRate; secondValue = second.winRate; break;
        case 'kills': firstValue = first.kills; secondValue = second.kills; break;
        case 'firstBloods': firstValue = first.firstBloods; secondValue = second.firstBloods; break;
        case 'kd': firstValue = first.kd; secondValue = second.kd; break;
        case 'avgPlace': firstValue = first.averagePlacement; secondValue = second.averagePlacement; break;
        case 'expected': firstValue = first.expected || 0; secondValue = second.expected || 0; break;
        case 'actual': firstValue = first.actual; secondValue = second.actual; break;
        case 'actualCal': firstValue = first.actualCal; secondValue = second.actualCal; break;
        case 'delta': firstValue = first.delta; secondValue = second.delta; break;
        case 'confidence': firstValue = first.confidence.score; secondValue = second.confidence.score; break;
        default: return 0;
      }
      const difference = firstValue - secondValue;
      return sortState.descending ? -difference : difference;
    });

    const rows = entries.map(({ commander, stat, avgWinTurn, pointsPerGame, winRate, kd, averagePlacement, actual, actualCal, expected, delta, confidence }) => {
      const killsPerGame = kd;
      const roundedExpected = typeof expected === 'number' ? expected.toFixed(1) : '';
      const actualPower = typeof actual === 'number' ? actual.toFixed(1) : '0.0';
      const actualCalibrated = typeof actualCal === 'number' ? actualCal.toFixed(1) : '0.0';
      const deltaClass = delta > 0.15 ? 'delta-positive' : delta < -0.15 ? 'delta-negative' : 'delta-neutral';
      const deltaText = typeof expected === 'number' ? `${delta > 0 ? '+' : ''}${delta.toFixed(1)}` : '—';

      return `
        <tr>
          <td>${commanderLabel(commander)}</td>
          <td>${stat.games}</td>
          <td>${stat.wins}</td>
          <td>${stat.draws}</td>
          <td>${avgWinTurn ? avgWinTurn.toFixed(2) : '—'}</td>
          <td>${formatPointsPerGame(pointsPerGame)}</td>
          <td>${formatPercent(winRate)}</td>
          <td>${stat.kills}</td>
          <td>${stat.firstBloods || 0}</td>
          <td>${killsPerGame.toFixed(1)}</td>
          <td>${averagePlacement ? averagePlacement.toFixed(2) : '—'}</td>
          <td>
            <input
              type="number"
              class="commander-expected-input"
              data-commander="${escapeHtml(commander)}"
              min="0"
              max="10"
              step="0.1"
              value="${roundedExpected}"
              placeholder="0.0"
            />
          </td>
          <td>${actualPower}</td>
          <td>${actualCalibrated}</td>
          <td><span class="delta-pill ${deltaClass}">${deltaText}</span></td>
          <td>
            <div class="confidence-cell">
              <span class="confidence-label confidence-${confidence.levelClass}">${confidence.label}</span>
              <div class="confidence-bar"><span style="width: ${confidence.percent}%;"></span></div>
            </div>
          </td>
        </tr>`;
    }).join('');

    tableBody.innerHTML = rows || '<tr><td colspan="16">No commanders match your search.</td></tr>';
    updateSortableTableIndicators('commanderStats');
    applyResponsiveTableLabels();
  }

  async function load() {
    if (!user) return;
    const currentRequest = ++requestId;
    data = null;
    renderLoading();
    try {
      const response = await fetch('/api/stats/commanders', { credentials: 'same-origin', cache: 'no-store' });
      let body = null;
      try {
        body = await response.json();
      } catch (error) {
        if (!(error instanceof SyntaxError)) throw error;
      }
      if (currentRequest !== requestId) return;
      if (response.status === 401) {
        user = null;
        renderMessage('Log in to view commander stats.');
        return;
      }
      if (!response.ok || !Array.isArray(body?.commanders)) throw new Error(body?.error || 'Commander stats are unavailable.');
      await loadCommanderDeckKeys();
      if (currentRequest !== requestId) return;
      data = body;
      render();
    } catch (error) {
      if (currentRequest !== requestId) return;
      renderMessage(error instanceof TypeError ? 'Unable to reach the commander stats service.' : error.message);
    }
  }

  async function handleExpectedInput(event) {
    const input = event.target.closest('.commander-expected-input');
    if (!input || !user) return;

    const commander = input.dataset.commander;
    const parsed = parseFloat(input.value);
    const power = Number.isNaN(parsed) ? null : Math.min(10, Math.max(0, Math.round(parsed * 10) / 10));
    if (power !== null) input.value = power;
    input.disabled = true;
    try {
      const response = await fetch('/api/commanders/power', {
        method: 'PUT',
        credentials: 'same-origin',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ commander, power }),
      });
      if (!response.ok) throw new Error('Save failed.');
      await load();
    } catch (error) {
      input.disabled = false;
      input.title = 'Could not save this power level. Try again.';
    }
  }

  searchInput?.addEventListener('input', () => render());
  tableBody?.addEventListener('change', handleExpectedInput);

  window.addEventListener('commander:auth', (event) => {
    const next = event.detail?.user || null;
    if ((next?.username || null) === (user?.username || null) && user !== undefined) return;
    user = next;
    requestId += 1;
    data = null;
    if (!user) {
      renderMessage('Log in to view commander stats.');
      return;
    }
    load();
  });

  if (tableBody) renderMessage('Checking login...');

  window.CommanderStats = {
    hasView: () => Boolean(tableBody),
    render,
    updateRenameOptions,
  };
})();