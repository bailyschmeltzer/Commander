// Shared saved-game normalization, commander power levels and record helpers.
// Classic script loaded before app.js; relies on app.js state (appState, knownPlayers) at call time.
function parseOptionalPositiveInteger(value) {
  const normalizedValue = String(value || '').trim();
  if (!normalizedValue) {
    return null;
  }

  const parsedValue = Number(normalizedValue);
  return Number.isInteger(parsedValue) && parsedValue > 0 ? parsedValue : null;
}

function parseOptionalNonNegativeInteger(value) {
  const normalizedValue = String(value || '').trim();
  if (!normalizedValue) {
    return null;
  }

  const parsedValue = Number(normalizedValue);
  return Number.isInteger(parsedValue) && parsedValue >= 0 ? parsedValue : null;
}

function enrichSavedGamePlayerRow(row = {}, decks = loadDecks()) {
  const existingDeckId = String(row?.deckId || '').trim();
  const existingDeckName = String(row?.deckName || '').trim();
  const existingDeckCommander = String(row?.deckCommander || '').trim();
  const player = String(row?.player || '').trim();
  const commander = String(row?.commander || '').trim();

  if (!commander && !player) {
    return {
      ...row,
      deckId: existingDeckId,
      deckName: existingDeckName,
      deckCommander: existingDeckCommander,
    };
  }

  if (existingDeckId && existingDeckName) {
    return {
      ...row,
      deckId: existingDeckId,
      deckName: existingDeckName,
      deckCommander: existingDeckCommander,
    };
  }

  const ownerKey = getIdentityKey(player);
  const commanderKey = getIdentityKey(commander);
  if (!commanderKey) {
    return {
      ...row,
      deckId: existingDeckId,
      deckName: existingDeckName,
      deckCommander: existingDeckCommander,
    };
  }

  const exactDeckMatch = decks.find((deck) => {
    const deckCommanderKey = getIdentityKey(deck?.commander?.name || '');
    if (!deckCommanderKey || deckCommanderKey !== commanderKey) {
      return false;
    }
    if (!ownerKey) {
      return true;
    }
    return getIdentityKey(deck?.owner || '') === ownerKey;
  });

  if (exactDeckMatch) {
    return {
      ...row,
      deckId: String(exactDeckMatch.id || '').trim(),
      deckName: String(exactDeckMatch.name || exactDeckMatch?.commander?.name || '').trim(),
      deckCommander: String(exactDeckMatch?.commander?.name || '').trim(),
    };
  }

  const fallbackDeckMatch = decks.find((deck) => {
    const deckCommanderKey = getIdentityKey(deck?.commander?.name || '');
    if (!deckCommanderKey) {
      return false;
    }
    if (!ownerKey) {
      return getStringSimilarity(commanderKey, deckCommanderKey) >= 0.9;
    }
    return getStringSimilarity(commanderKey, deckCommanderKey) >= 0.9
      && getIdentityKey(deck?.owner || '') === ownerKey;
  });

  if (fallbackDeckMatch) {
    return {
      ...row,
      deckId: String(fallbackDeckMatch.id || '').trim(),
      deckName: String(fallbackDeckMatch.name || fallbackDeckMatch?.commander?.name || '').trim(),
      deckCommander: String(fallbackDeckMatch?.commander?.name || '').trim(),
    };
  }

  return {
    ...row,
    deckId: existingDeckId,
    deckName: existingDeckName,
    deckCommander: existingDeckCommander,
  };
}

function normalizeSavedGameEntry(game = {}, decks = []) {
  const baseGame = game && typeof game === 'object' ? game : {};
  const finishOrder = Array.isArray(baseGame.finishOrder) && baseGame.finishOrder.length
    ? baseGame.finishOrder.filter(Boolean)
    : [];
  const rawRows = Array.isArray(baseGame.playerRows) && baseGame.playerRows.length
    ? baseGame.playerRows
    : (Array.isArray(baseGame.playerCommanders) && baseGame.playerCommanders.length
      ? baseGame.playerCommanders
      : (Array.isArray(baseGame.players) && baseGame.players.length
        ? baseGame.players.map((player) => ({ player }))
        : []));

  const rows = rawRows
    .map((row) => {
      const player = String(row?.player || '').trim();
      if (!player) {
        return null;
      }

      const explicitPlace = typeof row?.place === 'number'
        ? row.place
        : parseOptionalPositiveInteger(row?.place || '');
      const place = explicitPlace ?? (finishOrder.length ? finishOrder.indexOf(player) + 1 : null);
      const kills = typeof row?.kills === 'number'
        ? row.kills
        : parseOptionalNonNegativeInteger(row?.kills || '');
      const killed = Array.isArray(row?.killed)
        ? row.killed
        : normalizeList(row?.killed || '');
      const turnKilled = typeof row?.turnKilled === 'number'
        ? row.turnKilled
        : parseOptionalPositiveInteger(row?.turnKilled || '');

      return enrichSavedGamePlayerRow({
        ...row,
        player,
        commander: String(row?.commander || '').trim(),
        place: place ?? null,
        kills: typeof kills === 'number' ? kills : 0,
        killed,
        turnKilled: typeof turnKilled === 'number' ? turnKilled : null,
      }, decks);
    })
    .filter(Boolean);

  const normalizedFinishOrder = finishOrder.length
    ? finishOrder
    : rows
      .slice()
      .sort((a, b) => ((a.place || 999) - (b.place || 999)))
      .map((row) => row.player);

  const liveSummary = baseGame.liveSummary && typeof baseGame.liveSummary === 'object' ? baseGame.liveSummary : {};
  const normalizedLiveSummary = {
    startingPlayer: String(liveSummary.startingPlayer || '').trim(),
    alternateWinCondition: String(liveSummary.alternateWinCondition || '').trim(),
    alternateLoseConditions: Array.isArray(liveSummary.alternateLoseConditions)
      ? liveSummary.alternateLoseConditions
        .map((entry) => ({
          player: String(entry?.player || '').trim(),
          details: String(entry?.details || '').trim(),
        }))
        .filter((entry) => entry.player || entry.details)
      : [],
    durationMinutes: typeof liveSummary.durationMinutes === 'number' ? liveSummary.durationMinutes : null,
    firstBlood: liveSummary.firstBlood && typeof liveSummary.firstBlood === 'object'
      ? {
        actorPlayer: String(liveSummary.firstBlood.actorPlayer || '').trim(),
        actorCommander: String(liveSummary.firstBlood.actorCommander || '').trim(),
        targetPlayer: String(liveSummary.firstBlood.targetPlayer || '').trim(),
        turnNumber: typeof liveSummary.firstBlood.turnNumber === 'number' ? liveSummary.firstBlood.turnNumber : null,
      }
      : null,
    recordStats: liveSummary.recordStats && typeof liveSummary.recordStats === 'object' ? liveSummary.recordStats : null,
    turnNumber: typeof liveSummary.turnNumber === 'number' ? liveSummary.turnNumber : null,
    eventCount: typeof liveSummary.eventCount === 'number' ? liveSummary.eventCount : null,
  };

  return {
    ...baseGame,
    id: String(baseGame.id || generateId()).trim(),
    date: String(baseGame.date || new Date().toISOString().slice(0, 10)).trim(),
    playerRows: rows,
    players: rows.map((row) => row.player),
    playerCommanders: rows.map((row) => ({ player: row.player, commander: row.commander })),
    finishOrder: normalizedFinishOrder,
    notes: String(baseGame.notes || '').trim(),
    liveSummary: normalizedLiveSummary,
  };
}

function buildCompactSavedGameEntry(game = {}) {
  return normalizeSavedGameEntry(game, loadDecks());
}

function loadCommanderPowerLevels() {
  return appState.powerLevels && typeof appState.powerLevels === 'object' ? appState.powerLevels : {};
}

function saveCommanderPowerLevels(levels) {
  appState = normalizeAppStateData({
    ...appState,
    powerLevels: levels && typeof levels === 'object' ? levels : {},
  });
  persistLocalState(appState);
}

function setCommanderExpectedPower(commander, value) {
  const levels = loadCommanderPowerLevels();
  const canonicalCommander = canonicalizeIdentityValue(commander, buildCanonicalIdentityMapFromValues(Object.keys(levels).concat(knownCommanders)));
  if (!canonicalCommander) {
    return;
  }

  if (typeof value !== 'number' || Number.isNaN(value)) {
    delete levels[canonicalCommander];
  } else {
    levels[canonicalCommander] = Math.min(10, Math.max(0, Math.round(value * 10) / 10));
  }
  saveCommanderPowerLevels(levels);
}

function getCommanderExpectedPower(commander) {
  const levels = loadCommanderPowerLevels();
  const canonicalCommander = canonicalizeIdentityValue(commander, buildCanonicalIdentityMapFromValues(Object.keys(levels).concat(knownCommanders)));
  return typeof levels[canonicalCommander] === 'number' ? levels[canonicalCommander] : '';
}

function parseRecordNumericValue(value) {
  const parsedValue = Number.parseFloat(String(value || '').trim());
  return Number.isFinite(parsedValue) ? parsedValue : null;
}

function formatRecordNumericValue(value) {
  if (!Number.isFinite(value)) {
    return '';
  }

  return Number.isInteger(value) ? String(value) : String(Math.round(value * 100) / 100);
}

function isLowerRecordBetter(key) {
  return key === 'earliest-turn-win' || key === 'fastest-elimination';
}

function chooseBetterRecordCandidate(currentCandidate, nextCandidate, key) {
  if (!nextCandidate || nextCandidate.numericValue === null) {
    return currentCandidate;
  }

  if (!currentCandidate || currentCandidate.numericValue === null) {
    return nextCandidate;
  }

  if (nextCandidate.numericValue === currentCandidate.numericValue) {
    if (currentCandidate.source === 'manual' && nextCandidate.source !== 'manual') {
      return currentCandidate;
    }
    if (nextCandidate.source === 'manual' && currentCandidate.source !== 'manual') {
      return nextCandidate;
    }
    return currentCandidate;
  }

  const lowerIsBetter = isLowerRecordBetter(key);
  const isBetter = lowerIsBetter
    ? nextCandidate.numericValue < currentCandidate.numericValue
    : nextCandidate.numericValue > currentCandidate.numericValue;
  return isBetter ? nextCandidate : currentCandidate;
}

function createRecordCandidate({ value, holder = '', commander = '', date = '', notes = '', source = 'game' }) {
  const numericValue = parseRecordNumericValue(value);
  if (numericValue === null) {
    return null;
  }

  return {
    numericValue,
    value: formatRecordNumericValue(numericValue),
    holder: String(holder || '').trim(),
    commander: String(commander || '').trim(),
    date: String(date || '').trim(),
    notes: String(notes || '').trim(),
    source,
  };
}

