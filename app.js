// Storage keys, API endpoints, and app-level timing constants.
const STORAGE_KEY = 'commanderTrackerGames';
const TRACKER_LOOKUP_STORAGE_KEY = 'commanderTrackerLookupIndex';
const EXPECTED_POWER_STORAGE_KEY = 'commanderExpectedPowerLevels';
const DECK_LIST_STORAGE_KEY = 'commanderDeckLists';
const DECKS_STORAGE_KEY = 'commanderDeckRecords';
const RECORDS_STORAGE_KEY = 'commanderTrackerRecords';
const ACTIVE_GAME_STORAGE_KEY = 'commanderTrackerActiveGame';
const ACTIVE_GAME_UNDO_STORAGE_KEY = 'commanderTrackerActiveGameUndo';
const ACTIVE_GAME_UNDO_LIMIT = 50;
const DECKS_PERSIST_DEBOUNCE_MS = 1000;
const DECKS_RAPID_ACTION_PERSIST_DEBOUNCE_MS = 0;

// Cached DOM references used across all pages.
const playerDatalist = document.getElementById('player-list');
const commanderDatalist = document.getElementById('commander-list');
const syncUserInput = document.getElementById('sync-user');
const syncTokenInput = document.getElementById('sync-token');
const syncConnectButton = document.getElementById('sync-connect');
const syncDisconnectButton = document.getElementById('sync-disconnect');
const syncNowButton = document.getElementById('sync-now');
const syncStatus = document.getElementById('sync-status');
const pageSwitch = document.querySelector('.page-switch');
const pageSwitchToggleButton = document.querySelector('.page-switch-toggle');
const pageSwitchPanel = document.querySelector('.page-switch-panel');

if (syncStatus) {
  syncStatus.setAttribute('role', 'status');
  syncStatus.setAttribute('aria-live', 'polite');
}

let historySortKey = 'date';
let historySortDescending = true;
let knownPlayers = [];
let knownCommanders = [];
let commanderSortColumn = 'games';
let commanderSortDescending = true;
const tableSortState = {
  rankingsMain: { column: 'rank', descending: false },
  playerStats: { column: 'games', descending: true },
  commanderStats: { column: 'games', descending: true },
  recentPlayerTrends: { column: 'points', descending: true },
  recentCommanderTrends: { column: 'points', descending: true },
  playerStreaks: { column: 'currentWins', descending: true },
  commanderStreaks: { column: 'currentWins', descending: true },
  decks: { column: 'updatedAt', descending: true },
};
let appState = { games: [], powerLevels: {}, deckLists: [], decks: [], records: [], draftResults: [], activeGame: null, activeGameUndo: [] };
let localStateHydrated = true;
let appStateRevision = '';
let auditReady = false;
let initialAuditState = null;
let storageErrorMessage = '';
let historyQueryFiltersApplied = false;
const deckBuilderSearchCache = new Map();
const deckBuilderCardCache = new Map();
let activeGameState = null;
let activeGameUndoState = [];
let wakeLockSentinel = null;
let decksPersistTimer = null;
let pageExitFlushStamp = 0;
const derivedGamesCache = new WeakMap();
const trackerLookupValuesCache = new Map();

const PLAYER_IDENTITY_KEYS = new Set(['player', 'holder', 'manualHolder', 'actorPlayer', 'targetPlayer', 'startingPlayer', 'owner']);
const COMMANDER_IDENTITY_KEYS = new Set(['commander', 'manualCommander', 'actorCommander']);
const PLAYER_IDENTITY_LIST_PARENTS = new Set(['players', 'finishOrder', 'killed']);
const RECOGNIZED_DECK_HOSTS = new Set(['moxfield.com', 'www.moxfield.com', 'archidekt.com', 'deckstats.net', 'www.deckstats.net', 'tappedout.net', 'www.tappedout.net', 'www.mtggoldfish.com', 'mtggoldfish.com', 'manabox.app', 'www.manabox.app', 'etherhub.io', 'www.etherhub.io']);
const COMMANDER_BUILDER_COLOR_OPTIONS = [
  { code: 'W', label: 'White' },
  { code: 'U', label: 'Blue' },
  { code: 'B', label: 'Black' },
  { code: 'R', label: 'Red' },
  { code: 'G', label: 'Green' },
];

function parseJsonSafe(value, fallback) {
  try {
    return JSON.parse(value);
  } catch (error) {
    return fallback;
  }
}

function getStoredStateRevision(value) {
  const match = typeof value === 'string' ? /^\{"__lookupRevision":"([A-Za-z0-9_-]{1,100})",/.exec(value) : null;
  return match ? match[1] : '';
}

function serializeStateWithRevision(payload, storedValue) {
  const serialized = JSON.stringify(payload);
  const revision = getStoredStateRevision(storedValue);
  const prefix = revision ? `{"__lookupRevision":"${revision}",` : '';
  const unchanged = prefix && `{${storedValue.slice(prefix.length)}` === serialized;
  const nextRevision = unchanged ? revision : generateId();
  return {
    revision: nextRevision,
    value: `{"__lookupRevision":"${nextRevision}",${serialized.slice(1)}`,
  };
}

function loadTrackerLookupCache() {
  const revision = getStoredStateRevision(readLocalStorageValue(STORAGE_KEY));
  if (!revision) return null;
  const cache = parseJsonSafe(readLocalStorageValue(TRACKER_LOOKUP_STORAGE_KEY), null);
  if (!cache || cache.version !== 1 || cache.revision !== revision
    || !Array.isArray(cache.players) || !cache.players.every((value) => typeof value === 'string')
    || !Array.isArray(cache.commanders) || !cache.commanders.every((value) => typeof value === 'string')) return null;
  appStateRevision = revision;
  return cache;
}

function saveTrackerLookupCache() {
  if (!localStateHydrated || !window.CommanderGameTracker?.hasView?.() || !appStateRevision) return;
  if (getStoredStateRevision(readLocalStorageValue(STORAGE_KEY)) !== appStateRevision) return;
  writeLocalStorageValue(TRACKER_LOOKUP_STORAGE_KEY, JSON.stringify({
    version: 1, revision: appStateRevision, players: knownPlayers, commanders: knownCommanders,
  }));
}

function getDerivedCacheBucket(games) {
  if (!Array.isArray(games)) {
    return {};
  }

  if (!derivedGamesCache.has(games)) {
    derivedGamesCache.set(games, {});
  }

  return derivedGamesCache.get(games);
}

function readLocalStorageValue(key) {
  storageErrorMessage = '';

  try {
    if (typeof globalThis === 'undefined' || !globalThis.localStorage) {
      return null;
    }

    const value = globalThis.localStorage.getItem(key);
    return value === null ? null : value;
  } catch (error) {
    storageErrorMessage = `Storage is unavailable: ${error.message}`;
    showStorageError();
    return null;
  }
}

function writeLocalStorageValue(key, value) {
  storageErrorMessage = '';

  try {
    if (typeof globalThis === 'undefined' || !globalThis.localStorage) {
      throw new Error('localStorage is unavailable');
    }

    globalThis.localStorage.setItem(key, String(value));
    return true;
  } catch (error) {
    storageErrorMessage = `Couldn’t save to storage: ${error.message}`;
    showStorageError();
    return false;
  }
}

function removeLocalStorageValue(key) {
  storageErrorMessage = '';

  try {
    if (typeof globalThis === 'undefined' || !globalThis.localStorage) {
      return true;
    }

    globalThis.localStorage.removeItem(key);
    return true;
  } catch (error) {
    storageErrorMessage = `Couldn’t clear storage: ${error.message}`;
    showStorageError();
    return false;
  }
}

function showStorageError() {
  globalThis.CommanderAudit?.failure('storage');
  if (syncStatus) {
    syncStatus.textContent = storageErrorMessage;
    syncStatus.classList.remove('status-neutral', 'status-success', 'status-muted');
    syncStatus.classList.add('status-error');
  } else {
    console.error(storageErrorMessage);
  }
}

function getStorageWarningMessage() {
  return storageErrorMessage || '';
}

function normalizeDraftResultEntry(entry, index, identityMaps) {
  if (!entry || typeof entry !== 'object') {
    return null;
  }

  const parseCount = (value) => {
    const rawValue = String(value ?? '').trim();
    const parsedValue = Number(rawValue);
    return rawValue && Number.isSafeInteger(parsedValue) && parsedValue >= 0 ? parsedValue : null;
  };
  const player = canonicalizeIdentityValue(entry.player, identityMaps.playerMap);
  const setName = String(entry.setName || '').trim();
  const wins = parseCount(entry.wins);
  const losses = parseCount(entry.losses);
  const ties = parseCount(entry.ties);
  const placement = Number(entry.placement);
  if (!player || !setName || wins === null || losses === null || ties === null || !Number.isSafeInteger(placement) || placement < 1) {
    return null;
  }

  const validColors = new Set(['W', 'U', 'B', 'R', 'G']);
  const colors = [...new Set((Array.isArray(entry.colors) ? entry.colors : [])
    .map((color) => String(color || '').trim().toUpperCase())
    .filter((color) => validColors.has(color)))];

  return {
    id: String(entry.id || `draft-result-${index}`).trim() || generateId(),
    date: String(entry.date || '').trim(),
    player,
    setCode: String(entry.setCode || '').trim().toLowerCase(),
    setName,
    wins,
    losses,
    ties,
    placement,
    colors,
  };
}

function normalizeAppStateData(state) {
  const baseState = {
    games: Array.isArray(state?.games) ? state.games : [],
    powerLevels: state?.powerLevels && typeof state.powerLevels === 'object' ? state.powerLevels : {},
    deckLists: Array.isArray(state?.deckLists) ? state.deckLists : [],
    decks: Array.isArray(state?.decks) ? state.decks : [],
    records: Array.isArray(state?.records) ? state.records : [],
    draftResults: Array.isArray(state?.draftResults) ? state.draftResults : [],
    activeGame: state?.activeGame && typeof state.activeGame === 'object' ? state.activeGame : null,
    activeGameUndo: Array.isArray(state?.activeGameUndo) ? state.activeGameUndo : [],
  };

  const identityMaps = buildAppStateIdentityMaps(baseState);
  const normalizedPowerLevels = {};
  Object.entries(baseState.powerLevels).forEach(([commander, value]) => {
    const canonicalCommander = canonicalizeIdentityValue(commander, identityMaps.commanderMap);
    if (!canonicalCommander || typeof value !== 'number' || Number.isNaN(value)) {
      return;
    }

    normalizedPowerLevels[canonicalCommander] = value;
  });

  return {
    games: (Array.isArray(baseState.games) ? baseState.games : []).map((game) => normalizeSavedGameEntry(game, baseState.decks)),
    powerLevels: normalizedPowerLevels,
    deckLists: normalizeIdentityValues(baseState.deckLists, identityMaps, 'deckLists'),
    decks: baseState.decks.map(normalizeDeckRecord).filter(Boolean),
    records: normalizeIdentityValues(baseState.records, identityMaps, 'records'),
    draftResults: baseState.draftResults.map((entry, index) => normalizeDraftResultEntry(entry, index, identityMaps)).filter(Boolean),
    activeGame: normalizeActiveGameStateData(baseState.activeGame),
    activeGameUndo: baseState.activeGameUndo.map((entry) => normalizeActiveGameStateData(entry)).filter(Boolean),
  };
}

function normalizeActiveGameStateData(state) {
  if (!state || typeof state !== 'object') {
    return null;
  }

  const playerBuckets = new Map();
  const commanderBuckets = new Map();
  (Array.isArray(state.players) ? state.players : []).forEach((player) => {
    recordIdentityVariant(playerBuckets, player?.name);
    recordIdentityVariant(commanderBuckets, player?.commander);
    (Array.isArray(player?.killedPlayers) ? player.killedPlayers : []).forEach((killedPlayer) => {
      recordIdentityVariant(playerBuckets, killedPlayer);
    });
  });

  const playerMap = buildCanonicalIdentityMap(playerBuckets);
  const commanderMap = buildCanonicalIdentityMap(commanderBuckets);

  return {
    ...state,
    players: (Array.isArray(state.players) ? state.players : []).map((player) => ({
      ...player,
      name: canonicalizeIdentityValue(player?.name, playerMap),
      commander: canonicalizeIdentityValue(player?.commander, commanderMap),
      killedPlayers: normalizeIdentityList(player?.killedPlayers || [], playerMap),
    })),
  };
}

function getUniqueValuesBySimilarity(values, threshold = 0.95) {
  const buckets = [];

  (Array.isArray(values) ? values : []).forEach((value) => {
    const normalized = String(value || '').trim();
    if (!normalized) {
      return;
    }

    const normalizedKey = getIdentityKey(normalized);
    if (!normalizedKey) {
      return;
    }

    let bucket = buckets.find((entry) => getStringSimilarity(normalizedKey, entry.key) >= threshold);
    if (!bucket) {
      bucket = { key: normalizedKey, variants: new Map() };
      buckets.push(bucket);
    }

    bucket.variants.set(normalized, (bucket.variants.get(normalized) || 0) + 1);
  });

  const unique = buckets.map((bucket) => {
    let bestValue = '';
    let bestScore = -1;
    let bestCount = -1;

    bucket.variants.forEach((count, value) => {
      const score = getIdentityDisplayScore(value);
      if (
        score > bestScore
        || (score === bestScore && count > bestCount)
        || (score === bestScore && count === bestCount && value.localeCompare(bestValue) < 0)
      ) {
        bestValue = value;
        bestScore = score;
        bestCount = count;
      }
    });

    return bestValue;
  });

  return unique.sort((a, b) => a.localeCompare(b));
}

function getKnownPlayerOptions() {
  const players = [...knownPlayers];
  (activeGameState?.players || []).forEach((player) => {
    if (player?.name) {
      players.push(player.name);
    }
  });
  return getUniqueValuesBySimilarity(Array.from(buildCanonicalIdentityMapFromValues(players).values()));
}

function getKnownCommanderOptions() {
  const commanders = [...knownCommanders, ...Object.keys(loadCommanderPowerLevels())];
  (activeGameState?.players || []).forEach((player) => {
    if (player?.commander) {
      commanders.push(player.commander);
    }
  });
  return getUniqueValuesBySimilarity(Array.from(buildCanonicalIdentityMapFromValues(commanders).values()));
}

function renderIdentityRenameOptions() {
  window.CommanderPlayerStats?.updateRenameOptions?.(getKnownPlayerOptions());
  window.CommanderStats?.updateRenameOptions?.(getKnownCommanderOptions());
}

function getBestDeckListEntryForCommander(commanderName, entries) {
  if (!commanderName || !Array.isArray(entries) || !entries.length) {
    return null;
  }

  const inputKey = getIdentityKey(commanderName);
  if (!inputKey) {
    return null;
  }

  let best = { score: 0, entry: null };
  entries.forEach((entry) => {
    if (!entry?.commander) {
      return;
    }
    const entryKey = getIdentityKey(entry.commander);
    if (!entryKey) {
      return;
    }
    const score = getStringSimilarity(inputKey, entryKey);
    if (score > best.score) {
      best = { score, entry };
    }
  });

  return best.score >= 0.9 ? best.entry : null;
}

function getSavedDeckListEntryForCommander(commanderName) {
  const commanderKey = getIdentityKey(commanderName);
  if (!commanderKey) {
    return null;
  }

  const entries = loadDeckLists()
    .map(normalizeDeckListEntry)
    .filter(Boolean);

  const exactMatch = entries.find((entry) => getIdentityKey(entry.commander) === commanderKey) || null;
  if (exactMatch) {
    return exactMatch;
  }

  return getBestDeckListEntryForCommander(commanderName, entries);
}

function buildDeckListLinkOrText(label) {
  const displayLabel = String(label || '').trim();
  if (!displayLabel) {
    return '—';
  }

  // First try: find a deckList entry and resolve via that
  const deckListEntry = getSavedDeckListEntryForCommander(displayLabel);
  if (deckListEntry) {
    const linkedDeckId = resolveLinkedDeckIdForDeckList(deckListEntry);
    if (linkedDeckId) {
      return buildCommanderDisplayHtml(displayLabel, `<a class="history-drilldown-link" href="${escapeHtml(getDeckBuilderHref(linkedDeckId))}">${escapeHtml(displayLabel)}</a>`);
    }
  }

  // Second try: find a built deck directly by commander name (for games registered without a deck URL)
  const nameKey = getIdentityKey(displayLabel);
  if (nameKey) {
    const matchedDeck = loadDecks().find((deck) => {
      const deckNameKey = getIdentityKey(deck.commander?.name || '');
      return deckNameKey === nameKey;
    });
    if (matchedDeck) {
      return buildCommanderDisplayHtml(displayLabel, `<a class="history-drilldown-link" href="${escapeHtml(getDeckBuilderHref(matchedDeck.id))}">${escapeHtml(displayLabel)}</a>`);
    }
  }

  return buildCommanderDisplayHtml(displayLabel, escapeHtml(displayLabel));
}

function buildPersistedAppStatePayload(state) {
  const normalizedState = normalizeAppStateData(state);
  return {
    games: normalizedState.games,
    powerLevels: normalizedState.powerLevels,
    deckLists: normalizedState.deckLists,
    decks: normalizedState.decks,
    records: normalizedState.records,
    draftResults: normalizedState.draftResults,
    activeGame: normalizedState.activeGame,
    activeGameUndo: normalizedState.activeGameUndo,
  };
}

function persistAppStateToStorage(state) {
  const normalizedState = normalizeAppStateData(state);
  const payload = buildPersistedAppStatePayload(normalizedState);

  const storedValue = readLocalStorageValue(STORAGE_KEY);
  const storedState = auditReady ? parseJsonSafe(storedValue, initialAuditState) : null;
  const previous = Array.isArray(storedState) ? { ...initialAuditState, games: storedState } : storedState;
  const serialized = serializeStateWithRevision(payload, storedValue);
  const saved = writeLocalStorageValue(STORAGE_KEY, serialized.value);
  appStateRevision = saved ? serialized.revision : '';
  if (saved && auditReady) window.CommanderAudit?.recordChanges(previous, payload);
  writeLocalStorageValue(EXPECTED_POWER_STORAGE_KEY, JSON.stringify(normalizedState.powerLevels));
  writeLocalStorageValue(DECK_LIST_STORAGE_KEY, JSON.stringify(normalizedState.deckLists));
  writeLocalStorageValue(DECKS_STORAGE_KEY, JSON.stringify(normalizedState.decks));
  writeLocalStorageValue(RECORDS_STORAGE_KEY, JSON.stringify(normalizedState.records));

  if (normalizedState.activeGame) {
    writeLocalStorageValue(ACTIVE_GAME_STORAGE_KEY, JSON.stringify(normalizedState.activeGame));
  } else {
    removeLocalStorageValue(ACTIVE_GAME_STORAGE_KEY);
  }

  if (normalizedState.activeGameUndo.length) {
    writeLocalStorageValue(ACTIVE_GAME_UNDO_STORAGE_KEY, JSON.stringify(normalizedState.activeGameUndo));
  } else {
    removeLocalStorageValue(ACTIVE_GAME_UNDO_STORAGE_KEY);
  }

  return normalizedState;
}

function loadLocalState() {
  const storedValue = readLocalStorageValue(STORAGE_KEY);
  appStateRevision = getStoredStateRevision(storedValue);
  const storagePayload = parseJsonSafe(storedValue, null);
  const legacyState = Array.isArray(storagePayload)
    ? { games: storagePayload }
    : storagePayload && typeof storagePayload === 'object'
      ? storagePayload
      : null;

  if (!legacyState) {
    return normalizeAppStateData(appState);
  }

  const fallbackState = {
    games: Array.isArray(legacyState.games) ? legacyState.games : [],
    powerLevels: legacyState.powerLevels && typeof legacyState.powerLevels === 'object' ? legacyState.powerLevels : {},
    deckLists: Array.isArray(legacyState.deckLists) ? legacyState.deckLists : [],
    decks: Array.isArray(legacyState.decks) ? legacyState.decks : [],
    records: Array.isArray(legacyState.records) ? legacyState.records : [],
    draftResults: Array.isArray(legacyState.draftResults) ? legacyState.draftResults : [],
    activeGame: legacyState.activeGame && typeof legacyState.activeGame === 'object' ? legacyState.activeGame : null,
    activeGameUndo: Array.isArray(legacyState.activeGameUndo) ? legacyState.activeGameUndo : [],
  };

  return normalizeAppStateData(fallbackState);
}

function ensureLocalStateHydrated() {
  if (localStateHydrated) return;
  appState = loadLocalState();
  initialAuditState = JSON.parse(JSON.stringify(buildPersistedAppStatePayload(appState)));
  activeGameState = loadActiveGameState();
  activeGameUndoState = loadActiveGameUndoState();
  localStateHydrated = true;
}

function persistLocalState(state) {
  if (!localStateHydrated) throw new Error('Local state must be loaded before it can be saved.');
  appState = normalizeAppStateData({
    ...appState,
    ...(state && typeof state === 'object' ? state : {}),
  });
  persistAppStateToStorage(appState);
}

function loadActiveGameState() {
  return normalizeActiveGameStateData(appState?.activeGame);
}

function loadActiveGameUndoState() {
  return Array.isArray(appState?.activeGameUndo)
    ? appState.activeGameUndo.map((entry) => normalizeActiveGameStateData(entry)).filter(Boolean)
    : [];
}

function persistActiveGameUndoState(state) {
  const normalizedState = Array.isArray(state)
    ? state.map((entry) => normalizeActiveGameStateData(cloneActiveGameState(entry))).filter(Boolean)
    : state
      ? [normalizeActiveGameStateData(cloneActiveGameState(state))]
      : [];

  activeGameUndoState = normalizedState;
  persistLocalState({ ...appState, activeGameUndo: normalizedState });
}

function cloneActiveGameState(state) {
  return state ? parseJsonSafe(JSON.stringify(state), null) : null;
}

function persistActiveGameState(state) {
  const normalizedState = normalizeActiveGameStateData(state);
  activeGameState = normalizedState;
  persistLocalState({ ...appState, activeGame: normalizedState });
}

function generateId() {
  return crypto.randomUUID?.() || `${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`;
}

function getQueryParam(name) {
  return new URLSearchParams(window.location.search).get(name);
}

function loadGames() {
  ensureLocalStateHydrated();
  const games = Array.isArray(appState.games) ? appState.games : [];
  let updated = false;

  games.forEach((game) => {
    if (!game.id) {
      game.id = generateId();
      updated = true;
    }
  });

  if (updated) {
    saveGames(games);
  }

  return games;
}

function saveGames(games) {
  appState = normalizeAppStateData({
    ...appState,
    games: Array.isArray(games) ? games : [],
  });
  persistLocalState(appState);

  // Storage events do not fire in the same tab, so update the deck-builder
  // performance panel immediately after game saves.
  if (window.CommanderDeckBuilder?.hasView?.()) {
    const activeDeck = applyDeckBuilderDraftMeta(ensureActiveDeckBuilderRecord() || null);
    if (activeDeck) {
      renderDeckBuilderBreakdown(activeDeck);
    }
  }

}

function loadDeckLists() {
  return Array.isArray(appState.deckLists) ? appState.deckLists : [];
}

function loadDecks() {
  return Array.isArray(appState.decks) ? appState.decks : [];
}

function saveDeckLists(deckLists) {
  appState = normalizeAppStateData({
    ...appState,
    deckLists: Array.isArray(deckLists) ? deckLists : [],
  });
  persistLocalState(appState);
}

function saveDecks(decks, options = {}) {
  const { deferPersist = false, delay = DECKS_RAPID_ACTION_PERSIST_DEBOUNCE_MS } = options;
  appState = normalizeAppStateData({
    ...appState,
    decks: Array.isArray(decks) ? decks : [],
  });

  if (!deferPersist) {
    if (decksPersistTimer) {
      clearTimeout(decksPersistTimer);
      decksPersistTimer = null;
    }

    persistLocalState(appState);
    return;
  }

  if (Number(delay) <= 0) {
    if (decksPersistTimer) {
      clearTimeout(decksPersistTimer);
      decksPersistTimer = null;
    }

    persistLocalState(appState);
    return;
  }

  if (decksPersistTimer) {
    clearTimeout(decksPersistTimer);
  }

  decksPersistTimer = setTimeout(() => {
    decksPersistTimer = null;
    persistLocalState(appState);
  }, delay);
}

function flushQueuedDeckPersist({ force = false } = {}) {
  if (!decksPersistTimer && !force) {
    return;
  }

  if (decksPersistTimer) {
    clearTimeout(decksPersistTimer);
  }
  decksPersistTimer = null;
  persistLocalState(appState);

}

function normalizeList(value) {
  return value
    .split(',')
    .map((item) => normalizeIdentityLabel(item))
    .filter(Boolean);
}

function getLiveCommanderOptionValues() {
  return getUniqueValuesBySimilarity(
    loadDecks()
      .map(normalizeDeckRecord)
      .filter((deck) => Boolean(deck?.commander?.name))
      .filter((deck) => deck.inRotation !== false)
      .map((deck) => deck.commander.name),
  );
}

async function acquireWakeLock() {
  if (!('wakeLock' in navigator)) {
    return;
  }
  try {
    wakeLockSentinel = await navigator.wakeLock.request('screen');
    wakeLockSentinel.addEventListener('release', () => {
      wakeLockSentinel = null;
    });
  } catch {
    wakeLockSentinel = null;
  }
}

function releaseWakeLock() {
  if (wakeLockSentinel) {
    wakeLockSentinel.release();
    wakeLockSentinel = null;
  }
}

function getGameById(id) {
  const games = loadGames();
  return games.find((game) => game.id === id) || null;
}

function escapeHtml(value) {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function getCanonicalValues(values) {
  return getUniqueValuesBySimilarity(Array.from(buildCanonicalIdentityMapFromValues(values).values()));
}

function getLookupDisplayValues(values) {
  if (!window.CommanderGameTracker?.hasView?.()) return getUniqueValuesBySimilarity(values);
  const key = JSON.stringify(values);
  if (!trackerLookupValuesCache.has(key)) {
    if (trackerLookupValuesCache.size >= 40) trackerLookupValuesCache.clear();
    trackerLookupValuesCache.set(key, getUniqueValuesBySimilarity(values));
  }
  return trackerLookupValuesCache.get(key);
}

if (typeof window !== 'undefined' && !window.getCanonicalValues) {
  window.getCanonicalValues = getCanonicalValues;
}

function updateFormDatalists(games) {
  const players = [];
  const commanders = [];
  const deckLists = loadDeckLists();
  const decks = loadDecks();

  games.forEach((game) => {
    getGameRows(game).forEach((row) => {
      if (row.player) {
        players.push(row.player);
      }
      if (row.commander) {
        commanders.push(row.commander);
      }
    });
  });

  deckLists.forEach((entry) => {
    const commander = (entry?.commander || '').trim();
    const owner = (entry?.owner || '').trim();
    if (owner) {
      players.push(owner);
    }
    if (commander) {
      commanders.push(commander);
    }
  });

  decks.forEach((deck) => {
    if (deck?.owner) {
      players.push(deck.owner);
    }
    if (deck?.commander?.name) {
      commanders.push(deck.commander.name);
    }
  });

  (Array.isArray(appState.draftResults) ? appState.draftResults : []).forEach((entry) => {
    if (entry?.player) {
      players.push(entry.player);
    }
  });

  knownPlayers = getUniqueValuesBySimilarity(Array.from(buildCanonicalIdentityMapFromValues(players).values()));
  knownCommanders = getUniqueValuesBySimilarity(Array.from(buildCanonicalIdentityMapFromValues(commanders).values()));

  applyFormDatalists();
  saveTrackerLookupCache();
}

function applyFormDatalists() {
  if (playerDatalist) {
    buildDatalistOptions(playerDatalist, knownPlayers);
  }
  if (commanderDatalist) {
    buildDatalistOptions(commanderDatalist, window.CommanderLiveGame?.hasView?.() ? getLiveCommanderOptionValues() : knownCommanders);
  }
  refreshRowSelectors();
  attachLookupWrapperHandlers(document);
}

function normalizeDeckListEntry(entry) {
  if (!entry || typeof entry !== 'object') {
    return null;
  }

  const playerMap = buildCanonicalIdentityMapFromValues(knownPlayers);
  const commanderMap = buildCanonicalIdentityMapFromValues(knownCommanders.concat(Object.keys(loadCommanderPowerLevels())));
  const commander = canonicalizeIdentityValue(entry.commander, commanderMap);
  const commanderOracleId = String(entry.commanderOracleId || '').trim();
  const owner = canonicalizeIdentityValue(entry.owner, playerMap);
  const url = String(entry.url || '').trim();
  if (!commander || !url) {
    return null;
  }

  return {
    id: entry.id || generateId(),
    commander,
    commanderOracleId,
    owner,
    url,
    deckId: String(entry.deckId || '').trim(),
  };
}

function populateDeckBuilderLookupMenus() {
  window.CommanderDeckBuilder?.populateDeckBuilderLookupMenus?.();
  attachLookupWrapperHandlers(document);
}

function getDeckBuilderHref(deckId) {
  const query = new URLSearchParams();
  if (deckId) {
    query.set('deckId', deckId);
  }

  const queryString = query.toString();
  return `deckbuilder.html${queryString ? `?${queryString}` : ''}`;
}

function canCurrentUserEditDeck(deck) {
  return false;
}

function getDeckReadOnlyMessage(deck) {
  return 'Read-only: deck editing is unavailable while the backend is being rebuilt.';
}

function ensureActiveDeckBuilderRecord(options = {}) {
  return window.CommanderDeckBuilder?.ensureActiveDeckBuilderRecord?.(options) || null;
}

function getDeckBuilderSyncState() {
  return window.CommanderDeckBuilder?.getSyncState?.() || { activeDeckId: '', hasUnsavedChanges: false };
}

function hasUnsavedDeckBuilderChanges() {
  return window.CommanderDeckBuilder?.hasUnsavedDeckBuilderChanges?.() || false;
}

function applyDeckBuilderDraftMeta(deck) {
  return window.CommanderDeckBuilder?.applyDeckBuilderDraftMeta?.(deck) ?? deck;
}

// Returns true if the card has the generic "Partner" keyword (NOT "Partner with X").
async function fetchDeckSearchResultsList(query) {
  const normalizedQuery = String(query || '').trim().toLowerCase();
  if (!normalizedQuery) {
    return [];
  }

  if (deckBuilderSearchCache.has(normalizedQuery)) {
    return deckBuilderSearchCache.get(normalizedQuery);
  }

  throw new Error('Card search is unavailable while the backend is being rebuilt.');
}

async function fetchDeckCardByName(name) {
  const normalizedName = String(name || '').trim().toLowerCase();
  if (!normalizedName) {
    return null;
  }

  if (deckBuilderCardCache.has(normalizedName)) {
    const cached = deckBuilderCardCache.get(normalizedName);
    if (cached.manaCost || cached.cardFaces?.length) {
      return cached;
    }
    deckBuilderCardCache.delete(normalizedName);
  }

  throw new Error('Card lookup is unavailable while the backend is being rebuilt.');
}

function renderDeckBuilderBreakdown(deck) {
  return window.CommanderDeckBuilder?.renderBreakdown?.(deck);
}

function refresh() {
  if (!localStateHydrated) {
    applyFormDatalists();
    initializeMobileSortControls();
    applyResponsiveTableLabels();
    initializeTableColumnResizers();
    return;
  }
  const games = loadGames();
  const shouldUpdateLookupCaches = Boolean(
    window.CommanderGameTracker?.hasView?.()
    || window.CommanderLiveGame?.hasView?.()
    || window.CommanderDeckBuilder?.hasView?.()
    || window.CommanderStats?.hasView?.()
  );
  const hasCommanderStatsView = Boolean(window.CommanderStats?.hasView());
  const hasDeckSelectorView = Boolean(window.CommanderDeckSelector?.hasView());
  const hasDeckBuilderView = Boolean(window.CommanderDeckBuilder?.hasView?.());
  const hasLiveView = Boolean(window.CommanderLiveGame?.hasView?.());

  if (shouldUpdateLookupCaches) {
    updateFormDatalists(games);
    renderIdentityRenameOptions();
  }

  if (hasCommanderStatsView) {
    window.CommanderStats.render(games);
  }

  if (hasDeckSelectorView) {
    window.CommanderDeckSelector.render();
  }

  if (hasDeckBuilderView) {
    window.CommanderDeckBuilder?.render?.();
  }

  if (hasLiveView) {
    window.CommanderLiveGame.refresh();
  }

  initializeMobileSortControls();
  applyResponsiveTableLabels();
  initializeTableColumnResizers();

}

document.addEventListener('click', (event) => {
  const rulingsCardImage = event.target.closest('.rulings-card-image');
  if (!rulingsCardImage || !cardImageModal) {
    return;
  }

  openCardImageModal(rulingsCardImage.currentSrc || rulingsCardImage.src, rulingsCardImage.alt || 'Card image');
});

document.addEventListener('click', (event) => {
  if (pageSwitch && pageSwitch.classList.contains('is-open') && !event.target.closest('.page-switch')) {
    closePrimaryMenu();
  }

});

document.addEventListener('keydown', (event) => {
  if (event.key !== 'Escape') {
    return;
  }

  if (pageSwitch && pageSwitch.classList.contains('is-open')) {
    closePrimaryMenu();
    return;
  }

  if (liveModalPrompt && !liveModalPrompt.hidden) {
    hideLiveModal(null);
    return;
  }

});

document.querySelectorAll('[data-sort-table]').forEach((table) => {
  table.addEventListener('click', handleSortableHeaderClick);
  table.addEventListener('keydown', handleSortableHeaderKeydown);
});

window.addEventListener('storage', (event) => {
  if ([
    STORAGE_KEY,
    EXPECTED_POWER_STORAGE_KEY,
    DECK_LIST_STORAGE_KEY,
    DECKS_STORAGE_KEY,
    RECORDS_STORAGE_KEY,
    ACTIVE_GAME_STORAGE_KEY,
    ACTIVE_GAME_UNDO_STORAGE_KEY,
  ].includes(event.key)) {
    appState = loadLocalState();
    localStateHydrated = true;
    initialAuditState = JSON.parse(JSON.stringify(buildPersistedAppStatePayload(appState)));
    activeGameState = loadActiveGameState();
    activeGameUndoState = loadActiveGameUndoState();
    refresh();
  }
});

document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'visible' && activeGameState && !wakeLockSentinel) {
    acquireWakeLock();
  }
});

function flushStateForPageExit({ forceSync = false } = {}) {
  if (!localStateHydrated) return;
  const now = Date.now();
  if (now - pageExitFlushStamp < 250 && !forceSync) {
    return;
  }

  pageExitFlushStamp = now;

  // Discard uncommitted deck-builder staging BEFORE anything below persists state.
  // The builder stages edits into appState.decks in memory only — leaving the page
  // without Save Deck is supposed to discard them — but this exit flush was writing
  // them into localStorage. That leak is how never-saved "Untitled Deck" records
  // ended up on the Decks page even though they were never synced to the cloud KV.
  const deckBuilderSyncState = getDeckBuilderSyncState();
  if (deckBuilderSyncState.hasUnsavedChanges && deckBuilderSyncState.activeDeckId) {
    const storedDecks = parseJsonSafe(readLocalStorageValue(DECKS_STORAGE_KEY) || '', []);
    const storedDecksById = new Map(
      (Array.isArray(storedDecks) ? storedDecks : [])
        .map((deck) => [String(deck?.id || ''), deck])
        .filter(([deckId]) => deckId),
    );
    appState = normalizeAppStateData({
      ...appState,
      decks: (Array.isArray(appState.decks) ? appState.decks : [])
        .map((deck) => (deck && deck.id === deckBuilderSyncState.activeDeckId ? storedDecksById.get(deck.id) || null : deck))
        .filter(Boolean),
    });
  }

  flushQueuedDeckPersist({ force: true });
  persistLocalState(appState);
  saveTrackerLookupCache();
}

function handleInternalPageNavigation(event) {
  const anchor = event.target instanceof Element ? event.target.closest('a[href]') : null;
  if (!anchor || anchor.hasAttribute('download')) {
    return;
  }

  const href = anchor.getAttribute('href') || '';
  const normalizedHref = String(href || '').trim();
  if (!normalizedHref || normalizedHref.startsWith('#') || normalizedHref.startsWith('mailto:') || normalizedHref.startsWith('tel:') || normalizedHref.startsWith('javascript:')) {
    return;
  }

  const target = anchor.getAttribute('target') || '';
  if (target === '_blank' || target === '_parent' || target === '_top') {
    return;
  }

  try {
    const absoluteUrl = new URL(normalizedHref, window.location.href);
    if (absoluteUrl.origin !== window.location.origin) {
      return;
    }
  } catch (error) {
    return;
  }

  event.preventDefault();
  flushStateForPageExit({ forceSync: true });
  window.setTimeout(() => {
    window.location.assign(normalizedHref);
  }, 80);
}

document.addEventListener('click', handleInternalPageNavigation, true);


window.addEventListener('resize', () => {
  closePrimaryMenu();
  window.CommanderLiveGame?.handleViewportChange?.();
});

window.addEventListener('orientationchange', () => {
  closePrimaryMenu();
  window.setTimeout(() => {
    window.CommanderLiveGame?.handleViewportChange?.();
  }, 100);
});

window.addEventListener('load', () => {
  window.CommanderLiveGame?.refreshViewport?.();
});

window.visualViewport?.addEventListener('resize', () => {
  window.CommanderLiveGame?.refreshViewport?.();
});

document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'hidden') {
    flushStateForPageExit();
  }
});

window.addEventListener('pagehide', () => {
  flushStateForPageExit({ forceSync: true });
});

function setupSyncUi() {
  if (syncNowButton) syncNowButton.disabled = true;
  if (syncStatus) {
    if (storageErrorMessage) {
      showStorageError();
    } else {
      syncStatus.textContent = 'Cloud sync is unavailable while the backend is being rebuilt. Changes are saved on this device only.';
      syncStatus.classList.remove('status-neutral', 'status-success', 'status-error');
      syncStatus.classList.add('status-muted');
    }
  }
}

function initializeApp() {
  if (window.CommanderHistory?.hasView?.() || window.CommanderPlayerStats?.hasView?.() || window.CommanderRankings?.hasView?.() || window.CommanderDeckLibrary?.hasView?.() || window.CommanderDeckSelector?.hasView?.() || window.CommanderBuilderController?.hasView?.() || window.CommanderRecords?.hasView?.() || window.CommanderGameTracker?.hasView?.()) {
    // These pages read from the game service, so browser-stored data is not needed here.
    localStateHydrated = false;
  } else {
    appState = loadLocalState();
    initialAuditState = JSON.parse(JSON.stringify(buildPersistedAppStatePayload(appState)));
    activeGameState = loadActiveGameState();
    activeGameUndoState = loadActiveGameUndoState();
  }
  initializePrimaryMenu();
  setupSyncUi();

  const pendingDeckCommanderPrefill = window.CommanderDeckBuilder?.hasView?.() && !getQueryParam('deckId')
    ? getQueryParam('commander') || ''
    : '';

  window.CommanderLiveGame?.init?.();
  refresh();

  if (pendingDeckCommanderPrefill) {
    window.CommanderDeckBuilder?.setCommanderPrefill?.(pendingDeckCommanderPrefill);
    window.CommanderDeckBuilder?.render?.();
  }
  auditReady = true;
}

initializeApp();