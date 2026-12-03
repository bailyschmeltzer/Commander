const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');

const source = fs.readFileSync(`${__dirname}\\app.js`, 'utf8');

function loadFunctions(names, globals = {}) {
  const declarations = names.map((name) => {
    const match = source.match(new RegExp(`^(?:async )?function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^\\}`, 'm'));
    assert.ok(match, `Missing function: ${name}`);
    return match[0];
  });
  const context = vm.createContext(globals);
  vm.runInContext(declarations.join('\n'), context);
  return context;
}

test('existing owned and ownerless decks remain read-only', () => {
  const app = loadFunctions(['canCurrentUserEditDeck', 'getDeckReadOnlyMessage']);
  assert.equal(app.canCurrentUserEditDeck({ id: 'one', ownerUserId: 'owner' }), false);
  assert.equal(app.canCurrentUserEditDeck({ id: 'two' }), false);
  assert.match(app.getDeckReadOnlyMessage({ id: 'one' }), /read-only/i);
});

test('cloud sync remains disabled while login is separate', () => {
  const controls = Array.from({ length: 5 }, () => ({ disabled: false }));
  const app = loadFunctions(['setupSyncUi'], {
    syncUserInput: controls[0],
    syncTokenInput: controls[1],
    syncConnectButton: controls[2],
    syncDisconnectButton: controls[3],
    syncNowButton: controls[4],
    syncStatus: null,
    storageErrorMessage: '',
  });
  app.setupSyncUi();
  assert.equal(controls[4].disabled, true);
});

test('storage write failures are visible in the status panel', () => {
  const status = { textContent: '', classList: { add() {}, remove() {} } };
  const app = loadFunctions(['showStorageError', 'writeLocalStorageValue'], {
    syncStatus: status,
    storageErrorMessage: '',
    localStorage: { setItem() { throw new Error('storage full'); } },
  });
  assert.equal(app.writeLocalStorageValue('key', 'value'), false);
  assert.match(status.textContent, /storage full/);
});

test('only successfully persisted app changes are sent to the audit queue', () => {
  const previous = { games: [], powerLevels: {}, deckLists: [], decks: [], records: [], draftResults: [], activeGame: null, activeGameUndo: [] };
  const next = { ...previous, games: [{ id: 'one' }] };
  const changes = [];
  let canWrite = false;
  const app = loadFunctions(['getStoredStateRevision', 'serializeStateWithRevision', 'persistAppStateToStorage'], {
    normalizeAppStateData: (state) => state,
    buildPersistedAppStatePayload: (state) => state,
    parseJsonSafe: JSON.parse,
    readLocalStorageValue: () => JSON.stringify(previous),
    writeLocalStorageValue: () => canWrite,
    removeLocalStorageValue: () => true,
    STORAGE_KEY: 'games',
    EXPECTED_POWER_STORAGE_KEY: 'power',
    DECK_LIST_STORAGE_KEY: 'lists',
    DECKS_STORAGE_KEY: 'decks',
    RECORDS_STORAGE_KEY: 'records',
    ACTIVE_GAME_STORAGE_KEY: 'active',
    ACTIVE_GAME_UNDO_STORAGE_KEY: 'undo',
    auditReady: true,
    initialAuditState: previous,
    appStateRevision: 'old-revision',
    generateId: () => 'revision-1',
    window: { CommanderAudit: { recordChanges: (...args) => changes.push(args) } },
  });
  app.persistAppStateToStorage(next);
  assert.equal(changes.length, 0);
  assert.equal(app.appStateRevision, '');
  canWrite = true;
  app.persistAppStateToStorage(next);
  assert.equal(changes.length, 1);
  assert.equal(changes[0][1].games[0].id, 'one');
});

test('tracker lookup cache is used only for the matching saved-state revision', () => {
  let parsed = [];
  let state = '{"__lookupRevision":"revision-1","games":[{"id":"one"}]}';
  let cache = JSON.stringify({ version: 1, revision: 'revision-1', players: ['Alex'], commanders: ['Atraxa'] });
  const app = loadFunctions(['getStoredStateRevision', 'loadTrackerLookupCache'], {
    STORAGE_KEY: 'games',
    TRACKER_LOOKUP_STORAGE_KEY: 'lookups',
    appStateRevision: '',
    readLocalStorageValue: (key) => key === 'games' ? state : cache,
    parseJsonSafe: (value) => { parsed.push(value); return JSON.parse(value); },
  });
  assert.equal(app.loadTrackerLookupCache().players[0], 'Alex');
  assert.deepEqual(parsed, [cache]);
  state = state.replace('revision-1', 'revision-2');
  assert.equal(app.loadTrackerLookupCache(), null);
  state = '[{"id":"legacy"}]';
  assert.equal(app.loadTrackerLookupCache(), null);
  cache = JSON.stringify({ version: 1, revision: 'revision-1', players: [42], commanders: [] });
  state = '{"__lookupRevision":"revision-1","games":[]}';
  assert.equal(app.loadTrackerLookupCache(), null);
});

test('lookup revisions remain stable for unchanged data and change for writes', () => {
  let nextId = 0;
  const app = loadFunctions(['getStoredStateRevision', 'serializeStateWithRevision'], {
    generateId: () => `revision-${++nextId}`,
  });
  const first = app.serializeStateWithRevision({ games: [1] }, null);
  const unchanged = app.serializeStateWithRevision({ games: [1] }, first.value);
  const changed = app.serializeStateWithRevision({ games: [1, 2] }, unchanged.value);
  assert.equal(unchanged.revision, first.revision);
  assert.notEqual(changed.revision, first.revision);
  assert.deepEqual(JSON.parse(changed.value).games, [1, 2]);
});

test('tracker lookup menus reuse results only for matching option lists', () => {
  let calculations = 0;
  const app = loadFunctions(['getLookupDisplayValues'], {
    window: { CommanderGameTracker: { hasView: () => true } },
    trackerLookupValuesCache: new Map(),
    getUniqueValuesBySimilarity: (values) => { calculations += 1; return values.slice().sort(); },
  });
  assert.deepEqual(app.getLookupDisplayValues(['B', 'A']), ['A', 'B']);
  assert.deepEqual(app.getLookupDisplayValues(['B', 'A']), ['A', 'B']);
  assert.deepEqual(app.getLookupDisplayValues(['C']), ['C']);
  assert.equal(calculations, 2);
});

test('uncached card lookups report that the backend is unavailable', async () => {
  const app = loadFunctions(
    ['fetchDeckSearchResultsList', 'fetchDeckCardByName'],
    { deckBuilderSearchCache: new Map(), deckBuilderCardCache: new Map() },
  );
  await assert.rejects(app.fetchDeckSearchResultsList('card'), /unavailable/i);
  await assert.rejects(app.fetchDeckCardByName('card'), /unavailable/i);
});
