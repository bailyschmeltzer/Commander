const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');

const source = fs.readFileSync(`${__dirname}\\app.js`, 'utf8');

test('commander stats initializes before app.js and displays login status safely', () => {
  const cell = { textContent: '' };
  const table = { innerHTML: '', querySelector: () => cell, addEventListener() {} };
  const listeners = {};
  const context = vm.createContext({
    document: { getElementById: (id) => id === 'commander-stats-body' ? table : null },
    window: { addEventListener: (name, listener) => { listeners[name] = listener; } },
  });
  vm.runInContext(fs.readFileSync(`${__dirname}\\commanderstats.js`, 'utf8'), context);
  assert.equal(cell.textContent, 'Checking login...');
  assert.equal(context.window.CommanderStats.hasView(), true);
  listeners['commander:auth']({ detail: { user: null } });
  assert.equal(cell.textContent, 'Log in to view commander stats.');
});

test('legacy deck links remain visible without built decks and reject unsafe URLs', async () => {
  const table = { innerHTML: '' };
  const links = { innerHTML: '', textContent: '' };
  const listeners = {};
  const context = vm.createContext({
    URL, TypeError,
    document: {
      getElementById: (id) => ({ 'deck-library-body': table, 'legacy-deck-links': links }[id] || null),
    },
    window: { addEventListener: (name, listener) => { listeners[name] = listener; } },
    fetch: async () => ({
      ok: true,
      json: async () => ({ decks: [], legacyLinks: [
        { owner: '<Alex>', commander: 'Atraxa', url: 'https://example.test/deck' },
        { owner: 'Blair', commander: 'Unsafe', url: 'javascript:alert(1)' },
      ] }),
    }),
    getTableSort: () => ({}),
    updateSortableTableIndicators() {},
  });
  vm.runInContext(fs.readFileSync(`${__dirname}\\decklists.js`, 'utf8'), context);
  listeners['commander:auth']({ detail: { user: { username: 'alex' } } });
  await new Promise((resolve) => setImmediate(resolve));
  assert.match(table.innerHTML, /No built decks yet/);
  assert.match(links.innerHTML, /&lt;Alex&gt;/);
  assert.match(links.innerHTML, /href="https:\/\/example\.test\/deck"/);
  assert.match(links.innerHTML, /Invalid link/);
  assert.doesNotMatch(links.innerHTML, /javascript:/);
  context.window.CommanderDeckLibrary.render();
  assert.match(links.innerHTML, /example\.test\/deck/);
});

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

test('storage write failures are visible in the status panel', () => {
  const status = { textContent: '', hidden: true };
  const app = loadFunctions(['showStorageError', 'writeLocalStorageValue'], {
    storageStatus: status,
    storageErrorMessage: '',
    localStorage: { setItem() { throw new Error('storage full'); } },
  });
  assert.equal(app.writeLocalStorageValue('key', 'value'), false);
  assert.match(status.textContent, /storage full/);
  assert.equal(status.hidden, false);
});

test('page-exit flushing preserves local decks while server edits are staged separately', () => {
  const state = { decks: [{ id: 'one', name: 'Browser copy' }] };
  const saved = [];
  const app = loadFunctions(['flushStateForPageExit'], {
    localStateHydrated: true, pageExitFlushStamp: 0, appState: state,
    flushQueuedDeckPersist: () => {}, persistLocalState: (value) => saved.push(value),
    saveTrackerLookupCache: () => {},
  });
  app.flushStateForPageExit({ force: true });
  assert.equal(saved[0].decks[0].name, 'Browser copy');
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

test('card images preserve print and face URLs through the current proxy', () => {
  const source = fs.readFileSync(`${__dirname}\\card-images.js`, 'utf8');
  const context = vm.createContext({ URL, window: { location: { href: 'https://example.test/deckbuilder.html', origin: 'https://example.test' } } });
  vm.runInContext(source, context);
  const image = 'https://cards.scryfall.io/large/back/a/b/print-id.jpg?123';
  const expected = `/api/commander-image?url=${encodeURIComponent(image)}`;
  assert.equal(context.cardImageUrl(image), expected);
  assert.equal(context.cardImageUrl(`https://commander.cards45and12.workers.dev/api/commander-image?src=${encodeURIComponent(image)}`), expected);
  assert.equal(context.cardImageUrl(expected), expected);
  assert.equal(context.cardImageUrl(`https://example.test${expected}`), expected);
  assert.equal(context.cardImageUrl(''), '');
  const other = 'https://example.org/card.jpg';
  assert.equal(context.cardImageUrl(other), other);
  const malicious = `https://commander.cards45and12.workers.dev/api/commander-image?src=${encodeURIComponent(other)}`;
  assert.equal(context.cardImageUrl(malicious), malicious);
});

test('playtest card faces, image previews, and zone piles use the card image proxy', () => {
  const helper = fs.readFileSync(`${__dirname}\\card-images.js`, 'utf8');
  const playtest = fs.readFileSync(`${__dirname}\\playtest\\playtest.js`, 'utf8');
  const declarations = ['createCardElement', 'renderZonePile', 'openImageModal'].map((name) => {
    const match = playtest.match(new RegExp(`^  function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^  \\}`, 'm'));
    assert.ok(match, `Missing function: ${name}`);
    return match[0];
  });
  const element = () => ({
    dataset: {}, style: {}, children: [], events: {},
    classList: { toggle() {} },
    appendChild(child) { this.children.push(child); },
    addEventListener(name, callback) { this.events[name] = callback; },
  });
  const imageModalImage = element();
  const imageModal = { hidden: true };
  const context = vm.createContext({
    URL, window: { location: { href: 'https://example.test/playtest.html', origin: 'https://example.test' } },
    document: { createElement: element }, imageModalImage, imageModal,
    state: { selectedCardId: '' }, summarizeCounters: () => '', summarizeCardDetails: () => '',
    escapeHtml: (value) => value,
  });
  vm.runInContext(`${helper}\n${declarations.join('\n')}`, context);
  const front = 'https://cards.scryfall.io/normal/front/a/b/front.jpg';
  const back = 'https://cards.scryfall.io/large/back/a/b/back.jpg';
  const legacy = `https://commander.cards45and12.workers.dev/api/commander-image?src=${encodeURIComponent(front)}`;
  const card = { name: 'Front', imageUri: legacy, faceIndex: 1, cardFaces: [{ name: 'Front', imageUri: front }, { name: 'Back', imageUri: back }] };
  const node = context.createCardElement(card, 'hand');
  assert.equal(node.children[0].src, `/api/commander-image?url=${encodeURIComponent(back)}`);
  node.events.dblclick({ stopPropagation() {} });
  assert.equal(imageModalImage.src, `/api/commander-image?url=${encodeURIComponent(back)}`);
  assert.equal(imageModalImage.alt, 'Back');
  const pile = element();
  context.renderZonePile(pile, [card], false);
  assert.match(pile.style.backgroundImage, /\/api\/commander-image\?url=/);
  assert.ok(pile.style.backgroundImage.includes(encodeURIComponent(front)));
});

function loadPlaytestFunctions(names, globals) {
  const playtest = fs.readFileSync(`${__dirname}\\playtest\\playtest.js`, 'utf8');
  const declarations = names.map((name) => {
    const match = playtest.match(new RegExp(`^  (?:async )?function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^  \\}`, 'm'));
    assert.ok(match, `Missing playtest function: ${name}`);
    return match[0];
  });
  const context = vm.createContext(globals);
  vm.runInContext(declarations.join('\n'), context);
  return context;
}

test('playtest catalog uses server records over matching browser decks', () => {
  const state = {};
  const context = loadPlaytestFunctions(['updateDeckCatalog'], {
    state,
    browserDecks: [{ id: 'one', name: 'Old copy' }, { id: 'two', name: 'Browser only' }],
    serverDecks: [{ id: 'one', name: 'Current deck', owner: 'Alex' }],
  });
  context.updateDeckCatalog();
  assert.equal(state.deckCatalog.length, 2);
  assert.equal(state.deckCatalog.find((deck) => deck.id === 'one').name, 'Current deck');
  assert.equal(state.deckCatalog.find((deck) => deck.id === 'one').source, 'server');
  assert.equal(state.deckCatalog.find((deck) => deck.id === 'two').source, 'browser');
});

test('playtest ignores a previous account catalog response and keeps browser decks on errors', async () => {
  const state = { deckId: '', deckCatalog: [] };
  const deckStatusEl = {};
  let resolveResponse;
  const context = loadPlaytestFunctions(['updateDeckCatalog', 'refreshDeckCatalog'], {
    state, deckStatusEl, deckSelect: { value: '' }, user: { username: 'first' },
    catalogRequestId: 0, browserDecks: [{ id: 'local', name: 'Local' }], serverDecks: [],
    loadDeckCatalog: () => {}, renderDeckOptions: () => {},
    fetch: () => new Promise((resolve) => { resolveResponse = resolve; }),
  });
  const first = context.refreshDeckCatalog();
  context.user = null;
  await context.refreshDeckCatalog();
  resolveResponse({ ok: true, json: async () => ({ decks: [{ id: 'server', name: 'Old account' }] }) });
  await first;
  assert.equal(state.deckCatalog.length, 1);
  assert.equal(state.deckCatalog[0].source, 'browser');
  assert.match(deckStatusEl.textContent, /log in/i);

  context.user = { username: 'second' };
  const failed = context.refreshDeckCatalog();
  resolveResponse({ ok: false, json: async () => ({ error: 'Deck service unavailable.' }) });
  await failed;
  assert.match(deckStatusEl.textContent, /Deck service unavailable/);
  assert.equal(state.deckCatalog[0].id, 'local');
});

test('playtest loads full server decks and leaves sessions intact on failure or stale requests', async () => {
  const state = { deckId: 'original', deckName: 'Original', deckCatalog: [{ id: 'one', name: 'Current', source: 'server' }], zones: {} };
  let resolveResponse;
  let status = '';
  let fetchedUrl = '';
  const context = loadPlaytestFunctions(['normalizeDeckCardEntry', 'normalizeDeckRecord', 'expandDeckCards', 'loadDeckIntoSession'], {
    state, deckLoadRequestId: 0, shuffleSeedInput: { value: '' },
    fetch: (url) => { fetchedUrl = url; return new Promise((resolve) => { resolveResponse = resolve; }); },
    setStatus: (value) => { status = value; },
    makeCardInstance: (card, zone, options) => ({ ...card, zone, isCommanderCard: options.isCommanderCard }),
    shuffleArray: (cards) => cards,
    commitMutation: (callback) => callback(),
    hydrateLoadedDeckCardFaces: () => {},
  });
  const failed = context.loadDeckIntoSession('one');
  resolveResponse({ ok: false, json: async () => ({ error: 'Full record missing.' }) });
  await failed;
  assert.equal(state.deckId, 'original');
  assert.match(status, /Full record missing.*current session was not changed/i);

  const stale = context.loadDeckIntoSession('one');
  context.deckLoadRequestId += 1;
  resolveResponse({ ok: true, json: async () => ({ deck: { id: 'one', name: 'Current', cards: [{ name: 'Island' }] } }) });
  await stale;
  assert.equal(state.deckId, 'original');

  const loaded = context.loadDeckIntoSession('one');
  resolveResponse({ ok: true, json: async () => ({ deck: {
    id: 'one', name: 'Current', commander: { name: 'Leader' },
    cards: [{ name: 'Island', count: 2 }, { name: 'Double', cardFaces: [{ name: 'Front' }, { name: 'Back' }] }],
  } }) });
  await loaded;
  assert.equal(fetchedUrl, '/api/decks/detail?id=one');
  assert.equal(state.deckId, 'one');
  assert.equal(state.zones.library.length, 3);
  assert.equal(state.zones.command[0].name, 'Leader');
  assert.equal(state.zones.library.find((card) => card.name === 'Double').cardFaces[1].name, 'Back');
});

test('playtest hydrates missing faces without replacing saved art or unrelated sessions', async () => {
  const card = { instanceId: 'one', name: 'Front', cardFaces: [], imageUri: 'saved-print', imageSmallUri: 'saved-small' };
  const unrelated = { instanceId: 'other', name: 'Front', cardFaces: [], imageUri: 'other-print' };
  const state = { deckId: 'deck', zones: { library: [card, unrelated] } };
  let saved = 0;
  let request;
  const context = loadPlaytestFunctions(['hydrateLoadedDeckCardFaces'], {
    state, user: { username: 'test' }, zoneNames: ['library'], deckStatusEl: {},
    fetch: async (url, options) => {
      request = { url, body: JSON.parse(options.body) };
      return { ok: true, json: async () => ({ cards: [{ name: 'Front // Back', cardFaces: [
        { name: 'Front', imageUri: 'default-front' }, { name: 'Back', imageUri: 'default-back' },
      ] }] }) };
    },
    renderAll: () => {}, saveSession: () => { saved += 1; },
  });
  await context.hydrateLoadedDeckCardFaces('deck', [card]);
  assert.equal(request.url, '/api/deck-cards');
  assert.deepEqual(request.body.names, ['Front']);
  assert.equal(card.cardFaces[0].imageUri, 'saved-print');
  assert.equal(card.cardFaces[1].imageUri, 'default-back');
  assert.equal(unrelated.cardFaces.length, 0);
  assert.equal(saved, 1);
});

test('playtest reports card service failures without discarding the session', async () => {
  const card = { instanceId: 'one', name: 'Front', cardFaces: [] };
  const state = { deckId: 'deck', zones: { library: [card] } };
  const deckStatusEl = {};
  const context = loadPlaytestFunctions(['hydrateLoadedDeckCardFaces'], {
    state, deckStatusEl, user: { username: 'test' }, zoneNames: ['library'],
    fetch: async () => ({ ok: false, json: async () => ({ error: 'Card lookup unavailable.' }) }),
  });
  await context.hydrateLoadedDeckCardFaces('deck', [card]);
  assert.match(deckStatusEl.textContent, /Card lookup unavailable.*session remains playable/i);
  assert.equal(state.zones.library[0], card);
});

test('product menus show readable names and expose the full list on mobile', () => {
  const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
  const names = ['renderDeckBuilderProductMenu', 'getDeckBuilderPreconOptions'];
  const declarations = names.map((name) => {
    const match = builder.match(new RegExp(`^  function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^  \\}`, 'm'));
    assert.ok(match, `Missing function: ${name}`);
    return match[0];
  });
  let mobile = false;
  const context = vm.createContext({
    isMobileDropdownMode: () => mobile,
    escapeHtml: (text) => String(text).replace(/&/g, '&amp;').replace(/"/g, '&quot;'),
    syncMobileLookupSelect: () => {},
  });
  vm.runInContext(declarations.join('\n'), context);
  const duplicates = context.getDeckBuilderPreconOptions([
    { name: 'Same', code: 'ABC', fileName: 'one' },
    { name: 'Same', code: 'ABC', fileName: 'two' },
  ]);
  assert.notEqual(duplicates[0].label, duplicates[1].label);
  const options = Array.from({ length: 101 }, (_, index) => ({ label: `Deck ${index}`, value: `file${index}` }));
  const menu = { innerHTML: '', insertAdjacentHTML(_position, html) { this.innerHTML += html; }, closest() { return {}; } };
  context.renderDeckBuilderProductMenu({ value: '' }, menu, options);
  assert.match(menu.innerHTML, /data-value="Deck 0"/);
  assert.doesNotMatch(menu.innerHTML, /data-value="file0"/);
  assert.match(menu.innerHTML, /Type to filter 101 products/);
  mobile = true;
  context.renderDeckBuilderProductMenu({ value: '' }, menu, options);
  assert.match(menu.innerHTML, /data-value="Deck 100"/);
  context.renderDeckBuilderProductMenu({ value: 'Deck 100' }, menu, options);
  assert.match(menu.innerHTML, /data-value="Deck 100"/);
  assert.doesNotMatch(menu.innerHTML, /data-value="Deck 99"/);
});
