const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');

const source = fs.readFileSync('playtest/playtest.js', 'utf8');

function definition(name) {
  const match = source.match(new RegExp(`^  (?:async )?function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^  \\}`, 'm'));
  assert.ok(match, `${name} not found`);
  return match[0];
}

function harness(cards, data, choice = 'cast') {
  const status = [];
  const logs = [];
  const context = vm.createContext({
    state: {
      zones: { library: cards, hand: [], exile: [], battlefield: [] },
      selectedCardId: '', inspectedZone: 'library', inspectedZoneOpen: false,
      inspectedZoneSearch: '', libraryPreviewCount: 1, libraryPreviewMode: 'Scrying', libraryPreviewIds: ['old'],
    },
    libraryAbilityInFlight: false,
    abilityValueInput: { value: '3' },
    discoverButton: {}, cascadeButton: {},
    setStatus: (message) => status.push(message),
    console: { error() {} },
    TypeError,
    fetch: async () => ({ ok: true, json: async () => ({ cards: data }) }),
    shuffleArray: (items) => [...items].reverse(),
    getSpawnCoordinates: () => ({ x: 123, y: 456 }),
    chooseLibraryAbilityResult: async () => choice,
    commitMutation: (callback, message, action) => { callback(); logs.push({ message, action }); },
  });
  for (const name of ['lookupLibraryAbilityCards', 'planLibraryAbility', 'resolveLibraryAbility']) {
    vm.runInContext(definition(name), context);
  }
  return { context, status, logs };
}

function card(name) {
  return { instanceId: name, name, zone: 'library', faceDown: false };
}

function data(name, manaValue, typeLine, cardFaces) {
  return { name, manaValue, typeLine, cardFaces };
}

test('opening hand odds calculate exact probabilities without replacement', () => {
  const context = vm.createContext({});
  vm.runInContext(definition('openingHandProbability'), context);
  assert.ok(Math.abs(context.openingHandProbability(99, 36, 3, 7) - 0.5010769598326311) < 1e-9);
  assert.equal(context.openingHandProbability(99, 0, 1, 7), 0);
  assert.equal(context.openingHandProbability(99, 99, 7, 7), 1);
});

test('opening hand analysis uses the selected saved deck and excludes its commander', async () => {
  const context = vm.createContext({
    state: { deckCatalog: [{ id: 'one', name: 'Test deck', source: 'browser', cards: [
      { name: 'Plains', typeLine: 'Basic Land', count: 36 },
      { name: 'Spell', typeLine: 'Creature', count: 63 },
    ], commander: { name: 'Land Commander', typeLine: 'Land' } }] },
    deckSelect: { value: 'one' }, oddsTypeInput: { value: 'Land' },
    oddsMinimumInput: { value: '3' }, oddsCalculateButton: {}, oddsResult: {}, oddsRequestId: 0,
  });
  vm.runInContext(definition('openingHandProbability'), context);
  vm.runInContext(definition('calculateOpeningHandOdds'), context);
  await context.calculateOpeningHandOdds();
  assert.match(context.oddsResult.textContent, /50\.1%.*36 matching cards in 99/);
  assert.equal(context.oddsCalculateButton.disabled, false);
});

test('opening hand odds discard stale responses after input changes', async () => {
  const pending = [];
  const context = vm.createContext({
    state: { deckCatalog: [{ id: 'one', name: 'Deck', source: 'server' }] },
    deckSelect: { value: 'one' }, oddsTypeInput: { value: 'Land' },
    oddsMinimumInput: { value: '1' }, oddsCalculateButton: {}, oddsResult: {}, oddsRequestId: 0,
    fetch: () => new Promise((resolve) => pending.push(resolve)),
    normalizeDeckRecord: (deck) => deck,
  });
  for (const name of ['openingHandProbability', 'invalidateOpeningHandOdds', 'calculateOpeningHandOdds']) {
    vm.runInContext(definition(name), context);
  }
  const first = context.calculateOpeningHandOdds();
  context.oddsTypeInput.value = 'Creature';
  context.invalidateOpeningHandOdds();
  assert.match(context.oddsResult.textContent, /calculate again/i);
  const second = context.calculateOpeningHandOdds();
  const response = { ok: true, json: async () => ({ deck: { id: 'one', cards: [{ name: 'Forest', typeLine: 'Land', count: 10 }] } }) };
  pending[1](response);
  await second;
  assert.match(context.oddsResult.textContent, /0\.0%.*0 matching/);
  pending[0](response);
  await first;
  assert.match(context.oddsResult.textContent, /0\.0%.*0 matching/);
  assert.equal(context.oddsCalculateButton.disabled, false);
});

test('playtest storage failures preserve saved sessions and report unsaved changes', () => {
  let stored = '{"zones":{"library":[]}}';
  let blockedRead = true;
  let quota = false;
  let blockedRemove = false;
  const failures = [];
  const context = vm.createContext({
    PLAYTEST_SESSION_STORAGE_KEY: 'session', sessionLoadFailed: false, sessionUnsaved: false,
    sessionStorageWarning: '', catalogStorageWarning: '', storageWarningEl: {},
    window: { CommanderAudit: { failure: (action, metadata) => failures.push({ action, metadata }) } },
    localStorage: {
      getItem() { if (blockedRead) throw Object.assign(new Error('private'), { name: 'SecurityError' }); return stored; },
      setItem(key, value) { if (quota) throw Object.assign(new Error('private'), { name: 'QuotaExceededError' }); stored = value; },
      removeItem() { if (blockedRemove) throw Object.assign(new Error('private'), { name: 'SecurityError' }); stored = null; },
    },
    parseJsonSafe: (raw, fallback) => { try { return JSON.parse(raw); } catch { return fallback; } },
    getRuntimeSnapshot: () => ({ zones: { library: ['new'] } }),
    applyRuntimeSnapshot() {},
  });
  for (const name of ['renderStorageWarning', 'reportStorageFailure', 'saveSession', 'clearSession', 'loadSession']) {
    vm.runInContext(definition(name), context);
  }
  assert.equal(context.loadSession(), false);
  assert.match(context.storageWarningEl.textContent, /blocked.*not be overwritten/i);
  blockedRead = false;
  assert.equal(context.saveSession(), false);
  assert.equal(stored, '{"zones":{"library":[]}}');
  assert.equal(context.sessionUnsaved, true);
  assert.match(context.storageWarningEl.textContent, /export.*before leaving/i);
  blockedRemove = true;
  assert.equal(context.clearSession(), false);
  assert.equal(stored, '{"zones":{"library":[]}}');
  assert.equal(context.sessionUnsaved, true);
  blockedRemove = false;
  assert.equal(context.clearSession(), true);
  quota = true;
  assert.equal(context.saveSession(), false);
  assert.equal(stored, null);
  assert.match(context.storageWarningEl.textContent, /storage is full/i);
  quota = false;
  assert.equal(context.saveSession(), true);
  assert.equal(context.sessionUnsaved, false);
  assert.equal(context.storageWarningEl.hidden, true);
  stored = '{invalid';
  assert.equal(context.loadSession(), false);
  assert.equal(context.saveSession(), false);
  assert.equal(stored, '{invalid');
  assert.deepEqual(failures.map((entry) => entry.metadata.reason), ['storage-blocked', 'storage-blocked', 'storage-quota']);
  assert.doesNotMatch(JSON.stringify(failures), /private/);
});

test('playtest initialization continues when browser storage is blocked', () => {
  let bound = false;
  const listeners = [];
  const context = vm.createContext({
    DECKS_STORAGE_KEY: 'decks', PLAYTEST_SESSION_STORAGE_KEY: 'session',
    sessionLoadFailed: false, sessionUnsaved: false, sessionStorageWarning: '', catalogStorageWarning: '',
    storageWarningEl: {}, browserDecks: [], state: {}, user: null,
    localStorage: { getItem() { throw Object.assign(new Error('blocked'), { name: 'SecurityError' }); } },
    window: { addEventListener: (name) => listeners.push(name), matchMedia: () => ({ matches: false }) },
    parseJsonSafe: JSON.parse, normalizeDeckRecord: (deck) => deck,
    setStatus() {}, updateDeckCatalog() {}, renderDeckOptions() {}, bindEvents() { bound = true; },
    drawBattlefieldCanvas() {}, renderAll() {},
  });
  for (const name of ['renderStorageWarning', 'reportStorageFailure', 'loadDeckCatalog', 'loadSession', 'initialize']) {
    vm.runInContext(definition(name), context);
  }
  context.initialize();
  assert.equal(bound, true);
  assert.ok(listeners.includes('commander:auth'));
  assert.match(context.storageWarningEl.textContent, /saved session could not be read/i);
  assert.match(context.storageWarningEl.textContent, /browser decks could not be read/i);
});

test('playtest can load server decks while browser storage is blocked', async () => {
  const context = vm.createContext({
    DECKS_STORAGE_KEY: 'decks', catalogRequestId: 0, browserDecks: [], serverDecks: [],
    sessionUnsaved: false, sessionStorageWarning: '', catalogStorageWarning: '', storageWarningEl: {},
    state: { deckId: '', deckCatalog: [] }, deckSelect: { value: '' }, deckStatusEl: {},
    user: { username: 'alex' }, window: {},
    localStorage: { getItem() { throw Object.assign(new Error('blocked'), { name: 'SecurityError' }); } },
    fetch: async () => ({ ok: true, json: async () => ({ decks: [{ id: 'one', name: 'Server deck' }] }) }),
    parseJsonSafe: JSON.parse, normalizeDeckRecord: (deck) => deck,
    invalidateOpeningHandOdds() {}, renderDeckOptions() {},
  });
  for (const name of ['renderStorageWarning', 'reportStorageFailure', 'loadDeckCatalog', 'updateDeckCatalog', 'refreshDeckCatalog']) {
    vm.runInContext(definition(name), context);
  }
  await context.refreshDeckCatalog();
  assert.equal(context.state.deckCatalog[0].name, 'Server deck');
  assert.match(context.storageWarningEl.textContent, /browser decks could not be read/i);
});

test('ability dialog offers hand only for Discover and decline only for Cascade', async () => {
  const dialog = {
    addEventListener(name, callback) { this.close = callback; },
    showModal() {},
    returnValue: '',
  };
  const context = vm.createContext({
    abilityDialog: dialog, abilityTitle: {}, abilityDescription: {}, abilityHint: {},
    abilityRevealed: { replaceChildren() {}, appendChild() {} },
    abilityCast: {}, abilityHand: {}, abilityBottom: {},
    document: { createElement: () => ({}) },
  });
  vm.runInContext(definition('chooseLibraryAbilityResult'), context);
  const plan = { hit: card('Hit'), revealed: [] };
  const discover = context.chooseLibraryAbilityResult('Discover', 3, plan);
  assert.equal(context.abilityHand.hidden, false);
  assert.equal(context.abilityBottom.hidden, true);
  dialog.returnValue = 'hand';
  dialog.close();
  assert.equal(await discover, 'hand');
  const cascade = context.chooseLibraryAbilityResult('Cascade', 3, plan);
  assert.equal(context.abilityHand.hidden, true);
  assert.equal(context.abilityBottom.hidden, false);
  dialog.returnValue = 'bottom';
  dialog.close();
  assert.equal(await cascade, 'bottom');
});

test('Discover includes equal mana value, puts the selected card in hand, and keeps unrelated exile', async () => {
  const cards = ['Keep', 'Hit', 'Land', 'Expensive'].map(card);
  const { context, logs } = harness(cards, [
    data('Keep', 2, 'Creature'), data('Hit', 3, 'Sorcery'),
    data('Land', 0, 'Basic Land'), data('Expensive', 5, 'Creature'),
  ], 'hand');
  context.state.zones.exile.push({ name: 'Already exiled' });
  await context.resolveLibraryAbility('Discover');
  assert.deepEqual(context.state.zones.hand.map((c) => c.name), ['Hit']);
  assert.deepEqual(context.state.zones.library.map((c) => c.name), ['Land', 'Expensive', 'Keep']);
  assert.deepEqual(context.state.zones.exile.map((c) => c.name), ['Already exiled']);
  assert.equal(context.state.libraryPreviewCount, 0);
  assert.equal(logs[0].action, 'Discover');
});

test('Cascade skips equal values and uses front face type and card mana value', async () => {
  const { context } = harness(['Keep', 'Hit', 'Equal', 'MDFC'].map(card), [
    data('Keep', 1, 'Sorcery'), data('Hit', 2, 'Instant'),
    data('Equal', 3, 'Sorcery'),
    data('MDFC', 0, 'Land // Creature', [{ name: 'MDFC', typeLine: 'Land' }, { name: 'Back', typeLine: 'Creature' }]),
  ]);
  await context.resolveLibraryAbility('Cascade');
  assert.deepEqual(context.state.zones.battlefield.map((c) => c.name), ['Hit']);
  assert.equal(context.state.zones.battlefield[0].zone, 'battlefield');
  assert.equal(context.state.zones.battlefield[0].x, 123);
  assert.equal(context.state.zones.battlefield[0].y, 456);
  assert.deepEqual(context.state.zones.library.map((c) => c.name), ['Equal', 'MDFC', 'Keep']);
  assert.equal(context.state.selectedCardId, 'Hit');
  assert.equal(context.state.zones.hand.length, 0);
});

test('Discover play moves the found spell to the battlefield and returns the other cards', async () => {
  const { context, logs } = harness(['Keep', 'Hit', 'Top'].map(card), [
    data('Keep', 1, 'Creature'), data('Hit', 3, 'Sorcery'), data('Top', 0, 'Land'),
  ]);
  context.state.zones.exile.push({ name: 'Already exiled' });
  await context.resolveLibraryAbility('Discover');
  assert.deepEqual(context.state.zones.battlefield.map((c) => c.name), ['Hit']);
  assert.deepEqual(context.state.zones.library.map((c) => c.name), ['Top', 'Keep']);
  assert.deepEqual(context.state.zones.exile.map((c) => c.name), ['Already exiled']);
  assert.match(logs[0].message, /put on the battlefield/);
});

test('declining Cascade stops at the qualifying card and never puts it into hand', async () => {
  const cards = ['Keep', 'Hit', 'Equal', 'Land'].map(card);
  const dataSet = [
    data('Keep', 1, 'Creature'), data('Hit', 2, 'Instant'),
    data('Equal', 3, 'Creature'), data('Land', 0, 'Land'),
  ];
  const declined = harness(cards, dataSet, 'bottom');
  await declined.context.resolveLibraryAbility('Cascade');
  assert.deepEqual(declined.context.state.zones.library.map((c) => c.name), ['Hit', 'Equal', 'Land', 'Keep']);
  assert.equal(declined.context.state.zones.hand.length, 0);
  assert.equal(declined.context.state.zones.battlefield.length, 0);

  const invalid = harness(['Keep', 'Hit', 'Equal', 'Land'].map(card), dataSet, 'hand');
  await invalid.context.resolveLibraryAbility('Cascade');
  assert.match(invalid.status.at(-1), /invalid Cascade choice/i);
  assert.deepEqual(invalid.context.state.zones.library.map((c) => c.name), ['Keep', 'Hit', 'Equal', 'Land']);
  assert.equal(invalid.context.state.zones.hand.length, 0);
});

test('Cascade declining and a no-hit library return all revealed cards, cancel leaves them untouched', async () => {
  for (const [mode, choice, values, expected] of [
    ['Cascade', 'bottom', [1, 0], ['Hit', 'Top']],
    ['Cascade', 'bottom', [3, 0], ['Hit', 'Top']],
    ['Discover', 'cancel', [3, 0], ['Hit', 'Top']],
  ]) {
    const { context, logs } = harness(['Hit', 'Top'].map(card), [
      data('Hit', values[0], 'Instant'), data('Top', values[1], 'Land'),
    ], choice);
    await context.resolveLibraryAbility(mode);
    assert.deepEqual(context.state.zones.library.map((c) => c.name), expected);
    assert.equal(context.state.zones.exile.length, 0);
    assert.equal(logs.length, choice === 'cancel' ? 0 : 1);
  }
});

test('missing data, invalid input, and a changed library never apply a partial ability', async () => {
  const missing = harness(['Missing', 'Land'].map(card), [data('Land', 0, 'Land')]);
  await missing.context.resolveLibraryAbility('Discover');
  assert.match(missing.status.at(-1), /missing.*Missing/i);
  assert.deepEqual(missing.context.state.zones.library.map((c) => c.name), ['Missing', 'Land']);
  assert.equal(missing.logs.length, 0);

  const invalid = harness([card('Hit')], [data('Hit', 1, 'Creature')]);
  invalid.context.abilityValueInput.value = '';
  await invalid.context.resolveLibraryAbility('Discover');
  assert.match(invalid.status.at(-1), /whole number/);
  assert.equal(invalid.logs.length, 0);

  const changed = harness([card('Hit')], [data('Hit', 1, 'Creature')]);
  changed.context.chooseLibraryAbilityResult = async () => {
    changed.context.state.zones.library.push(card('New'));
    return 'cast';
  };
  await changed.context.resolveLibraryAbility('Discover');
  assert.match(changed.status.at(-1), /library changed/i);
  assert.equal(changed.logs.length, 0);
  assert.equal(changed.context.state.zones.exile.length, 0);

  const replaced = harness([card('Hit')], [data('Hit', 1, 'Creature')]);
  replaced.context.chooseLibraryAbilityResult = async () => {
    replaced.context.state.zones.library = [card('Hit')];
    return 'cast';
  };
  await replaced.context.resolveLibraryAbility('Discover');
  assert.match(replaced.status.at(-1), /library changed/i);
  assert.equal(replaced.logs.length, 0);
});

test('failed card lookup is reported and unknown cards below a hit do not block resolution', async () => {
  const failed = harness([card('Hit')], []);
  failed.context.fetch = async () => { throw new TypeError('offline'); };
  await failed.context.resolveLibraryAbility('Cascade');
  assert.match(failed.status.at(-1), /unable to reach the card service/i);
  assert.equal(failed.logs.length, 0);
  assert.equal(failed.context.discoverButton.disabled, false);

  const below = harness(['Unknown', 'Hit'].map(card), [data('Hit', 0, 'Sorcery')]);
  await below.context.resolveLibraryAbility('Discover');
  assert.deepEqual(below.context.state.zones.battlefield.map((c) => c.name), ['Hit']);
  assert.deepEqual(below.context.state.zones.library.map((c) => c.name), ['Unknown']);
});

test('cards without artwork render a named placeholder instead of an empty image request', () => {
  class Element {
    constructor(tag) { this.tag = tag; this.children = []; this.dataset = {}; this.style = {}; }
    appendChild(child) { this.children.push(child); }
    addEventListener() {}
  }
  const context = vm.createContext({
    document: { createElement: (tag) => new Element(tag) },
    state: { selectedCardId: '' },
    summarizeCounters: () => '', summarizeCardDetails: () => '',
    escapeHtml: (text) => text, cardImageUrl: (url) => url,
  });
  vm.runInContext(definition('createCardElement'), context);
  const element = context.createCardElement({ instanceId: 'example', name: 'No artwork', cardFaces: [], counters: {} }, 'hand');
  assert.equal(element.children[0].className, 'playtest-card-placeholder');
  assert.equal(element.children[0].textContent, 'No artwork');
  assert.equal(element.children.some((child) => child.tag === 'img'), false);
  const withArt = context.createCardElement({ instanceId: 'image', name: 'Artwork', cardFaces: [], imageUri: 'example', counters: {} }, 'hand');
  assert.equal(withArt.children[0].tag, 'img');
  assert.equal(withArt.children[0].src, 'example');
});

test('closing the image preview removes its source instead of requesting an empty URL', () => {
  const image = { src: 'example', removeAttribute(name) { if (name === 'src') delete this.src; } };
  const context = vm.createContext({ imageModal: { hidden: false }, imageModalImage: image });
  vm.runInContext(definition('closeImageModal'), context);
  context.closeImageModal();
  assert.equal(context.imageModal.hidden, true);
  assert.equal('src' in image, false);
});
