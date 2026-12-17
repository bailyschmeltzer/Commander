const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');

const source = fs.readFileSync(`${__dirname}\\app.js`, 'utf8');

function loadPageFunctions(file, names, globals) {
  const content = fs.readFileSync(`${__dirname}\\${file}`, 'utf8');
  const declarations = names.map((name) => {
    const match = content.match(new RegExp(`^([ \\t]*)(?:async )?function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^\\1\\}`, 'm'));
    assert.ok(match, `Missing ${file} function: ${name}`);
    return match[0];
  });
  const context = vm.createContext(globals);
  vm.runInContext(declarations.join('\n'), context);
  return context;
}

test('login reports unexpected responses without exposing response bodies', async () => {
  const events = [];
  let response = new Response('<html>private response</html>', { status: 502, headers: { 'cf-ray': 'abcdef1234567890-CMH' } });
  const context = loadPageFunctions('auth.js', ['authResponseReference', 'invalidAuthResponse', 'request'], {
    fetch: async () => response, window: { CommanderAudit: { failure: (...event) => events.push(event) } },
    SyntaxError, Error,
  });
  await assert.rejects(context.request('/api/auth/session'), /HTTP 502; reference abcdef1234567890-CMH/);
  assert.deepEqual(JSON.parse(JSON.stringify(events[0])), ['network', { reason: 'invalid-response', target: 'authentication', status: 502 }]);
  response = Response.json({ unexpected: true });
  await assert.rejects(context.request('/api/auth/session'), /unexpected response \(HTTP 200\)/);
  assert.equal(events[1][1].status, undefined);
  response = Response.json({ error: 'Login service is unavailable.' }, { status: 503 });
  await assert.rejects(context.request('/api/auth/session'), /HTTP 503/);
  response = Response.json({ user: null });
  assert.equal((await context.request('/api/auth/session')).user, null);
  response = Response.json({ user: null });
  assert.equal((await context.request('/api/auth/logout')).user, null);
  response = Response.json({});
  await assert.rejects(context.request('/api/auth/logout'), /unexpected response \(HTTP 200\)/);
});

test('temporary session check failures keep the existing login and do not reset pages', async () => {
  const calls = [];
  const context = loadPageFunctions('auth.js', ['refreshSession'], {
    busy: false, resolvedUser: { username: 'alex', displayName: 'Alex' }, authAnnounced: true,
    status: {}, TypeError, Error,
    setBusy: (value) => calls.push(['busy', value]),
    showUser: (user) => calls.push(['show', user]),
    announce: (user) => calls.push(['announce', user]),
    request: async () => { throw new TypeError('network failure'); },
  });
  await context.refreshSession();
  assert.match(context.status.textContent, /unable to verify.*cannot reach/i);
  assert.deepEqual(calls, [['busy', true], ['busy', false]]);
  context.request = async () => ({ user: null });
  await context.refreshSession();
  assert.deepEqual(calls.slice(-3), [['show', null], ['announce', null], ['busy', false]]);
  calls.length = 0;
  context.authAnnounced = false;
  context.resolvedUser = null;
  context.announce = (user) => { calls.push(['announce', user]); context.authAnnounced = true; };
  context.request = async () => { throw new TypeError('network failure'); };
  await context.refreshSession();
  await context.refreshSession();
  assert.equal(calls.filter(([kind]) => kind === 'announce').length, 1);
});

test('live game uses tab storage on quota failure and preserves earlier recovery data', () => {
  const local = new Map([['recovery', 'previous']]);
  const session = new Map();
  const failures = [];
  let sessionQuota = false;
  const context = loadPageFunctions('livegame.js', ['reportLiveRecoveryFailure', 'clearLiveRecovery', 'saveLiveRecovery'], {
    liveRecoveryBackend: 'local', liveRecoveryKey: 'recovery', liveRecoverySnapshot: null, liveBlocked: false,
    liveSnapshot: () => ({ revision: 'v1', game: { life: 19 }, undo: [] }),
    localStorage: {
      setItem() { throw Object.assign(new Error('private data'), { name: 'QuotaExceededError' }); },
      removeItem: (key) => local.delete(key),
    },
    sessionStorage: {
      setItem(key, value) { if (sessionQuota) throw Object.assign(new Error('private data'), { name: 'QuotaExceededError' }); session.set(key, value); },
      removeItem: (key) => session.delete(key),
    },
    window: { CommanderAudit: { failure: (...event) => failures.push(event) } },
    setLiveStorageStatus: (...args) => { context.notice = args; }, updateLiveAvailability() {},
  });
  assert.equal(context.saveLiveRecovery(), true);
  assert.equal(context.liveRecoveryBackend, 'session');
  assert.equal(local.get('recovery'), 'previous');
  assert.equal(JSON.parse(session.get('recovery')).game.life, 19);
  context.clearLiveRecovery();
  assert.equal(local.has('recovery'), false);
  assert.equal(session.has('recovery'), false);
  session.set('recovery', 'newest');
  context.localStorage.removeItem = () => { throw new Error('blocked'); };
  assert.throws(() => context.clearLiveRecovery(), /blocked/);
  assert.equal(session.get('recovery'), 'newest');
  context.liveRecoveryBackend = 'local';
  sessionQuota = true;
  assert.equal(context.saveLiveRecovery(), false);
  assert.equal(context.liveBlocked, true);
  assert.match(context.notice[0], /download.*recovery/i);
  assert.equal(context.liveRecoverySnapshot.game.life, 19);
  assert.doesNotMatch(JSON.stringify(failures), /private data/);
});

test('live game restores the newer tab recovery before an older local copy', async () => {
  const key = 'commanderLiveRecovery:alex:tab';
  const sessionRecovery = JSON.stringify({ revision: 'v1', game: { life: 19 }, undo: [] });
  const localRecovery = JSON.stringify({ revision: 'v1', game: { life: 20 }, undo: [] });
  let flushed = false;
  const context = loadPageFunctions('livegame.js', ['loadLiveSession'], {
    liveSession: 0, liveSaveTimer: null, liveReady: false, liveBlocked: false, liveDirty: false,
    liveUser: null, liveRecoverySnapshot: null, liveRecoveryConflict: false, liveRecoveryBackend: 'local',
    liveSavePromise: null, liveRecoveryKey: '', activeGameState: null, activeGameUndoState: [],
    liveImportLegacy: {}, liveFindRecovery: {}, knownPlayers: [], knownCommanders: [],
    clearTimeout() {}, refreshLiveTrackerUi() {}, updateLiveAvailability() {}, setLiveStorageStatus() {},
    liveRequest: async (path) => path === '/api/live-game'
      ? { revision: 'v1', game: { life: 40 }, undo: [] } : { players: [], commanders: [] },
    normalizeActiveGameStateData: (value) => value, loadLocalState: () => ({}), getOtherLiveRecoveryKeys: () => [],
    sessionStorage: { getItem: (name) => name === 'commanderLiveTabId' ? 'tab' : name === key ? sessionRecovery : null },
    localStorage: { getItem: (name) => name === key ? localRecovery : null },
    flushLiveSave: async () => { flushed = true; return true; },
  });
  await context.loadLiveSession({ username: 'alex' });
  assert.equal(context.liveRecoveryBackend, 'session');
  assert.equal(context.activeGameState.life, 19);
  assert.equal(context.liveDirty, true);
  assert.equal(flushed, true);
});

test('live game saves with tab recovery and keeps it when the server is unavailable', async () => {
  const session = new Map();
  let serverAvailable = true;
  const context = loadPageFunctions('livegame.js', [
    'reportLiveRecoveryFailure', 'clearLiveRecovery', 'setLiveSavedStatus', 'saveLiveRecovery', 'flushLiveSave',
  ], {
    liveRecoveryBackend: 'local', liveRecoveryKey: 'recovery', liveRecoverySnapshot: null, liveBlocked: false,
    liveReady: true, liveDirty: true, liveSavePromise: null, liveSession: 1, liveRevision: 'v1',
    liveSaveTimer: null, liveRecoveryConflict: false, liveRefreshPending: false,
    liveSnapshot: () => ({ revision: 'v1', game: { life: 19 }, undo: [] }), clearTimeout() {},
    localStorage: {
      setItem() { throw Object.assign(new Error('quota'), { name: 'QuotaExceededError' }); },
      removeItem() {},
    },
    sessionStorage: { setItem: (key, value) => session.set(key, value), removeItem: (key) => session.delete(key) },
    window: {}, updateLiveAvailability() {},
    setLiveStorageStatus: (...args) => { context.notice = args; },
    liveRequest: async () => { if (!serverAvailable) throw new TypeError('offline'); return { revision: 'v2' }; },
  });
  assert.equal(context.saveLiveRecovery(), true);
  assert.equal(await context.flushLiveSave(), true);
  assert.equal(context.liveRevision, 'v2');
  assert.equal(session.has('recovery'), false);
  assert.match(context.notice[0], /saved.*limited to this tab/i);
  serverAvailable = false;
  context.liveDirty = true;
  assert.equal(context.saveLiveRecovery(), true);
  assert.equal(await context.flushLiveSave(), false);
  assert.equal(context.liveDirty, true);
  assert.equal(context.liveBlocked, true);
  assert.equal(JSON.parse(session.get('recovery')).game.life, 19);
  assert.match(context.notice[0], /recovery copy.*this tab/i);
});

function liveRefreshContext(overrides = {}) {
  const statuses = [];
  let renders = 0;
  const context = loadPageFunctions('livegame.js', ['canRefreshLiveGame', 'refreshLiveGame'], {
    liveReady: true, liveUser: { username: 'alex' }, liveBlocked: false, liveDirty: false,
    liveSavePromise: null, liveGameCompletionInFlight: false, liveSetupInFlight: false,
    liveAuthMismatch: false, liveSourcePromptResolver: null, liveModalResolver: null,
    liveHoldTimerId: null, liveHoldIntervalId: null, liveRefreshRequest: 0, liveRefreshFailed: false, liveRefreshPending: true,
    liveSession: 1, liveRevision: 'v1', activeGameState: { life: 40 }, activeGameUndoState: [],
    liveRecoveryBackend: 'local', liveImportLegacy: {},
    document: { visibilityState: 'visible' }, acquireWakeLock() {}, releaseWakeLock() {}, Error,
    normalizeActiveGameStateData: (value) => value, loadLocalState: () => ({}),
    localStorage: { getItem: () => null }, refreshLiveTrackerUi: () => { renders += 1; },
    setLiveStorageStatus: (...args) => statuses.push(args),
    setLiveSavedStatus: () => statuses.push(['saved']),
    ...overrides,
  });
  return { context, statuses, get renders() { return renders; } };
}

test('live game refresh applies newer server state when the tracker is idle', async () => {
  const result = liveRefreshContext({
    liveRequest: async () => ({ revision: 'v2', game: { life: 17 }, undo: [] }),
  });
  await result.context.refreshLiveGame();
  assert.equal(result.renders, 1);
  assert.equal(result.context.liveRevision, 'v2');
  assert.equal(result.context.activeGameState.life, 17);
  assert.match(result.statuses.at(-1)[0], /updated from server/i);
});

test('live game refresh does not overwrite actions or pending recovery', async () => {
  let resolve;
  const result = liveRefreshContext({
    liveRequest: () => new Promise((done) => { resolve = done; }),
  });
  const pending = result.context.refreshLiveGame();
  result.context.liveDirty = true;
  result.context.activeGameState = { life: 39 };
  resolve({ revision: 'v2', game: { life: 17 }, undo: [] });
  await pending;
  assert.equal(result.context.activeGameState.life, 39);
  assert.equal(result.context.liveRevision, 'v1');
  assert.equal(result.renders, 0);

  result.context.liveDirty = false;
  result.context.liveModalResolver = () => {};
  resolve = null;
  await result.context.refreshLiveGame();
  assert.equal(resolve, null);
});

test('live game refresh leaves an action alone if a prompt opens during the request', async () => {
  let resolve;
  const result = liveRefreshContext({ liveRequest: () => new Promise((done) => { resolve = done; }) });
  const pending = result.context.refreshLiveGame();
  result.context.liveSourcePromptResolver = () => {};
  resolve({ revision: 'v2', game: { life: 17 }, undo: [] });
  await pending;
  assert.equal(result.context.activeGameState.life, 40);
  assert.equal(result.context.liveRevision, 'v1');
  assert.equal(result.renders, 0);
});

test('a live game refresh deferred by a save resumes after the save completes', async () => {
  let refreshed = 0;
  const context = loadPageFunctions('livegame.js', ['flushLiveSave'], {
    liveReady: true, liveDirty: true, liveBlocked: false, liveSavePromise: null,
    liveSession: 1, liveSaveTimer: null, liveRevision: 'v1', liveRefreshPending: true,
    liveSnapshot: () => ({ revision: 'v1', game: { life: 19 }, undo: [] }),
    liveRequest: async () => ({ revision: 'v2' }), clearTimeout() {}, clearLiveRecovery() {},
    setLiveSavedStatus() {}, refreshLiveGame: () => { refreshed += 1; },
  });
  assert.equal(await context.flushLiveSave(), true);
  assert.equal(refreshed, 1);
});

test('live game refresh can show a completed game without losing legacy import availability', async () => {
  let released = 0;
  let acquired = 0;
  const result = liveRefreshContext({
    liveRequest: async () => ({ revision: 'v2', game: null, undo: [] }),
    loadLocalState: () => ({ activeGame: { id: 'legacy' } }),
    releaseWakeLock: () => { released += 1; }, acquireWakeLock: () => { acquired += 1; },
  });
  await result.context.refreshLiveGame();
  assert.equal(result.context.activeGameState, null);
  assert.equal(result.context.liveImportLegacy.hidden, false);
  assert.equal(released, 1);
  result.context.liveRefreshPending = true;
  result.context.liveRequest = async () => ({ revision: 'v3', game: { life: 30 }, undo: [] });
  await result.context.refreshLiveGame();
  assert.equal(result.context.activeGameState.life, 30);
  assert.equal(acquired, 1);
  const view = loadPageFunctions('livegame.js', ['renderLiveGameStatus'], {
    liveActiveCard: {}, activeGameState: null, liveGameStatus: {}, liveUndoButton: {}, liveTurnTracker: { hidden: false },
    updateLiveTableModeClass() {}, renderLivePlayerGrid() {}, renderLiveEventLog() {},
  });
  view.renderLiveGameStatus();
  assert.equal(view.liveTurnTracker.hidden, true);
});

test('live game refresh ignores older responses and reports failures', async () => {
  const requests = [];
  const result = liveRefreshContext({
    liveRequest: () => new Promise((resolve, reject) => requests.push({ resolve, reject })),
  });
  const older = result.context.refreshLiveGame();
  const newer = result.context.refreshLiveGame();
  requests[1].resolve({ revision: 'v2', game: { life: 17 }, undo: [] });
  await newer;
  requests[0].resolve({ revision: 'v3', game: { life: 10 }, undo: [] });
  await older;
  assert.equal(result.context.activeGameState.life, 17);
  assert.equal(result.context.liveRevision, 'v2');
  result.context.liveRefreshPending = true;
  const failed = result.context.refreshLiveGame();
  requests[2].reject(new Error('offline'));
  await failed;
  assert.equal(result.context.activeGameState.life, 17);
  assert.match(result.statuses.at(-1)[0], /unable to refresh.*offline/i);
  result.context.liveRefreshPending = true;
  const retried = result.context.refreshLiveGame();
  requests[3].resolve({ revision: 'v2', game: { life: 17 }, undo: [] });
  await retried;
  assert.equal(result.context.liveRefreshFailed, false);
  assert.deepEqual(result.statuses.at(-1), ['saved']);
});

test('live game refresh preserves the displayed game for an invalid response', async () => {
  const result = liveRefreshContext({ liveRequest: async () => ({ revision: 'v2', game: {}, undo: null }) });
  await result.context.refreshLiveGame();
  assert.equal(result.context.activeGameState.life, 40);
  assert.equal(result.context.liveRevision, 'v1');
  assert.match(result.statuses.at(-1)[0], /invalid live game/i);
});

test('live game retains pending changes across authentication events', () => {
  const calls = [];
  const context = loadPageFunctions('livegame.js', ['handleLiveAuthentication'], {
    liveUser: { username: 'alex' }, liveReady: true, liveDirty: true, liveBlocked: true,
    liveSavePromise: null, liveGameCompletionInFlight: false, liveRecoveryConflict: false,
    liveAuthMismatch: false, liveRecoverySnapshot: null, liveSession: 1, liveUseServer: {},
    liveSnapshot: () => ({ game: { life: 19 } }),
    setLiveStorageStatus: (...args) => calls.push(args), updateLiveAvailability() {},
    refreshLiveGame() {},
    loadLiveSession: (user) => calls.push(['load', user]),
  });
  context.handleLiveAuthentication({ detail: { user: { username: 'alex' } } });
  assert.deepEqual(calls, []);
  context.handleLiveAuthentication({ detail: { user: null } });
  assert.equal(context.liveAuthMismatch, true);
  assert.equal(context.liveRecoverySnapshot.game.life, 19);
  assert.match(calls[0][0], /download.*recovery/i);
  context.handleLiveAuthentication({ detail: { user: { username: 'other' } } });
  assert.equal(calls.length, 1);
  context.handleLiveAuthentication({ detail: { user: { username: 'alex' } } });
  assert.equal(context.liveAuthMismatch, false);
  assert.match(calls[1][0], /retry saving/i);
  assert.equal(context.liveDirty, true);
});

test('same-account authentication refreshes the current live game', () => {
  let refreshed = 0;
  const context = loadPageFunctions('livegame.js', ['handleLiveAuthentication'], {
    liveUser: { username: 'alex' }, liveReady: true, liveAuthMismatch: false,
    refreshLiveGame: () => { refreshed += 1; },
  });
  context.handleLiveAuthentication({ detail: { user: { username: 'alex' } } });
  assert.equal(refreshed, 1);
});

test('authentication changes preserve an existing conflicting recovery copy', () => {
  const context = loadPageFunctions('livegame.js', ['handleLiveAuthentication'], {
    liveUser: { username: 'alex' }, liveReady: true, liveDirty: false, liveBlocked: true,
    liveSavePromise: null, liveGameCompletionInFlight: false, liveRecoveryConflict: true,
    liveAuthMismatch: false, liveRecoverySnapshot: { game: { life: 19 } }, liveSession: 1, liveUseServer: {},
    liveSnapshot: () => ({ game: { life: 40 } }),
    setLiveStorageStatus() {}, updateLiveAvailability() {}, loadLiveSession() {},
  });
  context.handleLiveAuthentication({ detail: { user: null } });
  context.handleLiveAuthentication({ detail: { user: null } });
  assert.equal(context.liveRecoverySnapshot.game.life, 19);
});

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

test('player stats applies mobile labels after loading rows', async () => {
  const table = { innerHTML: '' };
  const listeners = {};
  let labeled = 0;
  const context = vm.createContext({
    URLSearchParams,
    document: { getElementById: () => table },
    window: { addEventListener: (name, listener) => { listeners[name] = listener; } },
    fetch: async () => ({ ok: true, json: async () => ({ players: [{
      player: 'Alex', games: 1, wins: 1, draws: 0, winRate: 100, firstBloods: 0,
      favoriteCommander: '', nemesis: '', victim: '', kills: 0, killsPerGame: 0, avgWinTurn: 0,
    }] }) }),
    getTableSort: () => ({ column: 'games', descending: true }),
    compareTextValues: (a, b) => String(a).localeCompare(String(b)),
    compareNumberValues: (a, b) => a - b,
    finalizeSortResult: (value) => value,
    buildCommanderDeckLink: () => '—',
    loadCommanderDeckKeys: async () => {},
    updateSortableTableIndicators() {},
    applyResponsiveTableLabels() { labeled += 1; },
  });
  vm.runInContext(fs.readFileSync(`${__dirname}\\player.js`, 'utf8'), context);
  listeners['commander:auth']({ detail: { user: { username: 'alex' } } });
  await new Promise((resolve) => setImmediate(resolve));
  assert.match(table.innerHTML, /Alex/);
  assert.equal(labeled, 1);
});

test('head-to-head displays recorded kills in both directions', async () => {
  const rankings = fs.readFileSync(`${__dirname}\\rankings.js`, 'utf8');
  const definition = rankings.match(/^  async function compareHeadToHead\(\) \{[\s\S]*?^  \}/m);
  assert.ok(definition);
  const context = vm.createContext({
    URLSearchParams, comparisonRequestId: 0,
    comparisonFirst: { value: 'Alex' }, comparisonSecond: { value: 'Blair' },
    comparisonType: { value: 'player' }, comparisonResult: {},
    fetch: async () => ({ ok: true, json: async () => ({
      games: 4, firstWins: 2, secondWins: 1, otherWins: 1, draws: 0, firstKills: 3, secondKills: 1,
    }) }),
  });
  vm.runInContext(definition[0], context);
  await context.compareHeadToHead();
  assert.match(context.comparisonResult.textContent, /Recorded kills: Alex → Blair: 3; Blair → Alex: 1/);
  assert.match(context.comparisonResult.textContent, /Alex won 2 \(50\.0%\)/);
});

test('conflicting game edits keep the form and submit the loaded revision', async () => {
  const listeners = {};
  const submit = { disabled: false, textContent: '' };
  const form = {
    querySelector: () => submit, reset() {},
    addEventListener: (name, listener) => { listeners[name] = listener; },
  };
  const inputs = Object.fromEntries(['game-date', 'game-notes', 'game-first-blood-player', 'game-first-blood-turn', 'game-winning-turn']
    .map((id) => [id, { value: '' }]));
  const status = { textContent: '', className: '' };
  const table = {
    children: [], set innerHTML(value) { this.children = []; },
    appendChild(row) { this.children.push(row); },
    querySelectorAll: () => table.children,
  };
  let submitted;
  const revision = 'a'.repeat(64);
  const context = vm.createContext({
    URLSearchParams,
    document: {
      getElementById: (id) => ({ 'game-form': form, 'game-status': status, 'player-table-body': table, ...inputs }[id] || null),
      createElement: () => ({
        innerHTML: '',
        querySelector: (selector) => ({ value: { '[name="player"]': 'Alex', '[name="commander"]': 'Atraxa',
          '[name="place"]': '1', '[name="kills"]': '0', '[name="turnKilled"]': '', '[name="killed"]': '' }[selector] || '' }),
      }),
    },
    window: {
      location: { search: '?editId=one', pathname: '/' }, history: { replaceState() {} },
      addEventListener: (name, listener) => { listeners[name] = listener; },
    },
    fetch: async (url, options) => {
      if (url === '/api/games/options') return { ok: true, json: async () => ({}) };
      if (url.startsWith('/api/games/detail')) return { ok: true, json: async () => ({
        date: '2026-01-01', notes: 'Original', editRevision: revision, playerRows: [{ player: 'Alex' }],
      }) };
      submitted = JSON.parse(options.body);
      return { ok: false, status: 409, json: async () => ({ error: 'This game changed in another session. Reload before saving.' }) };
    },
  });
  vm.runInContext(fs.readFileSync(`${__dirname}\\index.js`, 'utf8'), context);
  listeners['commander:auth']({ detail: { user: { username: 'alex' } } });
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(submit.disabled, false);
  inputs['game-notes'].value = 'Unsaved changes';
  await listeners.submit({ preventDefault() {} });
  assert.equal(submitted.editRevision, revision);
  assert.equal(submitted.notes, 'Unsaved changes');
  assert.equal(inputs['game-notes'].value, 'Unsaved changes');
  assert.match(status.textContent, /changed in another session/);
});

test('deck validation uses the ban list rather than missing legality metadata', () => {
  const context = vm.createContext({
    window: { CommanderDeckRules: { isUnlimitedCopiesCard: () => false } },
    getIdentityKey: (name) => String(name || '').toLowerCase(),
  });
  vm.runInContext(fs.readFileSync(`${__dirname}\\shared-decks.js`, 'utf8'), context);
  const deck = {
    commander: { name: 'Commander', colorIdentity: ['B'], isCommanderLegal: true }, secondCommander: null,
    cards: Array(99).fill({ name: 'Swamp', colorIdentity: [], isCommanderLegal: true }),
  };
  assert.equal(context.getDeckValidationSummary(deck).isValid, true);
  deck.cards[0] = { name: 'Banned', isBanned: true, colorIdentity: [] };
  assert.equal(context.getDeckValidationSummary(deck).isValid, false);
  deck.cards[0] = { name: 'Sol Ring', isCommanderLegal: false };
  assert.equal(context.getDeckValidationSummary(deck).isValid, true);
  deck.cards[0] = { name: 'Sol Ring' };
  assert.equal(context.getDeckValidationSummary(deck).isValid, true);
  assert.equal(context.getDeckValidationSummary(deck, (card) => card.name === 'Sol Ring').isValid, false);
  deck.cards[0] = { name: 'Sol Ring', isBanned: true };
  assert.equal(context.getDeckValidationSummary(deck, () => false).isValid, true);
  assert.equal(context.normalizeDeckCardEntry({ id: 'old', name: 'Old card' }).isCommanderLegal, null);
  deck.cards[0] = { name: 'Crypt Ghast', colorIdentity: ['B'], isCommanderLegal: true,
    oracleText: 'Extort (Whenever you cast a spell (including a copy), you may pay {W/B}.) Add {B}.' };
  assert.equal(context.getDeckValidationSummary(deck).isValid, true);
  deck.cards[0] = { name: 'Blue face', isCommanderLegal: true, cardFaces: [{ oracleText: 'Pay {U}.' }] };
  assert.equal(context.getDeckValidationSummary(deck).colorViolations.length, 1);
});

test('deck builder retains optional ratings and identifies invalid input', () => {
  const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
  const declarations = ['getInvalidDeckBuilderRating', 'applyDeckBuilderDraftMeta'].map((name) => {
    const match = builder.match(new RegExp(`^  function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^  \\}`, 'm'));
    assert.ok(match);
    return match[0];
  });
  const efficiency = { value: '4.82', validity: { valid: true } };
  const bracket = { value: '4', validity: { valid: true } };
  const score = { value: '0', validity: { valid: true } };
  const context = vm.createContext({
    deckBuilderPage: true, deckBuilderNameInput: { value: 'Deck' }, deckBuilderPowerInput: null,
    deckBuilderInRotationInput: null, normalizeDeckPowerLevel: () => null,
    deckBuilderRatingInputs: [
      { input: efficiency, key: 'efficiency', min: 0, max: 10, integer: false, label: 'Efficiency invalid' },
      { input: bracket, key: 'bracket', min: 1, max: 5, integer: true, label: 'Bracket invalid' },
      { input: score, key: 'score', min: 0, max: 1000, integer: true, label: 'Score invalid' },
    ],
  });
  vm.runInContext(fs.readFileSync(`${__dirname}\\shared-decks.js`, 'utf8'), context);
  vm.runInContext(declarations.join('\n'), context);
  const deck = { efficiency: 8, bracket: 2, score: 100 };
  let draft = context.applyDeckBuilderDraftMeta(deck);
  assert.deepEqual([draft.efficiency, draft.bracket, draft.score], [4.82, 4, 0]);
  score.value = '1001';
  score.validity.valid = false;
  assert.equal(context.getInvalidDeckBuilderRating().label, 'Score invalid');
  draft = context.applyDeckBuilderDraftMeta(deck);
  assert.equal(draft.score, 100);
  score.value = '';
  score.validity.valid = true;
  bracket.value = '';
  draft = context.applyDeckBuilderDraftMeta(deck);
  assert.deepEqual([draft.bracket, draft.score], [null, null]);
});

test('invalid ratings do not erase other pending deck details during a render', () => {
  const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
  const render = builder.match(/^  function renderDeckBuilderPage\(\) \{[\s\S]*?^  \}/m);
  assert.ok(render);
  const score = { value: '1001' };
  const name = { value: 'Draft name' };
  const power = { value: '7.5' };
  const rotation = { checked: false };
  let invalid = { input: score, label: 'Score invalid' };
  let status = '';
  const noop = () => {};
  const context = vm.createContext({
    deckBuilderPage: true, deckBuilderCommanderPrefill: '', deckBuilderTitle: null,
    ensureActiveDeckBuilderRecord: () => ({ name: 'Old name', powerLevel: 3, inRotation: true, score: 100 }),
    deckBuilderNameInput: name, deckBuilderPowerInput: power, deckBuilderInRotationInput: rotation,
    deckBuilderRatingInputs: [{ input: score, key: 'score' }], deckBuilderSaveTimer: null,
    document: { activeElement: score }, getInvalidDeckBuilderRating: () => invalid,
    applyDeckBuilderAccessState: noop, canCurrentUserEditDeck: () => true,
    setDeckBuilderSaveStatus: (message) => { status = message; },
    renderDeckBuilderValidation: noop, renderDeckBuilderManaCurve: noop, renderDeckBuilderSelection: noop,
    renderDeckBuilderCards: noop, renderDeckBuilderBreakdown: noop, renderDeckBuilderRecommendations: noop,
    renderDeckBuilderSearchResults: noop, renderDeckBuilderTokenSearchResults: noop,
  });
  vm.runInContext(render[0], context);
  context.renderDeckBuilderPage();
  assert.deepEqual([name.value, power.value, rotation.checked, score.value], ['Draft name', '7.5', false, '1001']);
  assert.equal(status, 'Score invalid');
  invalid = null;
  context.document.activeElement = null;
  context.renderDeckBuilderPage();
  assert.deepEqual([name.value, power.value, rotation.checked, score.value], ['Old name', '3', true, '100']);
});

test('deck rating sort orders equally blank values by name', () => {
  const source = fs.readFileSync(`${__dirname}\\decklists.js`, 'utf8');
  const sort = source.match(/^  function sortDecks\([^)]*\) \{[\s\S]*?^  \}/m);
  assert.ok(sort);
  const context = vm.createContext({
    getTableSort: () => ({ column: 'score', descending: false }),
    compareNumberValues: (a, b) => (Number.isFinite(a) ? a : -Infinity) - (Number.isFinite(b) ? b : -Infinity),
    compareTextValues: (a, b) => a.localeCompare(b),
    finalizeSortResult: (value) => value,
  });
  vm.runInContext(sort[0], context);
  const sorted = context.sortDecks([{ name: 'Zulu', score: null }, { name: 'Alpha', score: null }]);
  assert.deepEqual(Array.from(sorted, (deck) => deck.name), ['Alpha', 'Zulu']);
});

test('commander links filter both commanders without defaulting to the current player', async () => {
  const table = { innerHTML: '' };
  const commander = { value: '', addEventListener(name, fn) { this[name] = fn; } };
  const owner = { value: '', innerHTML: '', addEventListener() {} };
  const partnerStatus = { hidden: true, textContent: '' };
  const clear = { addEventListener(name, fn) { this[name] = fn; } };
  const listeners = {};
  const name = 'Partner & Co';
  const context = vm.createContext({
    URLSearchParams, TypeError,
    document: {
      getElementById: (id) => ({
        'deck-library-body': table, 'deck-library-commander-filter': commander,
        'deck-library-player-filter': owner, 'deck-library-partner-status': partnerStatus,
        'deck-library-player-filter-clear': clear,
      }[id] || null),
    },
    window: {
      location: { search: `?commander=${encodeURIComponent(name)}` },
      addEventListener: (name, listener) => { listeners[name] = listener; },
    },
    fetch: async () => ({
      ok: true,
      json: async () => ({ decks: [
        { id: 'one', name: 'Primary match', owner: 'Blair', commander: { name }, inRotation: true, efficiency: 4.82, bracket: 4, score: 0 },
        { id: 'two', name: 'Partner match', owner: 'Casey', commander: { name: 'Other' }, secondCommanderName: name, inRotation: true },
        { id: 'three', name: 'Not a match', owner: 'Alex', commander: { name: `${name} Extra` }, inRotation: true },
        { id: 'four', name: 'Unknown partner', owner: 'Alex', commander: { name: 'Other' }, partnerMetadataMissing: true, inRotation: true },
      ] }),
    }),
    getIdentityKey: (value) => String(value || '').trim().toLowerCase(),
    getTableSort: () => ({ column: 'name', descending: false }),
    compareTextValues: (a, b) => String(a || '').localeCompare(String(b || '')),
    finalizeSortResult: (value) => value,
    buildCommanderTextHtml: (value) => value,
    getDeckBuilderHref: (id) => `deckbuilder.html?deckId=${id}`,
    formatPointsPerGame: () => '0',
    applyResponsiveTableLabels() {},
    updateSortableTableIndicators() {},
  });
  vm.runInContext(fs.readFileSync(`${__dirname}\\decklists.js`, 'utf8'), context);
  listeners['commander:auth']({ detail: { user: { username: 'alex' } } });
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(commander.value, name);
  assert.equal(owner.value, '');
  assert.match(table.innerHTML, /Primary match/);
  assert.match(table.innerHTML, /data-label="Efficiency">4\.82/);
  assert.match(table.innerHTML, /data-label="Bracket">4/);
  assert.match(table.innerHTML, /data-label="Score">0/);
  assert.match(table.innerHTML, /data-label="Efficiency">—/);
  assert.match(table.innerHTML, /Partner match/);
  assert.doesNotMatch(table.innerHTML, /Not a match/);
  assert.equal(partnerStatus.hidden, false);
  commander.value = 'missing';
  commander.input();
  assert.match(table.innerHTML, /No built decks found for that commander/);
  clear.click();
  assert.equal(commander.value, '');
  assert.match(table.innerHTML, /Not a match/);
  assert.equal(partnerStatus.hidden, true);
});

test('commander deck links escape labels and preserve special characters', () => {
  const source = fs.readFileSync(`${__dirname}\\shared-page-ui.js`, 'utf8');
  const declaration = source.match(/^function buildCommanderDeckLink\([^)]*\) \{[\s\S]*?^\}/m);
  assert.ok(declaration);
  const context = vm.createContext({
    URLSearchParams,
    getIdentityKey: (value) => String(value).trim().toLowerCase(),
    escapeHtml: (value) => String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'),
  });
  vm.runInContext(`let commanderDeckKeys = null; ${declaration[0]}`, context);
  const link = context.buildCommanderDeckLink('A & <B>');
  assert.match(link, /href="decklists\.html\?commander=A\+%26\+%3CB%3E"/);
  assert.match(link, />A &amp; &lt;B&gt;<\/a>/);
  assert.equal(context.buildCommanderDeckLink(''), '—');
  vm.runInContext("commanderDeckKeys = new Set(['built'])", context);
  assert.equal(context.buildCommanderDeckLink('No Deck <X>'), 'No Deck &lt;X&gt;');
  assert.match(context.buildCommanderDeckLink('Built'), /<a /);
});

test('history requests all players without filtering on the URL sentinel', () => {
  const history = fs.readFileSync(`${__dirname}\\history.js`, 'utf8');
  const functions = ['buildParams', 'syncQuery'].map((name) => {
    const match = history.match(new RegExp(`^  function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^  \\}`, 'm'));
    assert.ok(match, `Missing function: ${name}`);
    return match[0];
  });
  let url = '';
  const context = vm.createContext({
    URLSearchParams, PAGE_SIZE: 20,
    state: { player: '', sort: 'date', descending: true },
    getCurrentFilters: () => ({ player: '' }),
    window: { location: { pathname: '/history', search: '' }, history: { replaceState: (state, title, next) => { url = next; } } },
  });
  vm.runInContext(functions.join('\n'), context);
  assert.equal(context.buildParams(0).has('player'), false);
  context.syncQuery();
  assert.equal(url, '/history?player=all');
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

test('storage failures show actionable messages and log safe operation details', () => {
  const status = { textContent: '', hidden: true };
  const failures = [];
  const app = loadFunctions(['showStorageError', 'readLocalStorageValue', 'writeLocalStorageValue', 'removeLocalStorageValue'], {
    storageStatus: status,
    storageErrorMessage: '',
    CommanderAudit: { failure: (action, metadata) => failures.push({ action, metadata }) },
    localStorage: {
      setItem() { throw Object.assign(new Error('private value'), { name: 'QuotaExceededError' }); },
      getItem() { throw Object.assign(new Error('private key'), { name: 'SecurityError' }); },
      removeItem() { throw new Error('private key'); },
    },
  });
  assert.equal(app.writeLocalStorageValue('deckBuilderSelectedCardDraft', 'private value'), false);
  assert.match(status.textContent, /storage is full/i);
  assert.equal(status.hidden, false);
  assert.equal(app.readLocalStorageValue('private key'), null);
  assert.match(status.textContent, /storage is blocked/i);
  assert.equal(app.removeLocalStorageValue('private key'), false);
  assert.deepEqual(JSON.parse(JSON.stringify(failures)), [
    { action: 'storage', metadata: { reason: 'storage-quota', operation: 'write', storageItem: 'selected-card', errorType: 'QuotaExceededError', valueLength: 13 } },
    { action: 'storage', metadata: { reason: 'storage-blocked', operation: 'read', storageItem: 'other', errorType: 'SecurityError' } },
    { action: 'storage', metadata: { reason: 'storage-error', operation: 'remove', storageItem: 'other', errorType: 'Unknown' } },
  ]);
  assert.doesNotMatch(JSON.stringify(failures), /private/);
});

test('missing browser storage is reported rather than treated as success', () => {
  const failures = [];
  const app = loadFunctions(['showStorageError', 'readLocalStorageValue', 'removeLocalStorageValue'], {
    storageStatus: { textContent: '', hidden: true }, storageErrorMessage: '',
    CommanderAudit: { failure: (action, metadata) => failures.push(metadata.reason) },
  });
  assert.equal(app.readLocalStorageValue('key'), null);
  assert.equal(app.removeLocalStorageValue('key'), false);
  assert.deepEqual(failures, ['storage-unavailable', 'storage-unavailable']);
});

test('deck builder selection does not write browser storage while rendering', () => {
  const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
  const definition = builder.match(/^  function renderDeckBuilderSelection\(\) \{[\s\S]*?^  \}/m);
  assert.ok(definition);
  const selection = { dataset: { selectedCard: 'old' }, innerHTML: '' };
  const context = vm.createContext({
    deckBuilderSelection: selection, deckBuilderSelectedCard: null,
    ensureActiveDeckBuilderRecord: () => null, normalizeDeckCardEntry: (card) => card,
    persistDeckBuilderSelectedCard: () => { throw new Error('Unexpected storage write'); },
  });
  vm.runInContext(definition[0], context);
  context.renderDeckBuilderSelection();
  assert.match(selection.innerHTML, /Search for a card/);
  assert.equal(selection.dataset.selectedCard, undefined);
});

test('page-exit flushing preserves local decks while server edits are staged separately', () => {
  const state = { decks: [{ id: 'one', name: 'Browser copy' }] };
  const saved = [];
  const cleared = [];
  const app = loadFunctions(['flushQueuedDeckPersist', 'flushStateForPageExit'], {
    localStateHydrated: true, pageExitFlushStamp: 0, appState: state,
    initialAuditState: { decks: [] }, buildPersistedAppStatePayload: (value) => value,
    decksPersistTimer: null, persistLocalState: (value) => saved.push(value),
    saveTrackerLookupCache: () => {}, clearTimeout: (timer) => cleared.push(timer),
  });
  app.flushStateForPageExit({ force: true });
  assert.equal(saved.length, 1);
  assert.equal(saved[0].decks[0].name, 'Browser copy');
  app.initialAuditState = state;
  app.flushStateForPageExit({ force: true });
  assert.equal(saved.length, 1);
  app.decksPersistTimer = 7;
  app.flushStateForPageExit({ force: true });
  assert.equal(saved.length, 2);
  assert.deepEqual(cleared, [7]);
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

test('deck search reuses autocomplete results and respects a Scryfall cooldown', async () => {
  let requests = 0;
  const context = loadPageFunctions('deckbuilder.js', ['deckBuilderRequest', 'fetchDeckSearchResultsList'], {
    deckBuilderSearchCache: new Map(), deckBuilderCardBlockedUntil: 0, Error,
    fetch: async () => {
      requests += 1;
      return requests === 1 ? Response.json({ names: ['Sol Ring'] })
        : Response.json({ error: 'Scryfall rate limit' }, { status: 429 });
    },
  });
  assert.deepEqual(await context.fetchDeckSearchResultsList('Sol'), ['Sol Ring']);
  assert.deepEqual(await context.fetchDeckSearchResultsList('sol'), ['Sol Ring']);
  await assert.rejects(context.fetchDeckSearchResultsList('Forest'), /rate limit/i);
  await assert.rejects(context.fetchDeckSearchResultsList('Island'), /rate-limiting/i);
  assert.equal(requests, 2);
  assert.deepEqual(await context.fetchDeckSearchResultsList('sol'), ['Sol Ring']);
});

test('superseded queued card searches do not contact Scryfall', async () => {
  let release;
  let requests = 0;
  let current = true;
  const context = loadPageFunctions('deckbuilder.js', ['deckBuilderCardRequest'], {
    deckBuilderCardRequestQueue: new Promise((resolve) => { release = resolve; }),
    deckBuilderCardBlockedUntil: 0, deckBuilderLastCardRequest: 0,
    deckBuilderRequest: async () => { requests += 1; }, Error, DOMException, setTimeout,
  });
  const search = context.deckBuilderCardRequest('/api/deck-cards?mode=tokens', undefined, () => current);
  current = false;
  release();
  await assert.rejects(search, { name: 'AbortError' });
  assert.equal(requests, 0);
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

test('card image modal has no empty image request before opening or after closing', () => {
  for (const file of ['deckbuilder.html', 'rulings.html']) {
    const html = fs.readFileSync(`${__dirname}\\${file}`, 'utf8');
    const image = html.match(/<img id="card-image-modal-img"[^>]*>/);
    assert.ok(image);
    assert.doesNotMatch(image[0], /\bsrc=/);
  }
  const source = fs.readFileSync(`${__dirname}\\shared-live-modal.js`, 'utf8');
  const functions = ['openCardImageModal', 'closeCardImageModal'].map((name) => {
    const match = source.match(new RegExp(`^function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^\\}`, 'm'));
    assert.ok(match);
    return match[0];
  });
  const image = { removeAttribute(name) { delete this[name]; } };
  const modal = { hidden: true };
  const context = vm.createContext({ cardImageModal: modal, cardImageModalImg: image });
  vm.runInContext(functions.join('\n'), context);
  context.openCardImageModal('/image.jpg', 'Example');
  assert.equal(image.src, '/image.jpg');
  assert.equal(modal.hidden, false);
  context.closeCardImageModal();
  assert.equal('src' in image, false);
  assert.equal(modal.hidden, true);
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

test('playtest spawns cards within the configured battlefield area', () => {
  const context = loadPlaytestFunctions(['getSpawnCoordinates'], {
    battlefieldDrop: { getBoundingClientRect: () => ({ left: 10, top: 20, width: 800, height: 600 }) },
    spawnArea: { getBoundingClientRect: () => ({ left: 110, top: 170, width: 400, height: 200 }) },
    DEFAULT_CANVAS_WIDTH: 1400, DEFAULT_CANVAS_HEIGHT: 760,
    Math: { random: () => 0.5, max: Math.max },
  });
  const coordinates = context.getSpawnCoordinates();
  assert.equal(coordinates.x, 525);
  assert.equal(coordinates.y, 950 / 3);
});

test('playtest tokens, copies, and emblems remain usable when selected', () => {
  const state = {
    selectedCardId: '', inspectedZone: 'graveyard', commanderTaxByName: {},
    zones: { library: [], hand: [], battlefield: [], graveyard: [], exile: [], command: [] },
  };
  const controls = Object.fromEntries([
    'selectedNameEl', 'viewSelectedButton', 'toggleTapButton', 'toggleFaceButton', 'flipCardButton',
    'createTokenCopyButton', 'tokenCopyNonlegendaryInput', 'counterAddButton', 'counterRemoveButton',
    'sendBackButton', 'sendFrontButton', 'zoneToTopButton', 'zoneToBottomButton',
    'commanderCastButton', 'commanderResetButton', 'commanderTaxEl',
  ].map((name) => [name, {}]));
  let nextId = 0;
  let saved;
  const context = loadPlaytestFunctions([
    'normalizeCardInstance', 'findCardLocation', 'getSelectedCard', 'isCommanderLikeCard',
    'getCommanderTaxKey', 'updateSelectedControls', 'createTokensOnBattlefield',
    'createTokenCopyOfSelectedCard', 'createEmblemOnBattlefield',
  ], {
    state, ...controls,
    zoneNames: ['library', 'hand', 'battlefield', 'graveyard', 'exile', 'command'],
    tokenNameInput: { value: 'Test token' }, tokenCountInput: { value: '1' },
    tokenPowerInput: { value: '2' }, tokenToughnessInput: { value: '2' }, tokenKeywordsInput: { value: '' },
    emblemNameInput: { value: 'Test emblem' }, emblemTextInput: { value: 'Test ability' },
    document: { querySelectorAll: () => [] },
    moveZoneButtons: [], makeId: () => `test-${++nextId}`, getSpawnCoordinates: () => ({ x: 1, y: 1 }),
    commitMutation(callback) {
      callback();
      context.updateSelectedControls();
      saved = JSON.parse(JSON.stringify(state.zones.battlefield));
    },
  });
  context.createTokensOnBattlefield();
  assert.equal(saved[0].name, 'Test token');
  assert.equal(controls.flipCardButton.disabled, true);
  context.createTokenCopyOfSelectedCard();
  state.selectedCardId = state.zones.battlefield[1].instanceId;
  context.updateSelectedControls();
  assert.equal(saved[1].name, 'Test token');
  assert.equal(controls.flipCardButton.disabled, true);
  context.createEmblemOnBattlefield();
  assert.equal(saved[2].name, 'Test emblem');
  assert.equal(controls.createTokenCopyButton.disabled, true);
});

test('playtest touch movement moves selected cards between hand and battlefield', () => {
  const state = {
    touchMoveMode: true, selectedCardId: 'one', inspectedZoneOpen: true,
    libraryPreviewCount: 1, libraryPreviewMode: 'Scrying', libraryPreviewIds: ['one'],
    zones: { library: [], hand: [{ instanceId: 'one', name: 'Card', zone: 'hand' }], battlefield: [], graveyard: [], exile: [], command: [] },
  };
  const context = loadPlaytestFunctions(['findCardLocation', 'removeCardFromZone', 'moveCardToZone', 'handleBattlefieldClick', 'handleHandClick'], {
    state, zoneNames: ['library', 'hand', 'battlefield', 'graveyard', 'exile', 'command'],
    toCanvasCoordinates: (x, y) => ({ x, y }),
    commitMutation: (callback) => callback(), renderAll() {}, saveSession() {},
  });
  let stopped = 0;
  const event = { clientX: 120, clientY: 240, stopPropagation() { stopped += 1; }, target: { closest: () => null } };
  context.handleBattlefieldClick(event);
  assert.equal(state.zones.hand.length, 0);
  assert.equal(state.zones.battlefield[0].x, 120);
  assert.equal(state.zones.battlefield[0].y, 240);
  assert.equal(state.inspectedZoneOpen, false);
  context.handleHandClick(event);
  assert.equal(state.zones.hand[0].instanceId, 'one');
  assert.equal(state.zones.battlefield.length, 0);
  assert.equal(stopped, 2);
  state.touchMoveMode = false;
  context.handleBattlefieldClick(event);
  assert.equal(state.zones.hand.length, 1);
});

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
    catalogRequestId: 0, browserDecks: [{ id: 'local', name: 'Local' }], serverDecks: [], catalogStorageWarning: '',
    loadDeckCatalog: () => {}, renderDeckOptions: () => {}, invalidateOpeningHandOdds: () => {},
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

test('deck health estimates include both commanders and card faces, but exclude tokens and maybeboard', () => {
    const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
    const declarations = ['isDeckHealthLand', 'getDeckBuilderHealth', 'getDeckRecommendationIdentity', 'getAvailableDeckRecommendations'].map((name) => {
      const match = builder.match(new RegExp(`^  function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^  \\}`, 'm'));
      assert.ok(match, `Missing function: ${name}`);
      return match[0];
    });
    const context = vm.createContext({
      getCardOracleTexts: (card) => [card.oracleText || '', ...(card.cardFaces || []).map((face) => face.oracleText || '')],
      getDeckCardManaValue: (card) => card.manaValue,
      getIdentityKey: (name) => String(name || '').toLowerCase(),
    });
    vm.runInContext(declarations.join('\n'), context);
    const deck = {
      commander: { name: 'First', typeLine: 'Legendary Creature', manaValue: 4, colorIdentity: ['W'], oracleText: 'Draw a card.' },
      secondCommander: { name: 'Partner', typeLine: 'Legendary Creature', manaValue: 2, colorIdentity: ['U'], oracleText: 'Destroy target creature.' },
      cards: [
        { name: 'Land', typeLine: 'Artifact Land', manaValue: 0 },
        { name: 'Rock', typeLine: 'Artifact', manaValue: 2, oracleText: '{T}: Add {C}.' },
        { name: 'Faces', typeLine: 'Creature // Creature', manaValue: 3, cardFaces: [{ typeLine: 'Creature', oracleText: '' }, { oracleText: 'Draw two cards.' }] },
        { name: 'Token', isToken: true, oracleText: 'Draw a card.' },
      ],
      maybeboard: [{ name: 'Maybe', oracleText: 'Draw a card.' }],
      tokens: [{ name: 'Token', oracleText: 'Draw a card.' }],
    };
    const health = context.getDeckBuilderHealth(deck);
    assert.equal(health.lands, 1);
    assert.equal(health.ramp, 1);
    assert.equal(health.draw, 2);
    assert.equal(health.removal, 1);
    assert.equal(health.curve, 2.75);
    assert.equal(context.getDeckRecommendationIdentity(deck), 'wu');
    assert.equal(context.getDeckRecommendationIdentity({ commander: { colorIdentity: [] } }), 'c');
    const cards = context.getAvailableDeckRecommendations(deck, { identity: 'wu', cards: [
      { name: 'First', isCommanderLegal: true, colorIdentity: [] }, { name: 'Maybe', isCommanderLegal: true, colorIdentity: [] },
      { name: 'New', oracleId: 'new-id', isCommanderLegal: true, colorIdentity: ['U'] }, { name: 'New', isCommanderLegal: true, colorIdentity: [] },
      { name: 'Off-color', isCommanderLegal: true, colorIdentity: ['G'] },
      { name: 'Unknown color', isCommanderLegal: true },
      { name: 'Banned', isCommanderLegal: false, colorIdentity: [] }, { name: 'Token', isCommanderLegal: true, isToken: true, colorIdentity: [] },
    ] });
    assert.equal(cards.length, 1);
    assert.equal(cards[0].name, 'New');
    const priced = context.getAvailableDeckRecommendations({}, { identity: 'wu', maxPrice: '5.00', cards: [
      { name: 'Boundary', isCommanderLegal: true, colorIdentity: [], priceUsd: '5.00' },
      { name: 'Over', isCommanderLegal: true, colorIdentity: [], priceUsd: '5.01' },
      { name: 'Missing', isCommanderLegal: true, colorIdentity: [], priceUsd: null },
      { name: 'Off-color', isCommanderLegal: true, colorIdentity: ['R'], priceUsd: '1.00' },
    ] });
    assert.deepEqual(Array.from(priced, (card) => card.name), ['Boundary']);
});

test('deck health targets compare actual values and recommendation adds respect ownership', async () => {
  const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
  const declarations = ['renderDeckBuilderRecommendations', 'addCardToMaybeboard'].map((name) => {
    const match = builder.match(new RegExp(`^  (?:async )?function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^  \\}`, 'm'));
    assert.ok(match, `Missing function: ${name}`);
    return match[0];
  });
  const elements = {};
  for (const [category, target] of Object.entries({ lands: '36', ramp: '10', draw: '10', removal: '8', curve: '3.5' })) {
    elements[`deck-target-${category}`] = { value: target, validity: { valid: true } };
    elements[`deck-health-${category}`] = { textContent: '' };
  }
  const status = {};
  let saved = null;
  const context = vm.createContext({
    document: { getElementById: (id) => elements[id] },
    deckBuilderHealth: { querySelectorAll: () => [] },
    deckBuilderRecommendationStatus: status,
    deckBuilderRecommendationResults: {},
    deckBuilderRecommendationMore: {},
    deckBuilderRecommendationSearch: null,
    deckBuilderCommanderSuggestions: null,
    deckBuilderRecommendationState: null,
    deckBuilderUser: { username: 'owner' },
    getDeckBuilderHealth: () => ({ lands: 36, ramp: 9, draw: 10, removal: 8, curve: 3.501 }),
    canCurrentUserEditDeck: (deck) => deck.ownerUserId === 'owner',
    getDeckReadOnlyMessage: () => 'Read-only',
    setDeckBuilderSaveStatus: (message) => { status.message = message; },
    getIdentityKey: (name) => name.toLowerCase(),
    persistDeckBuilderRecord: (deck) => { saved = deck; },
  });
  vm.runInContext(declarations.join('\n'), context);
  const deck = { ownerUserId: 'owner', commander: { name: 'Commander' }, maybeboard: [] };
  context.renderDeckBuilderRecommendations(deck);
  assert.match(elements['deck-health-lands'].textContent, /on target/);
  assert.match(elements['deck-health-ramp'].textContent, /below target/);
  assert.match(elements['deck-health-curve'].textContent, /above target/);
  elements['deck-target-ramp'].value = '9';
  context.renderDeckBuilderRecommendations(deck);
  assert.match(elements['deck-health-ramp'].textContent, /on target/);
  elements['deck-target-ramp'].value = '';
  context.renderDeckBuilderRecommendations(deck);
  assert.match(elements['deck-health-ramp'].textContent, /valid target/);
  assert.equal(await context.addCardToMaybeboard({ ...deck, ownerUserId: 'other' }, { name: 'New' }), false);
  assert.equal(status.message, 'Read-only');
  assert.equal(saved, null);
  assert.equal(await context.addCardToMaybeboard(deck, { name: 'New' }), true);
  assert.equal(saved.maybeboard[0].name, 'New');
  assert.equal(await context.addCardToMaybeboard(saved, { name: 'New' }), false);
});

test('recommendation search verifies both selected commanders and ignores stale responses', async () => {
  const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
  const declarations = ['getDeckRecommendationIdentity', 'loadDeckBuilderRecommendations'].map((name) => {
    const match = builder.match(new RegExp(`^  (?:async )?function ${name}\\([^\\n]*\\) \\{[\\s\\S]*?^  \\}`, 'm'));
    assert.ok(match, `Missing function: ${name}`);
    return match[0];
  });
  const deck = {
    id: 'deck', commander: { name: 'First', colorIdentity: [] },
    secondCommander: { name: 'Partner', colorIdentity: [] },
  };
  const searched = [];
  let release;
  const inputs = [
    { dataset: { filter: 'maxPrice' }, value: '' },
    { dataset: { filter: 'cardType' }, value: '' },
    { dataset: { filter: 'minManaValue' }, value: '' },
    { dataset: { filter: 'maxManaValue' }, value: '' },
    { dataset: { filter: 'rarity' }, value: '' },
    { dataset: { filter: 'excludeGameChangers' }, type: 'checkbox', checked: false },
    { dataset: { filter: 'sort' }, value: 'edhrec' },
    { dataset: { filter: 'subtype' }, value: '' },
    { dataset: { filter: 'ability' }, value: '' },
  ];
  const context = vm.createContext({
    URLSearchParams, activeDeckBuilderRecord: deck, deckBuilderUser: { username: 'owner' },
    deckBuilderRecommendationState: null, deckBuilderRecommendationRequestId: 0,
    deckBuilderRecommendationFilters: { querySelectorAll: () => inputs },
    ensureActiveDeckBuilderRecord: () => deck,
    getDeckRecommendationKey: (value) => value?.id,
    renderDeckBuilderRecommendations: () => {},
    fetchDeckCardByName: async (name) => ({ name, isCommanderLegal: true, colorIdentity: name === 'First' ? ['W'] : ['U'] }),
    deckBuilderCardRequest: async (url) => { searched.push(url); return { cards: [], hasMore: false }; },
  });
  vm.runInContext(declarations.join('\n'), context);
  await context.loadDeckBuilderRecommendations('ramp');
  assert.equal(new URLSearchParams(searched[0].split('?')[1]).get('identity'), 'wu');
  context.fetchDeckCardByName = async () => null;
  await context.loadDeckBuilderRecommendations('draw');
  assert.equal(searched.length, 1);
  assert.match(context.deckBuilderRecommendationState.error, /Unable to verify First/);
  context.fetchDeckCardByName = () => new Promise((resolve) => { release = resolve; });
  const pending = context.loadDeckBuilderRecommendations('draw');
  context.activeDeckBuilderRecord = { id: 'different-deck' };
  release({ name: 'First', isCommanderLegal: true, colorIdentity: ['W'] });
  await pending;
  assert.equal(searched.length, 1);
  context.activeDeckBuilderRecord = deck;
  context.fetchDeckCardByName = async (name) => ({ name, isCommanderLegal: true, colorIdentity: [] });
  inputs[0].value = '5.00';
  inputs[1].value = 'creature';
  inputs[2].value = '1';
  inputs[3].value = '3';
  inputs[4].value = 'rare';
  inputs[5].checked = true;
  inputs[6].value = 'usd';
  inputs[7].value = 'Dinosaur';
  inputs[8].value = 'ETB';
  context.deckBuilderCardRequest = async (url) => { searched.push(url); return { cards: [], hasMore: true }; };
  await context.loadDeckBuilderRecommendations('draw');
  await context.loadDeckBuilderRecommendations('draw', true);
  assert.equal(new URLSearchParams(searched[1].split('?')[1]).get('maxPrice'), '5.00');
  assert.equal(new URLSearchParams(searched[2].split('?')[1]).get('maxPrice'), '5.00');
  assert.equal(new URLSearchParams(searched[2].split('?')[1]).get('page'), '2');
  const pageFilters = new URLSearchParams(searched[2].split('?')[1]);
  for (const [key, value] of Object.entries({ cardType: 'creature', minManaValue: '1', maxManaValue: '3', rarity: 'rare', excludeGameChangers: '1', sort: 'usd', subtype: 'Dinosaur', ability: 'ETB' })) {
    assert.equal(pageFilters.get(key), value);
  }
  inputs[0].value = '1.001';
  await context.loadDeckBuilderRecommendations('draw');
  assert.match(context.deckBuilderRecommendationState.error, /valid maximum USD price/);
  assert.equal(searched.length, 3);
  inputs[0].value = '';
  inputs[2].value = '4';
  await context.loadDeckBuilderRecommendations('draw');
  assert.match(context.deckBuilderRecommendationState.error, /minimum cannot exceed the maximum/);
  assert.equal(searched.length, 3);
});

test('commander themes use verified text, ignore reminders, and combine partners', () => {
  const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
  const shared = fs.readFileSync(`${__dirname}\\shared-decks.js`, 'utf8');
  const theme = builder.match(/^  function getCommanderRecommendationThemes\([^\n]*\) \{[\s\S]*?^  \}/m);
  const strip = shared.match(/^function withoutReminderText\([^\n]*\) \{[\s\S]*?^\}/m);
  assert.ok(theme);
  assert.ok(strip);
  const context = vm.createContext({
    getCardOracleTexts: (card) => [card.oracleText || '', ...(card.cardFaces || []).map((face) => face.oracleText || '')],
  });
  vm.runInContext(`${strip[0]}\n${theme[0]}`, context);
  const zhulodok = { typeLine: 'Legendary Creature — Eldrazi', oracleText: 'Colorless spells you cast from your hand with mana value 7 or greater have "Cascade, cascade." (Exile cards until you exile a nonland card.)' };
  const krenko = { typeLine: 'Legendary Creature — Goblin Warrior', oracleText: 'Create X Goblin creature tokens, where X is the number of Goblins you control.' };
  const themes = Array.from(context.getCommanderRecommendationThemes([zhulodok, krenko]), (theme) => theme.key);
  assert.deepEqual(themes, ['colorless-7', 'tokens', 'tribal-goblin']);
  const brago = { typeLine: 'Legendary Creature — Spirit Noble', oracleText: 'Exile any number of target nonland permanents you control, then return those cards to the battlefield under their owner’s control.' };
  assert.deepEqual(Array.from(context.getCommanderRecommendationThemes([brago]), (theme) => theme.key), ['blink']);
  assert.equal(context.getCommanderRecommendationThemes([{ typeLine: 'Legendary Creature — Human', oracleText: 'Flying (This creature can block creatures with flying.)' }]).length, 0);
});

test('commander recommendation searches retain themes across pages and report unknown themes', async () => {
  const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
  const load = builder.match(/^  async function loadDeckBuilderRecommendations\([^\n]*\) \{[\s\S]*?^  \}/m);
  assert.ok(load);
  const deck = { id: 'one', commander: { name: 'Commander' }, secondCommander: { name: 'Partner' } };
  const requests = [];
  const context = vm.createContext({
    URLSearchParams, activeDeckBuilderRecord: deck, deckBuilderUser: { username: 'owner' },
    deckBuilderRecommendationState: null, deckBuilderRecommendationRequestId: 0,
    deckBuilderRecommendationFilters: { querySelectorAll: () => [
      { dataset: { filter: 'subtype' }, value: 'Dinosaur' },
      { dataset: { filter: 'maxPrice' }, value: '2.00' },
      { dataset: { filter: 'cardType' }, value: 'creature' },
      { dataset: { filter: 'excludeGameChangers' }, type: 'checkbox', checked: true },
    ] },
    ensureActiveDeckBuilderRecord: () => deck, getDeckRecommendationKey: (value) => value?.id,
    getDeckRecommendationIdentity: () => 'c', renderDeckBuilderRecommendations() {},
    fetchDeckCardByName: async (name) => ({ name, isCommanderLegal: true, colorIdentity: [] }),
    getCommanderRecommendationThemes: (cards) => {
      assert.deepEqual(Array.from(cards, (card) => card.name), ['Commander', 'Partner']);
      return [{ key: 'colorless-7', label: 'colorless spells' }];
    },
    deckBuilderCardRequest: async (url) => { requests.push(new URLSearchParams(url.split('?')[1])); return { cards: [], hasMore: true }; },
  });
  vm.runInContext(load[0], context);
  await context.loadDeckBuilderRecommendations('commander');
  await context.loadDeckBuilderRecommendations('commander', true);
  assert.equal(requests[0].get('commanderThemes'), 'colorless-7');
  assert.equal(requests[1].get('commanderThemes'), 'colorless-7');
  for (const request of requests) {
    for (const [key, value] of Object.entries({ subtype: 'Dinosaur', maxPrice: '2.00', cardType: 'creature', excludeGameChangers: '1' })) {
      assert.equal(request.get(key), value);
    }
  }
  assert.equal(requests[1].get('page'), '2');
  context.getCommanderRecommendationThemes = () => [];
  await context.loadDeckBuilderRecommendations('commander');
  assert.match(context.deckBuilderRecommendationState.error, /No supported commander theme/);
  assert.equal(requests.length, 2);
});

test('changing recommendation filters clears results and rejects an in-flight response', async () => {
  const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
  const load = builder.match(/^  async function loadDeckBuilderRecommendations\([^\n]*\) \{[\s\S]*?^  \}/m);
  const listener = builder.match(/^  deckBuilderRecommendationFilters\?\.addEventListener\('input', \(\) => \{[\s\S]*?^  \}\);/m);
  assert.ok(load);
  assert.ok(listener);
  const deck = { id: 'deck', commander: { name: 'Commander' } };
  let onInput;
  let release;
  const context = vm.createContext({
    URLSearchParams, activeDeckBuilderRecord: deck, deckBuilderUser: { username: 'owner' },
    deckBuilderRecommendationState: null, deckBuilderRecommendationRequestId: 0,
    deckBuilderRecommendationFilters: {
      querySelectorAll: () => [{ dataset: { filter: 'maxPrice' }, value: '5.00' }],
      addEventListener: (_event, callback) => { onInput = callback; },
    },
    ensureActiveDeckBuilderRecord: () => deck, getDeckRecommendationKey: (value) => value?.id,
    getDeckRecommendationIdentity: () => 'c', renderDeckBuilderRecommendations: () => {},
    fetchDeckCardByName: async () => ({ isCommanderLegal: true, colorIdentity: [] }),
    deckBuilderCardRequest: () => new Promise((resolve) => { release = resolve; }),
  });
  vm.runInContext(`${load[0]}\n${listener[0]}`, context);
  const pending = context.loadDeckBuilderRecommendations('draw');
  await new Promise((resolve) => setImmediate(resolve));
  assert.ok(release);
  onInput();
  release({ cards: [{ name: 'Stale' }], hasMore: false });
  await pending;
  assert.equal(context.deckBuilderRecommendationState, null);
});

test('suggestion cards render artwork and escaped rules for both faces without deck actions', () => {
  const builder = fs.readFileSync(`${__dirname}\\deckbuilder.js`, 'utf8');
  const match = builder.match(/^  function renderDeckCardRow\([^\n]*\) \{[\s\S]*?^  \}/m);
  assert.ok(match);
  const escape = (value) => String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  const context = vm.createContext({
    escapeHtml: escape, cardImageUrl: (url) => `/proxy?url=${url}`, getDeckCardRulesText: () => '',
    getDeckCardStatLine: () => '', formatCommanderBuilderRichText: escape, isDeckCardBanned: (card) => Boolean(card.isBanned),
  });
  vm.runInContext(match[0], context);
  const html = context.renderDeckCardRow({
    name: 'Front // Back', typeLine: 'Creature // Land', isCommanderLegal: true,
    cardFaces: [
      { name: 'Front', typeLine: 'Creature', imageUri: 'front', oracleText: 'Draw <one>.' },
      { name: 'Back', typeLine: 'Land', imageUri: 'back', oracleText: 'Add {U}.' },
    ],
  }, { isSelected: true, readOnly: true, recommendationIndex: 0, recommendationReason: 'Draw' });
  assert.match(html, /\/proxy\?url=front/);
  assert.match(html, /\/proxy\?url=back/);
  assert.match(html, /Draw &lt;one>/);
  assert.match(html, /Add \{U\}/);
  assert.match(html, /data-recommendation-add="0" disabled/);
  assert.match(html, /Nonfoil price unavailable/);
  assert.doesNotMatch(html, /data-card-id=|data-change-art-id=/);
  const priced = context.renderDeckCardRow({ name: 'Priced', priceUsd: '5.00' }, { recommendationIndex: 0 });
  assert.match(priced, /Nonfoil: \$5\.00 USD/);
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
