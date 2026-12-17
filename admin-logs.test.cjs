const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');

const source = fs.readFileSync(`${__dirname}\\admin-logs.js`, 'utf8');

test('database usage displays current values and reports refresh failures', async () => {
  const definition = source.match(/^  async function loadDatabaseUsage\(\) \{[\s\S]*?^  \}/m);
  assert.ok(definition);
  let response = { ok: true, json: async () => ({ sizeBytes: 11100160, limitBytes: 500000000 }) };
  const context = vm.createContext({
    activeAdmin: { isAdmin: true }, databaseRequest: 0,
    databaseSection: {}, databaseMessage: {}, databaseProgress: {},
    fetch: async () => response,
  });
  vm.runInContext(definition[0], context);
  await context.loadDatabaseUsage();
  assert.match(context.databaseMessage.textContent, /11\.10 MB of 500 MB used \(2\.22%\)/);
  assert.equal(context.databaseProgress.hidden, false);
  response = { ok: true, json: async () => ({ sizeBytes: 2000000000, limitBytes: 10000000000 }) };
  await context.loadDatabaseUsage();
  assert.match(context.databaseMessage.textContent, /20\.00%/);
  response = { ok: false, status: 503, json: async () => ({ error: 'Database size limit is not configured correctly.' }) };
  await context.loadDatabaseUsage();
  assert.match(context.databaseMessage.textContent, /not configured/);
  assert.equal(context.databaseProgress.hidden, true);
  context.activeAdmin = null;
  await context.loadDatabaseUsage();
  assert.equal(context.databaseSection.hidden, true);
});

test('older failed requests receive understandable explanations', () => {
  const definition = source.match(/^  function failureExplanation\(entry\) \{[\s\S]*?^  \}/m);
  assert.ok(definition);
  const context = vm.createContext({});
  vm.runInContext(definition[0], context);
  assert.match(context.failureExplanation({ action: 'request', source: 'Server: admin-logs', detail: 'Request failed (HTTP 403)' }), /administrator session/);
  assert.match(context.failureExplanation({ action: 'request', source: 'Server: other', detail: 'Request failed (HTTP 404)' }), /not found/);
  assert.match(context.failureExplanation({ metadata: { reason: 'image-load' } }), /image failed to load/i);
  assert.match(context.failureExplanation({ metadata: { reason: 'promise-rejection' } }), /asynchronous operation/i);
  assert.match(context.failureExplanation({ metadata: { reason: 'invalid-response' } }), /login service returned an unexpected response/i);
});

test('browser error details show the safe error type and source location', () => {
  const explanation = source.match(/^  function failureExplanation\(entry\) \{[\s\S]*?^  \}/m);
  const details = source.match(/^  function renderDetails\(entry\) \{[\s\S]*?^  \}/m);
  assert.ok(explanation && details);
  const context = vm.createContext({
    document: { createElement: () => ({ children: [], appendChild(child) { this.children.push(child); } }) },
  });
  vm.runInContext(`${explanation[0]}\n${details[0]}`, context);
  const result = context.renderDetails({
    result: 'failed',
    metadata: { reason: 'script-error', errorType: 'TypeError', script: 'playtest', line: 123 },
  });
  assert.deepEqual(result.children.map((child) => child.textContent), [
    'Show details', 'A JavaScript error interrupted an action.',
    'Error type: TypeError', 'Script: playtest/playtest.js, line 123',
  ]);
});

test('storage error details identify operation and category without raw data', () => {
  const explanation = source.match(/^  function failureExplanation\(entry\) \{[\s\S]*?^  \}/m);
  const details = source.match(/^  function renderDetails\(entry\) \{[\s\S]*?^  \}/m);
  const context = vm.createContext({
    document: { createElement: () => ({ children: [], appendChild(child) { this.children.push(child); } }) },
  });
  vm.runInContext(`${explanation[0]}\n${details[0]}`, context);
  const result = context.renderDetails({
    result: 'failed', metadata: { reason: 'storage-quota', operation: 'write', storageItem: 'selected-card', errorType: 'QuotaExceededError', valueLength: 13 },
  });
  assert.deepEqual(result.children.map((child) => child.textContent), [
    'Show details', 'The browser reported that its storage quota was exceeded.',
    'Error type: QuotaExceededError', 'Operation: write', 'Storage item: Selected card preview', 'Attempted value: 13 characters',
  ]);
});

test('CSV export includes detailed metadata and protects spreadsheet cells', async () => {
  class Element {
    constructor() {
      this.value = '';
      this.children = [];
      this.listeners = {};
      this.classList = { add() {}, remove() {} };
    }
    addEventListener(name, callback) { this.listeners[name] = callback; }
    appendChild(child) { this.children.push(child); }
    append(...children) { this.children.push(...children); }
    replaceChildren() { this.children = []; }
    click() {}
  }
  const elements = new Map();
  const get = (id) => {
    if (!elements.has(id)) elements.set(id, new Element());
    return elements.get(id);
  };
  get('auth-audit-filter-result').value = 'all';
  get('auth-audit-filter-action').value = 'all';
  get('auth-audit-page-size').value = '10';
  const entry = {
    occurred_at: '2026-01-02T00:00:00.000Z', result: 'success', action: 'game-update',
    detail: 'Game edited', actor: '=formula', source: 'Client: index', entity_id: 'game',
    metadata: { fields: { Players: 'Alex' }, changes: [{ field: 'Date', before: 'old', after: 'new' }], omittedChanges: 0 },
  };
  let exported;
  const context = vm.createContext({
    document: { getElementById: get, createElement: () => new Element() },
    window: { addEventListener() {}, setInterval() {} },
    fetch: async () => ({ ok: true, json: async () => ({ entries: [entry], total: 1 }) }),
    URLSearchParams, Blob,
    URL: { createObjectURL(blob) { exported = blob; return 'blob:test'; }, revokeObjectURL() {} },
  });
  vm.runInContext(source, context);
  await new Promise((resolve) => setImmediate(resolve));
  await get('auth-audit-export-csv').listeners.click();
  const csv = await exported.text();
  assert.match(csv, /"metadata"/);
  assert.match(csv, /""Players"":""Alex""/);
  assert.match(csv, /""before"":""old""/);
  assert.match(csv, /"'=formula"/);
});
