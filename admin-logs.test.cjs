const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');

const source = fs.readFileSync(`${__dirname}\\admin-logs.js`, 'utf8');

test('older failed requests receive understandable explanations', () => {
  const definition = source.match(/^  function failureExplanation\(entry\) \{[\s\S]*?^  \}/m);
  assert.ok(definition);
  const context = vm.createContext({});
  vm.runInContext(definition[0], context);
  assert.match(context.failureExplanation({ action: 'request', source: 'Server: admin-logs', detail: 'Request failed (HTTP 403)' }), /administrator session/);
  assert.match(context.failureExplanation({ action: 'request', source: 'Server: other', detail: 'Request failed (HTTP 404)' }), /not found/);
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
