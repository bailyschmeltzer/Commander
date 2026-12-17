const RETENTION_MS = 90 * 24 * 60 * 60 * 1000;
const SUCCESS_DETAILS = {
  'game-save': 'Game saved',
  'game-update': 'Game edited',
  'game-delete': 'Game removed',
  'deck-save': 'Deck saved',
  'deck-update': 'Deck edited',
  'deck-delete': 'Deck removed',
  'deck-list-save': 'Deck list saved',
  'deck-list-update': 'Deck list edited',
  'deck-list-delete': 'Deck list removed',
  'draft-save': 'Draft result saved',
  'draft-update': 'Draft result edited',
  'draft-delete': 'Draft result removed',
  'record-save': 'Record saved',
  'record-update': 'Record edited',
  'record-delete': 'Record removed',
  'power-level-update': 'Power levels changed',
  'live-game-update': 'Live game changed',
};
const FAILURE_DETAILS = {
  validation: 'Form validation failed',
  storage: 'Browser storage operation failed',
  network: 'Network request failed',
  'client-error': 'Unexpected browser error',
  'app-error': 'Application reported an error',
};
const PAGE_NAMES = new Set([
  'index', 'livegame', 'rankings', 'player', 'commander', 'history', 'decklists',
  'deckbuilder', 'deckselector', 'commanderbuilder', 'records', 'drafts', 'keywords',
  'rulings', 'playtest', 'admin-logs',
]);
const FIELD_NAMES = new Set([
  'Date', 'Players', 'Commanders', 'Placements', 'Kills', 'Elimination turns',
  'First blood', 'First blood turn', 'Winning turn', 'Duration (minutes)',
  'Name', 'Owner', 'Commander', 'Second commander', 'Power level', 'In rotation',
  'Player', 'Set', 'Wins', 'Losses', 'Ties', 'Placement', 'Colors', 'Value',
  'Life totals', 'Turn', 'Notes', 'Deck URL', 'Main deck card', 'Maybeboard card', 'Token card',
]);
const FAILURE_REASONS = {
  validation: [
    'required-field', 'field-required', 'field-range', 'field-step', 'field-format',
    'game-players', 'commander-validation', 'game-validation', 'live-validation',
    'live-player-count', 'live-duplicate-player', 'live-starting-life',
    'live-swap-players', 'live-rematch-players', 'live-restore-players',
    'draft-validation', 'draft-player', 'draft-set', 'draft-record', 'draft-placement',
    'record-validation', 'card-token-section', 'card-duplicate', 'card-commander-legality',
    'card-commander-pairing',
  ],
  storage: ['storage-quota', 'storage-blocked', 'storage-unavailable', 'storage-error'],
  network: ['connection', 'http', 'audit-unavailable', 'invalid-response'],
  'app-error': ['read-only', 'app-reported'],
  'client-error': ['script-error', 'promise-rejection', 'image-load', 'script-load', 'style-load', 'resource-load'],
};
const FAILURE_TARGETS = new Set([
  'authentication', 'admin', 'audit', 'playtester', 'local', 'deck-catalog', 'card-data',
  'external', 'unknown', 'deck-editor', 'card-search', 'drafts', 'commander-builder', 'card-image',
]);
const ERROR_TYPES = new Set([
  'Error', 'TypeError', 'ReferenceError', 'SyntaxError', 'RangeError',
  'SecurityError', 'QuotaExceededError', 'NotSupportedError', 'AbortError', 'InvalidStateError',
]);
const STORAGE_ERROR_TYPES = new Set(['QuotaExceededError', 'SecurityError', 'NotAllowedError', 'NotSupportedError', 'InvalidStateError', 'Unknown']);
const STORAGE_ITEMS = new Set(['app-state', 'lookup-index', 'power-levels', 'deck-lists', 'deck-records', 'records', 'live-game', 'live-game-undo', 'selected-card', 'playtest-session', 'playtest-decks', 'other']);
const ERROR_SCRIPTS = new Set(['playtest', 'audit', 'auth', 'card-images']);

function safeText(value) {
  return typeof value === 'string' && value.length <= 120
    && !/[\u0000-\u001f\u007f]|(?:password|passwd|secret|token|authorization)\s*[:=]|https?:\/\/|bearer\s+\S+|eyJ[A-Za-z0-9_-]{10,}\./i.test(value);
}

function validateMetadata(metadata, result, action) {
  if (metadata === undefined || metadata === null) return {};
  if (!metadata || typeof metadata !== 'object' || Array.isArray(metadata)) return null;
  if (result === 'failed') {
    const allowedReasons = FAILURE_REASONS[action] || [];
    if (!allowedReasons.includes(metadata.reason)) return null;
    if (metadata.target !== undefined && !FAILURE_TARGETS.has(metadata.target)) return null;
    if (metadata.status !== undefined && (!Number.isInteger(metadata.status) || metadata.status < 400 || metadata.status > 599)) return null;
    if (metadata.field !== undefined && !['', 'player', 'commander', 'date', 'place', 'kills', 'starting life', 'set', 'placement', 'wins', 'losses', 'ties'].includes(metadata.field)) return null;
    if (metadata.errorType !== undefined && !(action === 'client-error' && ERROR_TYPES.has(metadata.errorType))
      && !(action === 'storage' && STORAGE_ERROR_TYPES.has(metadata.errorType))) return null;
    if (metadata.operation !== undefined && (action !== 'storage' || !['read', 'write', 'remove'].includes(metadata.operation))) return null;
    if (metadata.storageItem !== undefined && (action !== 'storage' || !STORAGE_ITEMS.has(metadata.storageItem))) return null;
    if (metadata.valueLength !== undefined && (action !== 'storage' || metadata.operation !== 'write'
      || !Number.isSafeInteger(metadata.valueLength) || metadata.valueLength < 0 || metadata.valueLength > 100000000)) return null;
    if (metadata.script !== undefined && (action !== 'client-error' || !ERROR_SCRIPTS.has(metadata.script))) return null;
    if (metadata.line !== undefined && (action !== 'client-error' || !metadata.script
      || !Number.isSafeInteger(metadata.line) || metadata.line < 1 || metadata.line > 10000000)) return null;
    return {
      reason: metadata.reason,
      ...(metadata.target ? { target: metadata.target } : {}),
      ...(metadata.status ? { status: metadata.status } : {}),
      ...(metadata.field ? { field: metadata.field } : {}),
      ...(metadata.errorType ? { errorType: metadata.errorType } : {}),
      ...(metadata.operation ? { operation: metadata.operation } : {}),
      ...(metadata.storageItem ? { storageItem: metadata.storageItem } : {}),
      ...(metadata.valueLength !== undefined ? { valueLength: metadata.valueLength } : {}),
      ...(metadata.script ? { script: metadata.script } : {}),
      ...(metadata.line ? { line: metadata.line } : {}),
    };
  }
  if (!metadata.fields || typeof metadata.fields !== 'object' || Array.isArray(metadata.fields)
    || !Array.isArray(metadata.changes) || metadata.changes.length > 15
    || !Number.isSafeInteger(metadata.omittedChanges) || metadata.omittedChanges < 0 || metadata.omittedChanges > 100000) return null;
  const fields = Object.entries(metadata.fields);
  if (fields.length > 12 || fields.some(([field, value]) => !FIELD_NAMES.has(field) || !safeText(value))) return null;
  const changes = [];
  for (const change of metadata.changes) {
    if (!change || typeof change !== 'object' || !FIELD_NAMES.has(change.field)
      || !safeText(change.before) || !safeText(change.after)
      || (change.item !== undefined && !safeText(change.item))) return null;
    changes.push({
      field: change.field, before: change.before, after: change.after,
      ...(change.item ? { item: change.item } : {}),
    });
  }
  return { fields: Object.fromEntries(fields), changes, omittedChanges: metadata.omittedChanges };
}

function cutoff() {
  return new Date(Date.now() - RETENTION_MS).toISOString();
}

function pageName(value) {
  const name = typeof value === 'string' ? value.replace(/^\/+/, '').replace(/\.html$/, '') : '';
  return name === '' ? 'index' : PAGE_NAMES.has(name) ? name : 'other';
}

export function validateClientEvents(input, player) {
  if (!Array.isArray(input) || !input.length || input.length > 25) return null;
  const earliest = cutoff();
  const now = new Date().toISOString();
  const events = [];
  for (const event of input) {
    if (!event || typeof event !== 'object'
      || typeof event.id !== 'string'
      || !/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(event.id)
      || !['success', 'failed'].includes(event.result)
      || typeof event.occurredAt !== 'string'
      || !Number.isFinite(Date.parse(event.occurredAt))) return null;
    const details = event.result === 'success' ? SUCCESS_DETAILS : FAILURE_DETAILS;
    if (!Object.hasOwn(details, event.action)) return null;
    if (typeof event.entityId !== 'string' || (event.entityId && !/^[A-Za-z0-9_-]{1,100}$/.test(event.entityId))) return null;
    const metadata = validateMetadata(event.metadata, event.result, event.action);
    if (!metadata) return null;
    const occurredAt = new Date(event.occurredAt).toISOString();
    if (occurredAt < earliest) continue;
    events.push({
      id: event.id,
      occurredAt: occurredAt > now ? now : occurredAt,
      result: event.result,
      action: event.action,
      actor: player && event.actor === player.username ? player.username : 'Anonymous',
      source: `Client: ${pageName(event.page)}`,
      entityId: event.entityId,
      detail: details[event.action],
      metadata,
    });
  }
  return events;
}

export async function insertAuditEvents(db, events) {
  const statements = [
    db.prepare('DELETE FROM audit_events WHERE occurred_at < ?1').bind(cutoff()),
    ...events.map((event) => db.prepare(
      'INSERT OR IGNORE INTO audit_events (id, occurred_at, result, action, actor, source, entity_id, detail) VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8)',
    ).bind(event.id, event.occurredAt, event.result, event.action, event.actor, event.source, event.entityId, event.detail)),
    ...events.map((event) => db.prepare(
      'INSERT OR IGNORE INTO audit_event_details (event_id, context) VALUES (?1, ?2)',
    ).bind(event.id, JSON.stringify(event.metadata || {}))),
  ];
  await db.batch(statements);
}

// Best-effort: an audit outage must never fail the change that was already saved.
export async function recordServerSuccess(db, player, action, entityId, source, detail, fields = {}) {
  try {
    const safeFields = Object.fromEntries(Object.entries(fields)
      .filter(([, value]) => typeof value === 'string' && value.trim())
      .map(([key, value]) => [key, value.trim().slice(0, 120)]));
    await insertAuditEvents(db, [{
      id: crypto.randomUUID(),
      occurredAt: new Date().toISOString(),
      result: 'success',
      action,
      actor: player?.username || 'Anonymous',
      source: `Server: ${source}`,
      entityId: typeof entityId === 'string' && /^[A-Za-z0-9_-]{1,100}$/.test(entityId) ? entityId : '',
      detail,
      metadata: { fields: safeFields, changes: [], omittedChanges: 0 },
    }]);
  } catch (error) {
    console.error('Audit success event failed:', error);
  }
}

export async function recordServerFailure(db, request, status, player, attemptedUsername, upstreamStatus) {
  const path = new URL(request.url).pathname;
  const action = path === '/api/auth/login' ? 'authentication' : 'request';
  const source = path.startsWith('/api/auth/') ? 'Server: authentication'
    : path.startsWith('/api/audit/') || path.startsWith('/api/admin/') ? 'Server: audit'
      : path.startsWith('/api/games') ? 'Server: history'
      : path.startsWith('/api/stats/') ? 'Server: player stats'
      : path === '/api/deck-cards' ? 'Server: card search'
      : path.startsWith('/api/decks') ? 'Server: decks'
      : path.startsWith('/api/live-game') ? 'Server: live game'
      : `Server: ${pageName(path)}`;
  const target = path.startsWith('/api/auth/') ? 'authentication'
    : path.startsWith('/admin-logs') ? 'admin'
      : path.startsWith('/api/admin/') || path.startsWith('/api/audit/') ? 'audit'
        : path === '/api/deck-cards' ? 'card-search'
          : path.startsWith('/api/decks') ? 'deck-editor'
        : ['/api/state', '/api/deck-cards-bulk'].includes(path) ? 'playtester' : 'local';
  const reason = action === 'authentication' && status === 401 ? 'login-invalid'
    : (target === 'admin' || (target === 'audit' && path.startsWith('/api/admin/'))) && status === 403 ? 'admin-required'
      : status === 400 ? 'invalid-request'
      : status === 404 ? 'not-found'
        : status === 405 ? 'method-not-allowed'
          : status >= 500 ? 'service-unavailable' : 'http';
  await insertAuditEvents(db, [{
    id: crypto.randomUUID(),
    occurredAt: new Date().toISOString(),
    result: 'failed',
    action,
    actor: player?.username || (attemptedUsername ? `Attempt: ${attemptedUsername}` : 'Anonymous'),
    source,
    entityId: '',
    detail: `${action === 'authentication' ? 'Login' : 'Request'} failed (HTTP ${status})`,
    metadata: { reason, target, status, ...(Number.isInteger(upstreamStatus) && upstreamStatus >= 400 && upstreamStatus <= 599 ? { upstreamStatus } : {}) },
  }]);
}

export async function listAuditEvents(db, search) {
  const result = search.get('result') || 'all';
  const action = search.get('action') || 'all';
  const actor = (search.get('actor') || '').trim().slice(0, 100);
  const from = search.get('from') || '';
  const to = search.get('to') || '';
  const page = Number(search.get('page') || '1');
  const size = Number(search.get('size') || '10');
  if (!['all', 'success', 'failed'].includes(result)
    || !['all', 'authentication', 'request', 'password-reset', 'password-change', 'account-create', ...Object.keys(SUCCESS_DETAILS), ...Object.keys(FAILURE_DETAILS)].includes(action)
    || !Number.isSafeInteger(page) || page < 1 || page > 1000000
    || ![10, 50, 100, 1000].includes(size)
    || (from && !/^\d{4}-\d{2}-\d{2}$/.test(from))
    || (to && !/^\d{4}-\d{2}-\d{2}$/.test(to))) return null;

  const where = `WHERE occurred_at >= ?1
    AND (?2 = 'all' OR result = ?2)
    AND (?3 = 'all' OR action = ?3)
    AND (?4 = '' OR instr(lower(actor), lower(?4)) > 0)
    AND (?5 = '' OR substr(occurred_at, 1, 10) >= ?5)
    AND (?6 = '' OR substr(occurred_at, 1, 10) <= ?6)`;
  const params = [cutoff(), result, action, actor, from, to];
  await db.prepare('DELETE FROM audit_events WHERE occurred_at < ?1').bind(params[0]).run();
  const count = await db.prepare(`SELECT COUNT(*) AS total FROM audit_events ${where}`).bind(...params).first();
  const rows = await db.prepare(
    `SELECT id, occurred_at, result, action, actor, source, entity_id, detail,
      (SELECT context FROM audit_event_details WHERE event_id = audit_events.id) AS context
     FROM audit_events ${where} ORDER BY occurred_at DESC, id DESC LIMIT ?7 OFFSET ?8`,
  ).bind(...params, size, (page - 1) * size).all();
  return {
    entries: rows.results.map(({ context, ...entry }) => ({ ...entry, metadata: context ? JSON.parse(context) : {} })),
    total: count.total, page, size,
  };
}
