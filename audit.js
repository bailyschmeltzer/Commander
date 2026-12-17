(function () {
  const prefix = 'commanderAuditPending:';
  const nativeFetch = window.fetch.bind(window);
  const memoryQueue = new Map();
  const failedPromises = new WeakSet();
  let username = '';
  let sessionKnown = false;
  let sending = false;
  let retryTimer = null;
  let warning;

  function showWarning(message) {
    if (!warning) {
      warning = document.createElement('div');
      warning.setAttribute('role', 'alert');
      warning.style.cssText = 'position:fixed;bottom:1rem;left:1rem;z-index:9999;background:#7a1d1d;color:white;padding:.75rem;max-width:28rem;border-radius:.4rem';
      (document.body || document.documentElement).appendChild(warning);
    }
    warning.textContent = message;
    warning.hidden = !message;
  }

  function scheduleRetry() {
    if (!retryTimer) retryTimer = window.setTimeout(() => {
      retryTimer = null;
      flush();
    }, 15000);
  }

  function queue(result, action, entityId = '', metadata = null) {
    if (!window.crypto?.randomUUID) {
      showWarning('Audit logging is unavailable in this browser.');
      return;
    }
    const event = {
      id: crypto.randomUUID(), occurredAt: new Date().toISOString(), result, action,
      actor: username, page: location.pathname,
      entityId: /^[A-Za-z0-9_-]{1,100}$/.test(String(entityId)) ? String(entityId) : '',
    };
    if (metadata) event.metadata = metadata;
    memoryQueue.set(event.id, event);
    try {
      localStorage.setItem(prefix + event.id, JSON.stringify(event));
    } catch (error) {
      console.error('Unable to queue audit event:', error);
      showWarning('Audit events could not be saved for retry. Keep this page open until logging succeeds.');
    }
    flush();
  }

  function pendingEvents() {
    const events = new Map(memoryQueue);
    try {
      for (let index = 0; index < localStorage.length; index += 1) {
        const key = localStorage.key(index);
        if (!key?.startsWith(prefix)) continue;
        try {
          const event = JSON.parse(localStorage.getItem(key));
          if (event && event.id === key.slice(prefix.length)) events.set(event.id, event);
          else showWarning('An audit event is invalid and could not be sent.');
        } catch (error) {
          console.error('Unable to read queued audit event:', error);
          showWarning('An audit event is invalid and could not be sent.');
        }
      }
    } catch (error) {
      console.error('Unable to access the audit queue:', error);
      showWarning('Audit events could not be read from browser storage.');
    }
    const batch = [];
    for (const event of events.values()) {
      if (batch.length === 25 || new TextEncoder().encode(JSON.stringify({ events: [...batch, event] })).length > 30000) {
        if (!batch.length) showWarning('An audit event is too large to send.');
        break;
      }
      batch.push(event);
    }
    return batch;
  }

  async function flush() {
    if (sending || !sessionKnown) return;
    const events = pendingEvents();
    if (!events.length) return;
    sending = true;
    try {
      const response = await nativeFetch('/api/audit/events', {
        method: 'POST', credentials: 'same-origin', cache: 'no-store',
        headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ events }),
      });
      if (!response.ok) throw new Error(`Audit service returned HTTP ${response.status}`);
      const data = await response.json();
      if (!Array.isArray(data.accepted) || events.some((event) => !data.accepted.includes(event.id))) {
        throw new Error('Audit service did not acknowledge queued events');
      }
      for (const event of events) {
        memoryQueue.delete(event.id);
        try {
          localStorage.removeItem(prefix + event.id);
        } catch (error) {
          console.error('Unable to clear delivered audit event:', error);
          showWarning('Delivered audit events could not be cleared from browser storage.');
          scheduleRetry();
          return;
        }
      }
      showWarning('');
    } catch (error) {
      console.error('Unable to deliver audit events:', error);
      showWarning('Audit logging is unavailable. Events will be retried on this device.');
      scheduleRetry();
      return;
    } finally {
      sending = false;
    }
    if (pendingEvents().length) flush();
  }

  function safeValue(value) {
    const text = String(value ?? '').replace(/[\u0000-\u001f\u007f]/g, ' ').trim();
    if (/(?:password|passwd|secret|token|authorization)\s*[:=]|https?:\/\/|bearer\s+\S+|eyJ[A-Za-z0-9_-]{10,}\./i.test(text)) return '[redacted]';
    return text.length > 120 ? `${text.slice(0, 117)}...` : text;
  }

  function snapshot(action, entry) {
    if (!entry) return {};
    const rows = Array.isArray(entry.playerRows) ? entry.playerRows : [];
    const fields = {
      game: {
        Date: entry.date,
        Players: rows.length ? rows.map((row) => row.player).filter(Boolean).join(', ') : (entry.players || []).join(', '),
        Commanders: rows.map((row) => row.commander ? `${row.player}: ${row.commander}` : '').filter(Boolean).join('; '),
        Placements: rows.map((row) => row.place ? `${row.player}: ${row.place}` : '').filter(Boolean).join('; '),
        Kills: rows.map((row) => `${row.player}: ${row.kills ?? 0}`).join('; '),
        'Elimination turns': rows.map((row) => row.turnKilled ? `${row.player}: ${row.turnKilled}` : '').filter(Boolean).join('; '),
        'First blood': entry.liveSummary?.firstBlood?.actorPlayer,
        'First blood turn': entry.liveSummary?.firstBlood?.turnNumber,
        'Winning turn': entry.liveSummary?.turnNumber,
        'Duration (minutes)': entry.liveSummary?.durationMinutes,
      },
      deck: {
        Name: entry.name, Owner: entry.owner, Commander: entry.commander?.name,
        'Second commander': entry.secondCommander?.name, 'Power level': entry.powerLevel,
        'In rotation': entry.inRotation,
      },
      'deck-list': { Owner: entry.owner, Commander: entry.commander },
      draft: {
        Date: entry.date, Player: entry.player, Set: entry.setName,
        Wins: entry.wins, Losses: entry.losses, Ties: entry.ties, Placement: entry.placement,
        Colors: (entry.colors || []).join(', '),
      },
      record: {
        Name: entry.title, Value: entry.value, Player: entry.holder,
        Commander: entry.commander, Date: entry.date,
      },
      'live-game': {
        Players: (Array.isArray(entry.players) ? entry.players : []).map((player) => player.name).filter(Boolean).join(', '),
        Commanders: (Array.isArray(entry.players) ? entry.players : []).map((player) => player.commander ? `${player.name}: ${player.commander}` : '').filter(Boolean).join('; '),
        'Life totals': (Array.isArray(entry.players) ? entry.players : []).map((player) => `${player.name}: ${player.life}`).join('; '),
        Turn: entry.turnNumber,
      },
    }[action] || {};
    return Object.fromEntries(Object.entries(fields)
      .filter(([, value]) => value !== undefined && value !== null && value !== '')
      .map(([field, value]) => [field, safeValue(value)]));
  }

  function changeDetails(action, before, after) {
    const oldFields = snapshot(action, before);
    const newFields = snapshot(action, after);
    const fields = after ? newFields : oldFields;
    const changes = [];
    if (before && after) {
      for (const field of new Set([...Object.keys(oldFields), ...Object.keys(newFields)])) {
        const oldValue = oldFields[field] || '';
        const newValue = newFields[field] || '';
        if (oldValue !== newValue) changes.push({ field, before: oldValue, after: newValue });
      }
      if ((action === 'game' || action === 'record') && (before.notes !== after.notes || before.manualNotes !== after.manualNotes)) {
        changes.push({ field: 'Notes', before: '[not logged]', after: '[changed; contents not logged]' });
      }
      if (action === 'deck-list' && before.url !== after.url) {
        changes.push({ field: 'Deck URL', before: '[not logged]', after: '[changed; contents not logged]' });
      }
      if (action === 'deck') {
        for (const [key, field] of [['cards', 'Main deck card'], ['maybeboard', 'Maybeboard card'], ['tokens', 'Token card']]) {
          const counts = (cards) => {
            const result = new Map();
            for (const card of Array.isArray(cards) ? cards : []) {
              const name = safeValue(card?.name);
              if (name) result.set(name, (result.get(name) || 0) + (Number(card.count) || 1));
            }
            return result;
          };
          const oldCards = counts(before[key]);
          const newCards = counts(after[key]);
          for (const item of new Set([...oldCards.keys(), ...newCards.keys()])) {
            const oldCount = oldCards.get(item) || 0;
            const newCount = newCards.get(item) || 0;
            if (oldCount !== newCount) changes.push({ field, item, before: String(oldCount), after: String(newCount) });
          }
        }
      }
    }
    return { fields, changes: changes.slice(0, 15), omittedChanges: Math.max(0, changes.length - 15) };
  }

  function compareCollection(before, after, action) {
    const toMap = (entries) => new Map((Array.isArray(entries) ? entries : []).map((entry, index) => [
      String(entry?.id || entry?.key || `entry-${index}`), entry,
    ]));
    const oldEntries = toMap(before);
    const newEntries = toMap(after);
    for (const [id, entry] of newEntries) {
      if (!oldEntries.has(id)) queue('success', `${action}-save`, id, changeDetails(action, null, entry));
      else if (JSON.stringify(oldEntries.get(id)) !== JSON.stringify(entry)) {
        queue('success', `${action}-update`, id, changeDetails(action, oldEntries.get(id), entry));
      }
    }
    for (const id of oldEntries.keys()) {
      if (!newEntries.has(id)) queue('success', `${action}-delete`, id, changeDetails(action, oldEntries.get(id), null));
    }
  }

  window.CommanderAudit = {
    setUser(user) {
      username = user?.username || '';
      sessionKnown = true;
      flush();
    },
    failure(action, metadata) { queue('failed', action, '', metadata || null); },
    recordChanges(before, after) {
      for (const [field, action] of [
        ['games', 'game'], ['decks', 'deck'], ['deckLists', 'deck-list'],
        ['draftResults', 'draft'], ['records', 'record'],
      ]) compareCollection(before?.[field], after[field], action);
      if (JSON.stringify(before?.powerLevels || {}) !== JSON.stringify(after.powerLevels)) {
        const oldLevels = before?.powerLevels || {};
        const newLevels = after.powerLevels || {};
        const changes = [...new Set([...Object.keys(oldLevels), ...Object.keys(newLevels)])]
          .filter((name) => oldLevels[name] !== newLevels[name])
          .map((name) => ({ field: 'Power level', item: safeValue(name), before: safeValue(oldLevels[name]), after: safeValue(newLevels[name]) }));
        queue('success', 'power-level-update', '', { fields: {}, changes: changes.slice(0, 15), omittedChanges: Math.max(0, changes.length - 15) });
      }
      if (JSON.stringify(before?.activeGame || null) !== JSON.stringify(after.activeGame)) {
        queue('success', 'live-game-update', '', changeDetails('live-game', before?.activeGame, after.activeGame));
      }
    },
  };

  function requestTarget(input) {
    try {
      const url = new URL(typeof input === 'string' || input instanceof URL ? input : input.url, location.href);
      if (url.origin === location.origin) {
        if (url.pathname.startsWith('/api/auth/')) return 'authentication';
        if (url.pathname.startsWith('/api/admin/') || url.pathname.startsWith('/api/audit/')) return 'audit';
        if (['/api/state', '/api/deck-cards-bulk'].includes(url.pathname)) return 'playtester';
        return 'local';
      }
      if (url.hostname === 'mtgjson.com') return 'deck-catalog';
      if (url.hostname === 'api.scryfall.com') return 'card-data';
      return 'external';
    } catch (error) {
      return 'unknown';
    }
  }

  window.fetch = async function (input, options) {
    let response;
    try {
      response = await nativeFetch(input, options);
    } catch (error) {
      if (error && typeof error === 'object') failedPromises.add(error);
      queue('failed', 'network', '', { reason: 'connection', target: requestTarget(input) });
      throw error;
    }
    if (!response.ok) {
      const target = new URL(response.url || (typeof input === 'string' ? input : input.url), location.href);
      if (target.origin !== location.origin || response.headers.get('X-Audit-Status') === 'unavailable') {
        queue('failed', 'network', '', {
          reason: response.headers.get('X-Audit-Status') === 'unavailable' ? 'audit-unavailable' : 'http',
          target: requestTarget(input), status: response.status,
        });
      }
    }
    return response;
  };

  const invalidForms = new WeakSet();
  document.addEventListener('invalid', (event) => {
    const form = event.target.form || event.target;
    if (invalidForms.has(form)) return;
    invalidForms.add(form);
    window.setTimeout(() => invalidForms.delete(form), 0);
    const fieldsById = {
      'live-game-date': 'date', 'game-date': 'date', 'live-starting-life': 'starting life',
      'draft-player': 'player', 'draft-set': 'set', 'draft-date': 'date',
      'draft-placement': 'placement', 'draft-wins': 'wins', 'draft-losses': 'losses', 'draft-ties': 'ties',
    };
    const field = ['player', 'commander', 'date', 'place', 'kills'].includes(event.target.name)
      ? event.target.name : Object.hasOwn(fieldsById, event.target.id) ? fieldsById[event.target.id] : '';
    const validity = event.target.validity;
    const reason = validity?.valueMissing ? 'field-required'
      : validity?.rangeUnderflow || validity?.rangeOverflow ? 'field-range'
        : validity?.stepMismatch ? 'field-step'
          : validity ? 'field-format' : 'required-field';
    queue('failed', 'validation', '', { reason, field });
  }, true);
  const errorTypes = new Set([
    'Error', 'TypeError', 'ReferenceError', 'SyntaxError', 'RangeError',
    'SecurityError', 'QuotaExceededError', 'NotSupportedError', 'AbortError', 'InvalidStateError',
  ]);
  const errorScripts = {
    '/playtest/playtest.js': 'playtest', '/audit.js': 'audit',
    '/auth.js': 'auth', '/card-images.js': 'card-images',
  };

  function knownScript(source) {
    try {
      const url = new URL(source, location.href);
      return url.origin === location.origin && Object.hasOwn(errorScripts, url.pathname)
        ? errorScripts[url.pathname] : '';
    } catch (error) {
      return '';
    }
  }

  function exceptionDetails(error, filename, line) {
    const metadata = {};
    if (errorTypes.has(error?.name)) metadata.errorType = error.name;
    let script = knownScript(filename);
    let sourceLine = line;
    if (!script && typeof error?.stack === 'string') {
      for (const match of error.stack.matchAll(/(https?:\/\/[^\s)]+):(\d+):\d+/g)) {
        script = knownScript(match[1]);
        if (script) {
          sourceLine = Number(match[2]);
          break;
        }
      }
    }
    if (script) {
      metadata.script = script;
      if (Number.isSafeInteger(sourceLine) && sourceLine > 0 && sourceLine <= 10000000) metadata.line = sourceLine;
    }
    return metadata;
  }

  function resourceTarget(source) {
    if (!source) return 'unknown';
    try {
      const url = new URL(source, location.href);
      if (url.origin !== location.origin) return 'external';
      return url.pathname === '/api/commander-image' ? 'card-image' : 'local';
    } catch (error) {
      return 'unknown';
    }
  }

  window.addEventListener('error', (event) => {
    const tag = event.target?.tagName;
    if (tag) {
      const reason = { IMG: 'image-load', SCRIPT: 'script-load', LINK: 'style-load' }[tag] || 'resource-load';
      const source = event.target.currentSrc || event.target.src || event.target.href || '';
      const script = tag === 'SCRIPT' ? knownScript(source) : '';
      queue('failed', 'client-error', '', {
        reason, target: resourceTarget(source), ...(script ? { script } : {}),
      });
      return;
    }
    queue('failed', 'client-error', '', {
      reason: 'script-error', ...exceptionDetails(event.error, event.filename, event.lineno),
    });
  }, true);
  window.addEventListener('unhandledrejection', (event) => {
    if (!event.reason || typeof event.reason !== 'object' || !failedPromises.has(event.reason)) {
      queue('failed', 'client-error', '', { reason: 'promise-rejection', ...exceptionDetails(event.reason) });
    }
  });
  const reportedStatuses = new WeakMap();
  const observer = new MutationObserver((mutations) => {
    const errors = new Set();
    for (const mutation of mutations) {
      const element = mutation.target instanceof Element ? mutation.target : mutation.target.parentElement;
      if (mutation.type === 'attributes' && !element?.classList.contains('status-error')) reportedStatuses.delete(element);
      const status = element?.closest('.status-error');
      if (!status || ['storage-status', 'draft-entry-status', 'auth-audit-status'].includes(status.id)) continue;
      if (!status.closest('[hidden]') && status.textContent.trim()) errors.add(status);
    }
    errors.forEach((status) => {
      const message = status.textContent.trim();
      if (reportedStatuses.get(status) === message) return;
      reportedStatuses.set(status, message);
      const targets = {
        'deck-builder-save-status': 'deck-editor', 'deck-builder-import-status': 'deck-editor',
        'deck-builder-search-status': 'card-search', 'deck-builder-token-search-status': 'card-search',
        'deck-builder-recommendation-status': 'card-search', 'deck-builder-image-status': 'card-image',
        'draft-set-status': 'drafts', 'commander-builder-keyword-status': 'commander-builder',
        'commander-builder-status': 'commander-builder',
      };
      const target = targets[status.id] || 'local';
      queue('failed', 'app-error', '', {
        reason: target === 'deck-editor' && /\bread.only\b/i.test(status.textContent) ? 'read-only' : 'app-reported',
        target,
      });
    });
  });
  observer.observe(document.documentElement, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ['class', 'hidden'] });
  window.addEventListener('online', flush);
  window.addEventListener('pageshow', flush);
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible') flush();
  });
}());
