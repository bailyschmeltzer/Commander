(function () {
  const get = (id) => document.getElementById(`auth-audit-${id}`);
  const status = get('status');
  const list = get('list');
  const controls = {
    result: get('filter-result'), action: get('filter-action'), actor: get('filter-user'),
    from: get('filter-from'), to: get('filter-to'), size: get('page-size'),
  };
  let page = 1;
  let total = 0;
  let requestNumber = 0;
  const accountsSection = document.getElementById('registered-accounts-section');
  const accountsBody = document.getElementById('registered-accounts-body');
  const accountsStatus = document.getElementById('registered-accounts-status');
  const requestsSection = document.getElementById('password-requests-section');
  const requestsList = document.getElementById('password-requests-list');
  const requestsStatus = document.getElementById('password-requests-status');
  let activeAdmin = null;
  let requestsRequest = 0;
  let accountsRequest = 0;
  const backupSection = document.getElementById('backup-status-section');
  const backupMessage = document.getElementById('backup-status-message');
  let backupRequest = 0;
  const databaseSection = document.getElementById('database-usage-section');
  const databaseMessage = document.getElementById('database-usage-message');
  const databaseProgress = document.getElementById('database-usage-progress');
  let databaseRequest = 0;
  const catalogSection = document.getElementById('catalog-status-section');
  const catalogMessage = document.getElementById('catalog-status-message');
  let catalogRequest = 0;

  async function loadCatalogStatus() {
    const requestId = ++catalogRequest;
    catalogSection.hidden = !activeAdmin;
    if (!activeAdmin) return;
    catalogMessage.textContent = 'Checking catalog status...';
    try {
      const response = await fetch('/api/admin/catalog-status', { credentials: 'same-origin', cache: 'no-store' });
      const body = await response.json();
      if (!response.ok) throw new Error(body.error || `Unable to load catalog status (HTTP ${response.status}).`);
      if (requestId !== catalogRequest) return;
      if (!body.configured) {
        catalogMessage.textContent = 'Catalog is not configured; card searches use Scryfall.';
      } else if (!body.imported) {
        catalogMessage.textContent = 'Catalog is configured but has not been imported.';
      } else {
        const refreshed = ['cards', 'prices', 'auxiliary'].map((key) => Date.parse(body.refreshed?.[key]));
        if (!Number.isSafeInteger(body.sizeBytes) || body.sizeBytes < 0 || refreshed.some((time) => !Number.isFinite(time))) {
          throw new Error('Catalog status response is invalid.');
        }
        const priceWarning = Date.now() - refreshed[1] > 8 * 24 * 60 * 60 * 1000 ? 'Warning: price refresh is over 8 days old. ' : '';
        const listsTime = body.listsRefreshedAt === null ? null : Date.parse(body.listsRefreshedAt);
        if (listsTime !== null && !Number.isFinite(listsTime)) throw new Error('Catalog list status is invalid.');
        const listsWarning = listsTime === null ? 'Warning: set and keyword lists are missing; Scryfall fallback is in use. '
          : listsTime > Date.now() || Date.now() - listsTime >= 24 * 60 * 60 * 1000
            ? 'Warning: set and keyword lists are stale; Scryfall fallback is in use. ' : '';
        const listsDisplay = listsTime === null ? 'not available' : new Date(listsTime).toLocaleString();
        catalogMessage.textContent = `${priceWarning}${listsWarning}${(body.sizeBytes / 1000000).toFixed(2)} MB. Last refresh: cards ${new Date(refreshed[0]).toLocaleString()}; prices ${new Date(refreshed[1]).toLocaleString()}; tags and rulings ${new Date(refreshed[2]).toLocaleString()}; set and keyword lists ${listsDisplay}.`;
      }
    } catch (error) {
      if (requestId === catalogRequest) catalogMessage.textContent = error.message || 'Unable to load catalog status.';
    }
  }

  async function loadDatabaseUsage() {
    const requestId = ++databaseRequest;
    databaseSection.hidden = !activeAdmin;
    databaseProgress.hidden = true;
    if (!activeAdmin) return;
    databaseMessage.textContent = 'Checking database usage...';
    try {
      const response = await fetch('/api/admin/database-usage', { credentials: 'same-origin', cache: 'no-store' });
      const body = await response.json();
      if (!response.ok) throw new Error(body.error || `Unable to load database usage (HTTP ${response.status}).`);
      if (requestId !== databaseRequest) return;
      if (!Number.isSafeInteger(body.sizeBytes) || body.sizeBytes < 0 || !Number.isSafeInteger(body.limitBytes) || body.limitBytes <= 0) {
        throw new Error('Database usage response is invalid.');
      }
      const percent = body.sizeBytes / body.limitBytes * 100;
      databaseMessage.textContent = `${(body.sizeBytes / 1000000).toFixed(2)} MB of ${(body.limitBytes / 1000000).toLocaleString()} MB used (${percent.toFixed(2)}%).`;
      databaseProgress.value = Math.min(percent, 100);
      databaseProgress.hidden = false;
    } catch (error) {
      if (requestId === databaseRequest) databaseMessage.textContent = error.message || 'Unable to load database usage.';
    }
  }

  async function loadBackupStatus() {
    const requestId = ++backupRequest;
    if (!backupSection || !backupMessage) return;
    backupSection.hidden = !activeAdmin;
    if (!activeAdmin) return;
    backupMessage.textContent = 'Checking backup status...';
    try {
      const response = await fetch('/api/admin/backup-status', { credentials: 'same-origin', cache: 'no-store' });
      if (!response.ok) throw new Error(`Unable to load backup status (HTTP ${response.status}).`);
      const body = await response.json();
      if (requestId !== backupRequest) return;
      if (!body.configured) {
        backupMessage.textContent = 'Backup reporting is not configured. Check GitHub Actions for backup status.';
      } else if (!body.backup) {
        backupMessage.textContent = 'No successful backup has been reported yet. Check GitHub Actions.';
      } else {
        const time = Date.parse(body.backup.completed_at);
        if (!Number.isFinite(time)) throw new Error('Backup status has an invalid timestamp.');
        const overdue = Date.now() - time > 48 * 60 * 60 * 1000;
        backupMessage.textContent = `${overdue ? 'Warning: backup overdue.' : 'Backup reported successfully.'} Last report: ${new Date(time).toLocaleString()}. GitHub run ${body.backup.run_id}.`;
      }
    } catch (error) {
      if (requestId === backupRequest) backupMessage.textContent = error.message || 'Unable to load backup status.';
    }
  }

  async function resetAccount(account, button) {
    const confirmed = await promptLiveConfirm(
      `Reset ${account.displayName}'s password to the temporary default? Their existing sessions will be signed out.`,
      { title: 'Reset password', confirmLabel: 'Reset password' },
    );
    if (!confirmed) return;
    button.disabled = true;
    try {
      const result = await fetch('/api/admin/reset-password', {
        method: 'POST', credentials: 'same-origin',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username: account.username }),
      });
      const body = await result.json();
      if (!result.ok) throw new Error(body.error || 'Password reset failed.');
      accountsStatus.textContent = `${account.displayName}'s password was reset. Ask them to change it immediately.`;
      accountsStatus.classList.remove('status-error');
      await Promise.all([loadRequests(), refresh()]);
    } catch (error) {
      accountsStatus.textContent = error.message || 'Password reset failed.';
      accountsStatus.classList.add('status-error');
    } finally {
      button.disabled = false;
    }
  }

  function resetButton(account) {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'secondary-button';
    button.textContent = 'Reset password';
    button.setAttribute('aria-label', `Reset password for ${account.displayName}`);
    button.addEventListener('click', () => resetAccount(account, button));
    return button;
  }

  async function loadRequests() {
    const requestId = ++requestsRequest;
    requestsSection.hidden = !activeAdmin;
    if (!activeAdmin) {
      requestsList.replaceChildren();
      return;
    }
    try {
      const response = await fetch('/api/admin/password-reset-requests', { credentials: 'same-origin', cache: 'no-store' });
      if (!response.ok) throw new Error(`Unable to load password requests (HTTP ${response.status}).`);
      const data = await response.json();
      if (requestId !== requestsRequest) return;
      requestsList.replaceChildren();
      for (const account of data.requests) {
        const row = document.createElement('div');
        row.className = 'auth-password-request';
        const text = document.createElement('span');
        text.textContent = `${account.displayName} (${account.username}) — ${new Date(account.requestedAt).toLocaleString()}`;
        row.append(text, resetButton(account));
        requestsList.appendChild(row);
      }
      requestsStatus.textContent = data.requests.length
        ? `${data.requests.length} pending password reset request${data.requests.length === 1 ? '' : 's'}.`
        : 'No pending password reset requests.';
      requestsStatus.classList.remove('status-error');
    } catch (error) {
      if (requestId !== requestsRequest) return;
      requestsStatus.textContent = error.message || 'Unable to load password requests.';
      requestsStatus.classList.add('status-error');
    }
  }

  async function loadAccounts(user) {
    const requestId = ++accountsRequest;
    accountsSection.hidden = !user?.isAdmin;
    if (!user?.isAdmin) {
      accountsBody.replaceChildren();
      return;
    }
    accountsStatus.textContent = 'Loading accounts...';
    try {
      const response = await fetch('/api/decks/owners', { credentials: 'same-origin', cache: 'no-store' });
      if (!response.ok) throw new Error(`Unable to load accounts (HTTP ${response.status}).`);
      const data = await response.json();
      if (requestId !== accountsRequest) return;
      accountsBody.replaceChildren();
      for (const account of data.players) {
        const row = document.createElement('tr');
        for (const value of [account.displayName, account.username, account.username === user.username ? 'Administrator' : 'Player']) {
          const cell = document.createElement('td');
          cell.textContent = value;
          row.appendChild(cell);
        }
        const cell = document.createElement('td');
        if (account.username !== user.username) {
          cell.appendChild(resetButton(account));
        } else {
          cell.textContent = 'Change your password in the header.';
        }
        row.appendChild(cell);
        accountsBody.appendChild(row);
      }
      accountsStatus.textContent = 'Reset a player only when they are ready to sign in and change their password.';
      accountsStatus.classList.remove('status-error');
    } catch (error) {
      if (requestId !== accountsRequest) return;
      accountsStatus.textContent = error.message || 'Unable to load accounts.';
      accountsStatus.classList.add('status-error');
    }
  }

  function parameters(currentPage, size = controls.size.value) {
    const params = new URLSearchParams({ page: String(currentPage), size });
    for (const [key, control] of Object.entries(controls)) {
      if (key !== 'size' && control.value) params.set(key, control.value);
    }
    return params;
  }

  async function fetchPage(currentPage, size) {
    const response = await fetch(`/api/admin/audit?${parameters(currentPage, size)}`, {
      credentials: 'same-origin', cache: 'no-store',
    });
    if (!response.ok) throw new Error(`Unable to load activity logs (HTTP ${response.status}).`);
    return response.json();
  }

  function failureExplanation(entry) {
    const metadata = entry.metadata || {};
    const explanations = {
      'required-field': 'A required field was empty or did not meet its format requirements.',
      'field-required': 'A required field was empty.',
      'field-range': 'A value was outside the allowed range.',
      'field-step': 'A value did not match the required number increment.',
      'field-format': 'A value did not meet the field format requirements.',
      'game-players': 'No player was entered for the game.',
      'commander-validation': 'A commander entry did not pass validation.',
      'game-validation': 'Game details did not pass validation. Check players, places, turns, and kills.',
      'live-validation': 'The live game setup did not pass validation.',
      'live-player-count': 'A live game must have between 2 and 6 players.',
      'live-duplicate-player': 'The same player was entered more than once in the live game.',
      'live-starting-life': 'Starting life must be a whole number greater than zero.',
      'live-swap-players': 'At least two active players are needed to swap life totals.',
      'live-rematch-players': 'The rematch has more players than a live game allows.',
      'live-restore-players': 'The saved browser game has more players than a live game allows.',
      'draft-validation': 'The draft player, set, record, or placement was invalid.',
      'draft-player': 'The draft player was missing.',
      'draft-set': 'The draft set was missing or was not an official set.',
      'draft-record': 'Draft wins, losses, and ties must be non-negative whole numbers.',
      'draft-placement': 'Draft placement must be a whole number greater than zero.',
      'record-validation': 'The record needs a title.',
      'card-token-section': 'The card cannot be added to the selected deck section because of its token status.',
      'card-duplicate': 'The card is already in the selected deck or another conflicting section.',
      'card-commander-legality': 'The selected card is not legal as a commander.',
      'card-commander-pairing': 'The selected commanders are not a valid pairing.',
      connection: 'The browser could not complete the request. The service, network, or browser connection may be unavailable.',
      'invalid-response': 'The login service returned an unexpected response. Check the HTTP status and Worker logs.',
      'audit-unavailable': 'The server could not save the original failure to the audit database.',
      'login-invalid': 'The username and password did not match a valid account.',
      'admin-required': 'The page requires an administrator session.',
      'invalid-request': 'The request contained invalid or missing information.',
      'not-found': 'The requested page or service was not found.',
      'method-not-allowed': 'The service does not accept this request method.',
      'service-unavailable': 'The service could not complete the request.',
      http: 'The service returned an unsuccessful response.',
      'read-only': 'This deck cannot be changed while deck editing is unavailable.',
      'app-reported': 'The app reported an error. Its raw message was not stored.',
      'script-error': 'A JavaScript error interrupted an action.',
      'promise-rejection': 'An asynchronous operation failed without being handled.',
      'image-load': 'An image failed to load; this does not necessarily mean the app crashed.',
      'script-load': 'A script failed to load.',
      'style-load': 'A stylesheet failed to load.',
      'resource-load': 'A page resource failed to load.',
      'storage-quota': 'The browser reported that its storage quota was exceeded.',
      'storage-blocked': 'The browser blocked access to storage, possibly due to privacy or site settings.',
      'storage-unavailable': 'The browser reported that local storage is unavailable.',
      'storage-error': 'A browser storage operation failed for an unclassified reason.',
    };
    if (metadata.reason && explanations[metadata.reason]) return explanations[metadata.reason];
    if (entry.action === 'authentication' && entry.detail.includes('HTTP 401')) return explanations['login-invalid'];
    if (entry.source === 'Server: admin-logs' && entry.detail.includes('HTTP 403')) return explanations['admin-required'];
    if (entry.detail.includes('HTTP 404')) return explanations['not-found'];
    if (entry.action === 'storage') return 'The browser could not read or write local storage.';
    if (entry.action === 'client-error') return 'A browser error was reported; its raw message was not stored.';
    return 'No more specific explanation was captured for this event.';
  }

  function renderDetails(entry) {
    const details = document.createElement('details');
    const summary = document.createElement('summary');
    summary.textContent = 'Show details';
    details.appendChild(summary);
    const metadata = entry.metadata || {};
    const append = (text) => {
      const paragraph = document.createElement('p');
      paragraph.textContent = text;
      details.appendChild(paragraph);
    };
    if (entry.result === 'failed') {
      append(failureExplanation(entry));
      const targets = {
        authentication: 'Login service', admin: 'Admin Logs page', audit: 'Audit service',
        playtester: 'Playtester backend', local: 'Local app', 'deck-catalog': 'Deck catalog',
        'card-data': 'Card data service', external: 'External service', unknown: 'Unknown service',
        'card-image': 'Card image service',
        'deck-editor': 'Deck editor', 'card-search': 'Card search', drafts: 'Drafts',
        'commander-builder': 'Commander builder',
      };
      if (metadata.target) append(`Location: ${targets[metadata.target] || 'Unknown service'}`);
      if (metadata.status) append(`HTTP status: ${metadata.status}`);
      if (metadata.upstreamStatus) append(`Scryfall HTTP status: ${metadata.upstreamStatus}`);
      if (metadata.field) append(`Field: ${metadata.field}`);
      if (metadata.errorType) append(`Error type: ${metadata.errorType}`);
      if (metadata.operation) append(`Operation: ${metadata.operation}`);
      const storageItems = {
        'app-state': 'App state', 'lookup-index': 'Lookup cache', 'power-levels': 'Power levels',
        'deck-lists': 'Deck lists', 'deck-records': 'Browser decks', records: 'Records',
        'live-game': 'Live game', 'live-game-undo': 'Live game undo', 'selected-card': 'Selected card preview',
        'playtest-session': 'Playtest session', 'playtest-decks': 'Playtest browser decks', other: 'Other app storage',
      };
      if (metadata.storageItem) append(`Storage item: ${storageItems[metadata.storageItem] || 'Unknown'}`);
      if (Number.isSafeInteger(metadata.valueLength)) append(`Attempted value: ${metadata.valueLength} characters`);
      const scripts = { playtest: 'playtest/playtest.js', audit: 'audit.js', auth: 'auth.js', 'card-images': 'card-images.js' };
      if (metadata.script && Object.hasOwn(scripts, metadata.script)) {
        append(`Script: ${scripts[metadata.script]}${metadata.line ? `, line ${metadata.line}` : ''}`);
      }
    } else {
      const fields = Object.entries(metadata.fields || {});
      for (const [field, value] of fields) append(`${field}: ${value || '—'}`);
      for (const change of metadata.changes || []) {
        append(`${change.field}${change.item ? ` (${change.item})` : ''}: ${change.before || '—'} → ${change.after || '—'}`);
      }
      if (metadata.omittedChanges) append(`${metadata.omittedChanges} additional changes omitted.`);
      if (!fields.length && !metadata.changes?.length) append('No additional details were captured for this event.');
      else append('Only selected fields are recorded; note and URL contents are excluded.');
    }
    return details;
  }

  function render(entries) {
    list.replaceChildren();
    if (!entries.length) {
      const empty = document.createElement('p');
      empty.className = 'history-empty-state';
      empty.textContent = 'No activity matches these filters.';
      list.appendChild(empty);
      return;
    }
    const wrapper = document.createElement('div');
    wrapper.className = 'player-table-wrapper';
    const table = document.createElement('table');
    table.className = 'player-table';
    const head = document.createElement('thead');
    const headingRow = document.createElement('tr');
    for (const heading of ['Time', 'Result', 'Activity', 'User', 'Source', 'ID', 'Details']) {
      const cell = document.createElement('th');
      cell.textContent = heading;
      headingRow.appendChild(cell);
    }
    head.appendChild(headingRow);
    const body = document.createElement('tbody');
    for (const entry of entries) {
      const row = document.createElement('tr');
      for (const value of [
        new Date(entry.occurred_at).toLocaleString(), entry.result, entry.detail,
        entry.actor, entry.source, entry.entity_id || '—',
      ]) {
        const cell = document.createElement('td');
        cell.textContent = value;
        row.appendChild(cell);
      }
      const detailsCell = document.createElement('td');
      detailsCell.appendChild(renderDetails(entry));
      row.appendChild(detailsCell);
      body.appendChild(row);
    }
    table.append(head, body);
    wrapper.appendChild(table);
    list.appendChild(wrapper);
  }

  async function refresh() {
    const currentRequest = ++requestNumber;
    status.textContent = 'Loading activity logs...';
    try {
      const data = await fetchPage(page);
      if (currentRequest !== requestNumber) return;
      total = data.total;
      const lastPage = Math.max(1, Math.ceil(total / Number(controls.size.value)));
      if (page > lastPage) {
        page = lastPage;
        return refresh();
      }
      render(data.entries);
      get('page-summary').textContent = `Page ${page} of ${lastPage}`;
      get('page-prev').disabled = page <= 1;
      get('page-next').disabled = page >= lastPage;
      status.textContent = `${total} matching events. Retained for up to 90 days. Client-reported events may be unverified.`;
      status.classList.remove('status-error');
      status.classList.add('status-muted');
    } catch (error) {
      if (currentRequest !== requestNumber) return;
      status.textContent = error.message || 'Unable to load activity logs.';
      status.classList.remove('status-muted');
      status.classList.add('status-error');
    }
  }

  async function exportLogs(format) {
    try {
      const entries = [];
      let exportPage = 1;
      let count;
      do {
        const data = await fetchPage(exportPage, '1000');
        entries.push(...data.entries);
        count = data.total;
        exportPage += 1;
        if (!data.entries.length) break;
      } while (entries.length < count);
      let content = JSON.stringify(entries, null, 2);
      let type = 'application/json';
      if (format === 'csv') {
        const fields = ['occurred_at', 'result', 'action', 'detail', 'actor', 'source', 'entity_id', 'metadata'];
        const quote = (value) => {
          let text = String(value ?? '');
          if (/^[\s]*[=+\-@]/.test(text)) text = `'${text}`;
          return `"${text.replace(/"/g, '""')}"`;
        };
        content = [fields.map(quote).join(','), ...entries.map((entry) => fields.map((field) => quote(field === 'metadata' ? JSON.stringify(entry.metadata) : entry[field])).join(','))].join('\r\n');
        type = 'text/csv';
      }
      const url = URL.createObjectURL(new Blob([content], { type }));
      const link = document.createElement('a');
      link.href = url;
      link.download = `commander-activity.${format}`;
      link.click();
      URL.revokeObjectURL(url);
      status.textContent = `Exported ${entries.length} matching events.`;
    } catch (error) {
      status.textContent = error.message || 'Unable to export activity logs.';
      status.classList.add('status-error');
    }
  }

  Object.values(controls).forEach((control) => control.addEventListener('change', () => {
    page = 1;
    refresh();
  }));
  get('filter-clear').addEventListener('click', () => {
    controls.result.value = 'all';
    controls.action.value = 'all';
    controls.actor.value = '';
    controls.from.value = '';
    controls.to.value = '';
    page = 1;
    refresh();
  });
  get('refresh').addEventListener('click', refresh);
  get('page-prev').addEventListener('click', () => { if (page > 1) { page -= 1; refresh(); } });
  get('page-next').addEventListener('click', () => { if (page * Number(controls.size.value) < total) { page += 1; refresh(); } });
  get('export-json').addEventListener('click', () => exportLogs('json'));
  get('export-csv').addEventListener('click', () => exportLogs('csv'));

  document.getElementById('password-requests-refresh').addEventListener('click', loadRequests);
  document.getElementById('backup-status-refresh')?.addEventListener('click', loadBackupStatus);
  document.getElementById('database-usage-refresh').addEventListener('click', loadDatabaseUsage);
  document.getElementById('catalog-status-refresh').addEventListener('click', loadCatalogStatus);
  window.addEventListener('commander:auth', (event) => {
    const user = event.detail?.user || null;
    activeAdmin = user?.isAdmin ? user : null;
    document.getElementById('admin-overview-section').hidden = !activeAdmin;
    loadAccounts(user);
    loadRequests();
    loadBackupStatus();
    loadDatabaseUsage();
    loadCatalogStatus();
  });
  window.setInterval(() => {
    if (activeAdmin && document.visibilityState === 'visible') loadRequests();
  }, 30000);
  refresh();
}());
