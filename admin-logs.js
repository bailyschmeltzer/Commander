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
      'game-players': 'No player was entered for the game.',
      'commander-validation': 'A commander entry did not pass validation.',
      'game-validation': 'Game details did not pass validation. Check players, places, turns, and kills.',
      'live-validation': 'The live game setup did not pass validation.',
      'draft-validation': 'The draft player, set, record, or placement was invalid.',
      'record-validation': 'The record needs a title.',
      connection: 'The browser could not complete the request. The service, network, or browser connection may be unavailable.',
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
        'deck-editor': 'Deck editor', 'card-search': 'Card search', drafts: 'Drafts',
        'commander-builder': 'Commander builder',
      };
      if (metadata.target) append(`Location: ${targets[metadata.target] || 'Unknown service'}`);
      if (metadata.status) append(`HTTP status: ${metadata.status}`);
      if (metadata.field) append(`Field: ${metadata.field}`);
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

  document.getElementById('sync-debug-status').textContent = 'Sync debug logs are unavailable until sync is rebuilt.';
  document.getElementById('sync-debug-clear').disabled = true;
  refresh();
}());
