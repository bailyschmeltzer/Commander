(function () {
  const form = document.getElementById('records-form');
  const body = document.getElementById('records-table-body');
  const customForm = document.getElementById('custom-record-form');
  const statusLine = document.getElementById('records-status');
  const playerList = document.getElementById('player-list');
  const commanderList = document.getElementById('commander-list');
  const saveButton = form?.querySelector('button[type="submit"]');
  const customButton = customForm?.querySelector('button[type="submit"]');
  const FIELDS = ['value', 'holder', 'commander', 'date', 'notes'];

  let user;
  let loaded = new Map();
  let requestId = 0;

  function esc(value) {
    return String(value ?? '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function setStatus(message, isError) {
    if (!statusLine) return;
    statusLine.textContent = message;
    statusLine.classList.toggle('status-error', Boolean(isError));
    statusLine.classList.toggle('status-muted', !isError);
  }

  function setBusy(busy) {
    [saveButton, customButton].forEach((button) => { if (button) button.disabled = busy || !user; });
  }

  async function requestJson(url, options = {}) {
    const response = await fetch(url, {
      credentials: 'same-origin',
      cache: 'no-store',
      ...options,
      headers: { Accept: 'application/json', ...(options.body ? { 'Content-Type': 'application/json' } : {}) },
    });
    const data = await response.json().catch(() => ({}));
    if (response.status === 401) throw new Error('Log in to use Pod Records.');
    if (!response.ok) throw new Error(data.error || `Request failed (${response.status}).`);
    return data;
  }

  function fillList(list, values) {
    if (list) list.innerHTML = values.map((value) => `<option value="${esc(value)}"></option>`).join('');
  }

  function renderRows(records) {
    loaded = new Map(records.map((record) => [record.id, record]));
    body.innerHTML = records.map((record) => `
      <tr data-record-id="${esc(record.id)}">
        <td class="record-title-cell"><strong>${esc(record.title)}</strong></td>
        <td class="record-value-cell"><input type="text" name="value" inputmode="decimal" value="${esc(record.value)}" placeholder="Record" /></td>
        <td class="record-unit-cell"><span class="record-unit-badge">${esc(record.unit || 'open')}</span></td>
        <td><input type="text" name="holder" list="player-list" value="${esc(record.holder)}" placeholder="Player" autocomplete="off" /></td>
        <td class="record-commander-cell"><input type="text" name="commander" list="commander-list" value="${esc(record.commander)}" placeholder="Commander or deck" autocomplete="off" /></td>
        <td><input type="date" name="date" value="${esc(record.date)}" /></td>
        <td><textarea name="notes" rows="2" placeholder="How it happened, matchup, table notes...">${esc(record.notes)}</textarea></td>
      </tr>`).join('');
  }

  async function load() {
    const current = ++requestId;
    if (!body) return;
    setBusy(true);
    setStatus('Loading records...');
    try {
      const [records, options] = await Promise.all([requestJson('/api/records'), requestJson('/api/games/options')]);
      if (current !== requestId) return;
      renderRows(records.records || []);
      fillList(playerList, options.players || []);
      fillList(commanderList, options.commanders || []);
      setStatus('Records are computed from saved games and any values you enter by hand.');
    } catch (error) {
      if (current !== requestId) return;
      body.innerHTML = '';
      setStatus(error.message, true);
    } finally {
      if (current === requestId) setBusy(false);
    }
  }

  function readRow(row) {
    const values = { id: row.dataset.recordId };
    FIELDS.forEach((field) => { values[field] = (row.querySelector(`[name="${field}"]`)?.value || '').trim(); });
    return values;
  }

  async function saveChanges(event) {
    event.preventDefault();
    const changed = [...body.querySelectorAll('tr[data-record-id]')].map(readRow).filter((values) => {
      const original = loaded.get(values.id);
      return original && FIELDS.some((field) => values[field] !== (original[field] || ''));
    });
    if (!changed.length) {
      setStatus('No changes to save.');
      return;
    }
    setBusy(true);
    try {
      for (const values of changed) {
        await requestJson('/api/records', { method: 'PUT', body: JSON.stringify(values) });
      }
      await load();
      setStatus(`Saved ${changed.length} record${changed.length === 1 ? '' : 's'}.`);
    } catch (error) {
      setStatus(error.message, true);
      setBusy(false);
    }
  }

  async function addCustom(event) {
    event.preventDefault();
    const read = (id) => (document.getElementById(id)?.value || '').trim();
    const title = read('custom-record-title');
    if (!title) {
      setStatus('Please enter a title for the custom record.', true);
      return;
    }
    setBusy(true);
    try {
      await requestJson('/api/records', {
        method: 'POST',
        body: JSON.stringify({
          title,
          unit: read('custom-record-unit'),
          value: read('custom-record-value'),
          holder: read('custom-record-holder'),
          commander: read('custom-record-commander'),
          date: read('custom-record-date'),
          notes: read('custom-record-notes'),
        }),
      });
      customForm.reset();
      await load();
      setStatus(`Added "${title}".`);
    } catch (error) {
      setStatus(error.message, true);
      setBusy(false);
    }
  }

  form?.addEventListener('submit', saveChanges);
  customForm?.addEventListener('submit', addCustom);
  window.addEventListener('commander:auth', (event) => {
    const next = event.detail?.user || null;
    if ((next?.username || null) === (user?.username || null) && user !== undefined) return;
    user = next;
    if (!user) {
      requestId += 1;
      if (body) body.innerHTML = '';
      setBusy(true);
      setStatus('Log in to view and edit Pod Records.');
      return;
    }
    load();
  });

  if (body) {
    setBusy(true);
    setStatus('Checking login...');
  }

  window.CommanderRecords = { hasView: () => Boolean(body || form) };
})();
