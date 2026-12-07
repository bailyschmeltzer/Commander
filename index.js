(function () {
  const form = document.getElementById('game-form');
  if (!form) return;
  const dateInput = document.getElementById('game-date');
  const notesInput = document.getElementById('game-notes');
  const firstBloodPlayerInput = document.getElementById('game-first-blood-player');
  const firstBloodTurnInput = document.getElementById('game-first-blood-turn');
  const winningTurnInput = document.getElementById('game-winning-turn');
  const playerRows = document.getElementById('player-table-body');
  let playerOptions = [];
  let commanderOptions = [];
  const submitButton = form.querySelector('button[type="submit"]');
  const statusLine = document.getElementById('game-status');
  const MIN_ROWS = 2;
  const DEFAULT_ROWS = 4;
  const MAX_ROWS = 12;
  let user;
  const initialEditId = new URLSearchParams(window.location.search).get('editId') || null;
  let editingGameId = initialEditId;
  let existingGameId = initialEditId;
  let editRevision = null;

  function escape(value) {
    return String(value ?? '').replace(/[&<>"']/g, (char) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[char]);
  }

  function setStatus(message, kind = 'muted') {
    if (!statusLine) return;
    statusLine.textContent = message;
    statusLine.className = `sync-status status-${kind}`;
  }

  function setBusy(busy) {
    if (submitButton) submitButton.disabled = busy || !user || Boolean(existingGameId && !editRevision);
  }

  function createRow(data = {}) {
    const row = document.createElement('tr');
    const killed = Array.isArray(data.killed) ? data.killed.join(', ') : '';
    const attrs = 'autocomplete="off" autocapitalize="none" autocorrect="off" spellcheck="false" data-lpignore="true" data-1p-ignore="true"';
    row.innerHTML = `
      <td><input type="text" name="player" placeholder="Player" value="${escape(data.player)}" ${attrs} /></td>
      <td><input type="text" name="commander" placeholder="Commander" value="${escape(data.commander)}" ${attrs} /></td>
      <td><input type="number" name="place" min="1" step="1" value="${escape(data.place)}" placeholder="Place" /></td>
      <td><input type="number" name="kills" min="0" step="1" value="${escape(data.kills ?? 0)}" placeholder="Kills" /></td>
      <td><input type="number" name="turnKilled" min="1" step="1" value="${escape(data.turnKilled)}" placeholder="Turn" /></td>
      <td><textarea name="killed" placeholder="Killed">${escape(killed)}</textarea></td>
    `;
    window.CommanderLookupMenu?.attach(row.querySelector('[name="player"]'), () => playerOptions);
    window.CommanderLookupMenu?.attach(row.querySelector('[name="commander"]'), () => commanderOptions);
    return row;
  }

  function setRows(rows) {
    playerRows.innerHTML = '';
    const list = rows.length ? rows : Array.from({ length: DEFAULT_ROWS }, () => ({}));
    list.forEach((row) => playerRows.appendChild(createRow(row)));
  }

  function readRows() {
    return Array.from(playerRows.querySelectorAll('tr')).map((row) => ({
      player: row.querySelector('[name="player"]').value,
      commander: row.querySelector('[name="commander"]').value,
      place: row.querySelector('[name="place"]').value,
      kills: row.querySelector('[name="kills"]').value,
      turnKilled: row.querySelector('[name="turnKilled"]').value,
      killed: row.querySelector('[name="killed"]').value.split(/[,\n]/).map((name) => name.trim()).filter(Boolean),
    })).filter((row) => row.player.trim());
  }

  function rowsFromGame(game) {
    const finishOrder = Array.isArray(game.finishOrder) ? game.finishOrder : [];
    if (Array.isArray(game.playerRows) && game.playerRows.length) return game.playerRows;
    const entries = Array.isArray(game.playerCommanders) && game.playerCommanders.length
      ? game.playerCommanders
      : (game.players || []).map((player) => ({ player }));
    return entries.map((entry) => ({ ...entry, place: finishOrder.indexOf(entry.player) + 1 || '' }));
  }

  function today() {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  }

  function resetForm() {
    form.reset();
    dateInput.value = today();
    setRows([]);
    editingGameId = null;
    existingGameId = null;
    editRevision = null;
    submitButton.textContent = 'Save game';
  }

  function advisories(rows, firstBloodPlayer, winningTurn) {
    const notes = [];
    if (!firstBloodPlayer) notes.push('No first blood was entered for this game.');
    if (!winningTurn) notes.push('No ending turn was entered for this game.');
    if (rows.length >= 3 && rows.every((row) => Number(row.kills || 0) === 0)) notes.push('No kill credit was recorded for any elimination.');
    return notes;
  }

  async function loadOptions() {
    try {
      const response = await fetch('/api/games/options', { credentials: 'same-origin', cache: 'no-store' });
      if (!response.ok) return;
      const options = await response.json();
      playerOptions = options.players || [];
      commanderOptions = options.commanders || [];
    } catch {
      // Suggestions are optional; typing still works.
    }
  }

  async function loadEditGame() {
    setStatus('Loading game...');
    try {
      const response = await fetch(`/api/games/detail?id=${encodeURIComponent(editingGameId)}`, { credentials: 'same-origin', cache: 'no-store' });
      if (!response.ok) throw new Error('missing');
      const game = await response.json();
      if (typeof game.editRevision !== 'string' || !/^[a-f0-9]{64}$/.test(game.editRevision)) throw new Error('Invalid game revision.');
      editRevision = game.editRevision;
      dateInput.value = game.date || today();
      notesInput.value = game.notes || '';
      firstBloodPlayerInput.value = game.liveSummary?.firstBlood?.actorPlayer || '';
      firstBloodTurnInput.value = game.liveSummary?.firstBlood?.turnNumber || '';
      winningTurnInput.value = game.liveSummary?.turnNumber || '';
      setRows(rowsFromGame(game));
      submitButton.textContent = 'Save changes';
      setStatus(game.result === 'draw' ? 'Editing a drawn game. Tied players share first place.' : 'Editing a saved game.');
      setBusy(false);
    } catch {
      setStatus('That game could not be loaded. Reload the page before editing.', 'error');
    }
  }

  async function save(event) {
    event.preventDefault();
    if (!user) return;
    if (existingGameId && !editRevision) {
      setStatus('Reload this game before saving changes.', 'error');
      return;
    }
    const rows = readRows();
    const firstBloodPlayer = firstBloodPlayerInput.value.trim();
    const winningTurn = winningTurnInput.value.trim();
    const notes = advisories(rows, firstBloodPlayer, winningTurn);
    if (notes.length >= 1 && rows.length >= MIN_ROWS && typeof promptLiveConfirm === 'function'
      && !await promptLiveConfirm(`This game may be incomplete: ${notes.join(' ')} Save it anyway?`, { title: 'Save unusual game?', confirmLabel: 'Save game' })) return;
    setBusy(true);
    setStatus('Saving...');
    try {
      const response = await fetch('/api/games', {
        method: existingGameId ? 'PUT' : 'POST',
        credentials: 'same-origin',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          id: existingGameId || undefined,
          editRevision: existingGameId ? editRevision : undefined,
          date: dateInput.value,
          firstBloodPlayer,
          firstBloodTurn: firstBloodTurnInput.value,
          winningTurn,
          notes: notesInput.value,
          rows,
        }),
      });
      const result = await response.json().catch(() => ({}));
      if (!response.ok) {
        setStatus(result.error || 'The game could not be saved.', 'error');
        return;
      }
      const wasEdit = Boolean(existingGameId);
      if (wasEdit) window.history.replaceState(null, '', window.location.pathname);
      resetForm();
      setStatus(wasEdit ? 'Changes saved.' : 'Game saved. It now appears in Full History.', 'success');
      loadOptions();
    } catch {
      setStatus('The game could not be saved. Check your connection and try again.', 'error');
    } finally {
      setBusy(false);
    }
  }

  document.getElementById('add-player-row')?.addEventListener('click', () => {
    if (playerRows.children.length < MAX_ROWS) playerRows.appendChild(createRow());
  });
  document.getElementById('remove-player-row')?.addEventListener('click', () => {
    if (playerRows.children.length > MIN_ROWS) playerRows.lastElementChild.remove();
  });
  window.CommanderLookupMenu?.attach(firstBloodPlayerInput, () => playerOptions);
  form.addEventListener('submit', save);

  window.addEventListener('commander:auth', (event) => {
    const next = event.detail?.user || null;
    if ((next?.username || null) === (user?.username || null) && user !== undefined) return;
    user = next;
    setBusy(false);
    if (!user) {
      setStatus('Sign in to record games.');
      return;
    }
    setStatus('');
    loadOptions();
    if (editingGameId) loadEditGame();
  });

  window.CommanderGameTracker = { hasView: () => true };
  resetForm();
  editingGameId = initialEditId;
  existingGameId = initialEditId;
  setBusy(true);
  setStatus('Checking login...');
})();
