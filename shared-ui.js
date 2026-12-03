// Shared sortable-table and responsive-table helpers. Classic script loaded before app.js;
// relies on tableSortState, loadGames and escapeHtml defined in app.js.
function getTableSort(tableKey, fallbackColumn, fallbackDescending) {
  const state = tableSortState[tableKey];
  if (!state) {
    return { column: fallbackColumn, descending: fallbackDescending };
  }

  if (!state.column) {
    state.column = fallbackColumn;
  }

  if (typeof state.descending !== 'boolean') {
    state.descending = fallbackDescending;
  }

  return state;
}

function compareTextValues(a, b) {
  return String(a || '').localeCompare(String(b || ''), undefined, { numeric: true, sensitivity: 'base' });
}

function compareNumberValues(a, b) {
  const first = Number.isFinite(a) ? a : Number.NEGATIVE_INFINITY;
  const second = Number.isFinite(b) ? b : Number.NEGATIVE_INFINITY;
  return first - second;
}

function compareDateValues(a, b) {
  return compareTextValues(a || '', b || '');
}

function finalizeSortResult(result, descending) {
  return descending ? -result : result;
}

function getSortableTableHeaders(table) {
  return Array.from(table?.querySelectorAll('.sortable-header') || []);
}

function ensureMobileSortControls(table) {
  const tableKey = table?.dataset.sortTable;
  const wrapper = table?.closest('.player-table-wrapper');
  const headers = getSortableTableHeaders(table);
  if (!tableKey || !wrapper || !headers.length) {
    return null;
  }

  let controls = wrapper.querySelector(`.mobile-sort-controls[data-sort-table="${tableKey}"]`);
  if (!controls) {
    controls = document.createElement('div');
    controls.className = 'mobile-sort-controls';
    controls.dataset.sortTable = tableKey;
    controls.innerHTML = `
      <label class="mobile-sort-field">
        <span class="mobile-sort-label">Sort by</span>
        <select class="mobile-sort-select"></select>
      </label>
      <button type="button" class="secondary-button mobile-sort-direction"></button>
    `;

    const select = controls.querySelector('.mobile-sort-select');
    const directionButton = controls.querySelector('.mobile-sort-direction');

    select?.addEventListener('change', (event) => {
      const column = event.target.value;
      if (!column) {
        return;
      }

      const state = tableSortState[tableKey];
      if (!state) {
        return;
      }

      state.column = column;
      state.descending = getTableSortDefaultDescending(tableKey, column);
      rerenderSortedTable(tableKey);
    });

    directionButton?.addEventListener('click', () => {
      const state = tableSortState[tableKey];
      if (!state) {
        return;
      }

      state.descending = !state.descending;
      rerenderSortedTable(tableKey);
    });

    wrapper.insertBefore(controls, table);
  }

  const select = controls.querySelector('.mobile-sort-select');
  const state = tableSortState[tableKey];
  if (select && state) {
    select.innerHTML = headers
      .map((header) => {
        const column = header.dataset.column || '';
        const label = header.textContent.replace(/▲|▼/g, '').trim();
        const selected = state.column === column ? ' selected' : '';
        return `<option value="${escapeHtml(column)}"${selected}>${escapeHtml(label)}</option>`;
      })
      .join('');
    select.value = state.column;
  }

  return controls;
}

function updateMobileSortControls(tableKey) {
  const table = document.querySelector(`[data-sort-table="${tableKey}"]`);
  const controls = table ? ensureMobileSortControls(table) : null;
  const state = tableSortState[tableKey];
  if (!controls || !state) {
    return;
  }

  const directionButton = controls.querySelector('.mobile-sort-direction');
  const select = controls.querySelector('.mobile-sort-select');
  if (select) {
    select.value = state.column;
  }

  if (directionButton) {
    directionButton.textContent = state.descending ? 'Descending' : 'Ascending';
    directionButton.setAttribute('aria-label', `${state.descending ? 'Descending' : 'Ascending'} sort order`);
  }
}

function initializeMobileSortControls() {
  document.querySelectorAll('[data-sort-table]').forEach((table) => {
    ensureMobileSortControls(table);
    updateMobileSortControls(table.dataset.sortTable || '');
  });
}

function updateSortableTableIndicators(tableKey) {
  const state = tableSortState[tableKey];
  const headers = document.querySelectorAll(`[data-sort-table="${tableKey}"] .sortable-header`);
  headers.forEach((header) => {
    const column = header.dataset.column;
    const indicator = header.querySelector('.sort-indicator');
    const isActive = Boolean(state) && column === state.column;

    header.setAttribute('aria-sort', isActive ? (state.descending ? 'descending' : 'ascending') : 'none');

    if (!indicator) {
      return;
    }

    if (isActive) {
      indicator.textContent = state.descending ? ' ▼' : ' ▲';
      indicator.style.opacity = '1';
    } else {
      indicator.textContent = '';
      indicator.style.opacity = '0.3';
    }
  });

  updateMobileSortControls(tableKey);
}

function toggleTableSort(tableKey, column, fallbackDescending = true) {
  const state = getTableSort(tableKey, column, fallbackDescending);
  if (state.column === column) {
    state.descending = !state.descending;
  } else {
    state.column = column;
    state.descending = fallbackDescending;
  }
}

function getTableSortDefaultDescending(tableKey, column) {
  const ascendingColumns = new Set([
    'rank',
    'player',
    'commander',
    'favoriteCommander',
    'bestDeck',
    'nemesis',
    'victim',
    'owner',
    'url',
    'avgPlace',
  ]);

  if (column === 'lastWin') {
    return true;
  }

  return !ascendingColumns.has(column);
}

function rerenderSortedTable(tableKey) {
  if (tableKey === 'playerStats') {
    window.CommanderPlayerStats?.render();
    return;
  }
  if (['rankingsMain', 'recentPlayerTrends', 'recentCommanderTrends', 'playerStreaks', 'commanderStreaks'].includes(tableKey)) {
    window.CommanderRankings?.render();
    return;
  }
  const games = loadGames();
  switch (tableKey) {
    case 'commanderStats':
      window.CommanderStats?.render(games);
      break;
    default:
      break;
  }

  applyResponsiveTableLabels();
}

function applyResponsiveTableLabels() {
  const tables = document.querySelectorAll('.player-table, .history-game-table');

  tables.forEach((table) => {
    const headers = Array.from(table.querySelectorAll('thead th')).map((header) => header.textContent.trim());
    if (!headers.length) {
      return;
    }

    table.querySelectorAll('tbody tr').forEach((row) => {
      const cells = Array.from(row.children).filter((cell) => cell.tagName === 'TD');
      cells.forEach((cell, index) => {
        const label = headers[index] || '';
        if (label) {
          cell.dataset.label = label;
        }
      });
    });
  });
}

let activeTableColumnResize = null;

function resetTableColumnWidths(table) {
  if (!table) {
    return;
  }

  table.querySelectorAll('th, td').forEach((cell) => {
    cell.style.width = '';
    cell.style.minWidth = '';
  });
  table.querySelectorAll('.table-column-resize-handle').forEach((handle) => {
    handle.remove();
  });
}

function initializeTableColumnResizers() {
  document.querySelectorAll('.player-table').forEach((table) => {
    resetTableColumnWidths(table);

    const headers = Array.from(table.querySelectorAll(':scope > thead > tr:first-child > th'));
    if (!headers.length) {
      return;
    }

    headers.forEach((header, index) => {
      if (index === headers.length - 1) {
        return;
      }

      const handle = document.createElement('span');
      handle.className = 'table-column-resize-handle';
      handle.setAttribute('role', 'separator');
      handle.setAttribute('aria-label', `Resize ${header.textContent.trim()} column`);
      handle.addEventListener('mousedown', (event) => {
        event.preventDefault();
        event.stopPropagation();
        const tableRect = table.getBoundingClientRect();
        activeTableColumnResize = {
          table,
          index,
          startX: event.clientX,
          startWidth: header.getBoundingClientRect().width,
          tableLeft: tableRect.left,
        };
        document.body.classList.add('is-resizing-table-column');
      });
      handle.addEventListener('click', (event) => {
        event.preventDefault();
        event.stopPropagation();
      });
      header.appendChild(handle);
    });
  });
}

document.addEventListener('mousemove', (event) => {
  if (!activeTableColumnResize) {
    return;
  }

  const { table, index, startX, startWidth } = activeTableColumnResize;
  const tableWidth = table.getBoundingClientRect().width;
  const nextWidth = Math.max(64, startWidth + (event.clientX - startX));
  const cells = table.querySelectorAll(`tr > :nth-child(${index + 1})`);
  cells.forEach((cell) => {
    const width = `${Math.min(nextWidth, Math.max(64, tableWidth - 64))}px`;
    cell.style.setProperty('width', width, 'important');
    cell.style.setProperty('min-width', width, 'important');
  });
});

document.addEventListener('mouseup', () => {
  if (!activeTableColumnResize) {
    return;
  }
  activeTableColumnResize = null;
  document.body.classList.remove('is-resizing-table-column');
});

function handleSortableHeaderClick(event) {
  const header = event.target.closest('.sortable-header');
  if (!header) {
    return;
  }

  const table = header.closest('[data-sort-table]');
  const tableKey = table?.dataset.sortTable;
  const column = header.dataset.column;
  if (!tableKey || !column) {
    return;
  }

  toggleTableSort(tableKey, column, getTableSortDefaultDescending(tableKey, column));
  rerenderSortedTable(tableKey);
}

function handleSortableHeaderKeydown(event) {
  if (event.key !== 'Enter' && event.key !== ' ') {
    return;
  }

  event.preventDefault();
  handleSortableHeaderClick(event);
}
