// Shared lookup dropdown helpers (combobox menus and mobile native pickers).
// Classic script loaded before app.js; relies on knownPlayers, knownCommanders and other app.js globals at call time.
function buildDatalistOptions(element, values) {
  if (!element) {
    return;
  }

  const normalized = getLookupDisplayValues(values);
  element.innerHTML = normalized
    .map((value) => `<option value="${escapeHtml(value)}"></option>`)
    .join('');
}

function getUsedPlayersInTable(tableBody, excludeRow) {
  if (!tableBody) return new Set();
  const used = new Set();
  Array.from(tableBody.querySelectorAll('tr')).forEach((row) => {
    if (row === excludeRow) return;
    const input = row.querySelector('input[name="player"]');
    const val = getIdentityKey(input?.value || '');
    if (val) used.add(val);
  });
  return used;
}

function populateRowSelectors(row) {
  if (!row) {
    return;
  }

  const tableBody = row.closest('tbody');
  const isLiveSetupRow = tableBody?.id === 'live-game-player-body';
  const usedPlayers = getUsedPlayersInTable(tableBody, row);
  const availablePlayers = usedPlayers.size
    ? knownPlayers.filter((p) => !usedPlayers.has(getIdentityKey(p)))
    : knownPlayers;
  const availableCommanders = isLiveSetupRow ? getLiveCommanderOptionValues() : knownCommanders;

  const playerMenu = row.querySelector('.player-dropdown-menu');
  const commanderMenu = row.querySelector('.commander-dropdown-menu');

  if (playerMenu) {
    buildDropdownMenu(playerMenu, availablePlayers);
  }

  if (commanderMenu) {
    buildDropdownMenu(commanderMenu, availableCommanders);
  }
}

function buildDropdownMenu(menuElement, values) {
  if (!menuElement) {
    return;
  }
  
  const normalized = getLookupDisplayValues(values);
  if (!normalized.length) {
    menuElement.innerHTML = '<div class="dropdown-empty">No saved options yet</div>';
    syncMobileLookupSelect(menuElement.closest('.combined-input-wrapper'));
    return;
  }

  menuElement.innerHTML = normalized
    .map((value) => `<div class="dropdown-item" data-value="${escapeHtml(value)}">${escapeHtml(value)}</div>`)
    .join('');

  syncMobileLookupSelect(menuElement.closest('.combined-input-wrapper'));
}

function isMobileDropdownMode() {
  return window.matchMedia('(max-width: 900px)').matches;
}

function syncMobileLookupSelect(wrapper) {
  if (!wrapper) {
    return;
  }

  const menu = wrapper.querySelector('.dropdown-menu');
  if (!menu) {
    return;
  }

  let mobileSelect = wrapper.querySelector('.mobile-native-picker');
  if (!mobileSelect) {
    mobileSelect = document.createElement('select');
    mobileSelect.className = 'mobile-native-picker';
    mobileSelect.setAttribute('aria-label', 'Choose saved option');
    mobileSelect.tabIndex = -1;

    mobileSelect.addEventListener('change', () => {
      if (mobileSelect.value) {
        applyLookupSelection(wrapper, mobileSelect.value);
      }
      mobileSelect.selectedIndex = 0;
    });

    wrapper.appendChild(mobileSelect);
  }

  const optionValues = getLookupDisplayValues(
    Array.from(menu.querySelectorAll('.dropdown-item')).map((item) => item.dataset.value || '').filter(Boolean),
  );

  const previousValue = mobileSelect.value;
  mobileSelect.innerHTML = [
    `<option value="">${optionValues.length ? 'Choose saved option' : 'No saved options yet'}</option>`,
    ...optionValues.map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`),
  ].join('');
  mobileSelect.disabled = optionValues.length === 0;
  if (previousValue && optionValues.includes(previousValue)) {
    mobileSelect.value = previousValue;
  }
}

function openLookupOptions(wrapper) {
  if (!wrapper) {
    return;
  }

  if (isMobileDropdownMode()) {
    const mobileSelect = wrapper.querySelector('.mobile-native-picker');
    if (mobileSelect && !mobileSelect.disabled && typeof mobileSelect.showPicker === 'function') {
      mobileSelect.showPicker();
      return;
    }
  }

  toggleLookupMenu(wrapper);
}

function closeAllDropdownMenus(exceptMenu = null) {
  document.querySelectorAll('.dropdown-menu.active').forEach((activeMenu) => {
    if (activeMenu !== exceptMenu) {
      activeMenu.classList.remove('active');
      activeMenu.closest('.combined-input-wrapper')?.classList.remove('dropdown-open');
    }
  });
  updateDropdownLayeringState();
}

function toggleLookupMenu(wrapper) {
  if (!wrapper) {
    return;
  }

  const menu = wrapper.querySelector('.dropdown-menu');
  if (!menu) {
    return;
  }

  const shouldOpen = !menu.classList.contains('active');
  closeAllDropdownMenus(menu);
  menu.classList.toggle('active', shouldOpen);
  wrapper.classList.toggle('dropdown-open', shouldOpen);
  updateDropdownLayeringState();
}

function applyLookupSelection(wrapper, value) {
  if (!wrapper) {
    return;
  }

  const input = wrapper.querySelector('.lookup-input');
  const menu = wrapper.querySelector('.dropdown-menu');
  if (!input) {
    return;
  }

  input.value = value || '';
  input.dispatchEvent(new Event('input', { bubbles: true }));
  input.dispatchEvent(new Event('change', { bubbles: true }));

  if (menu) {
    menu.classList.remove('active');
  }
  wrapper.classList.remove('dropdown-open');

  input.focus();
  updateDropdownLayeringState();
}

function attachLookupWrapperHandlers(scope = document) {
  scope.querySelectorAll('.combined-input-wrapper').forEach((wrapper) => {
    if (wrapper.dataset.dropdownHandlersAttached) {
      return;
    }

    const button = wrapper.querySelector('.dropdown-button');
    const menu = wrapper.querySelector('.dropdown-menu');
    const input = wrapper.querySelector('.lookup-input');
    if (!button || !menu || !input) {
      return;
    }

    wrapper.dataset.dropdownHandlersAttached = 'true';

    syncMobileLookupSelect(wrapper);

    input.addEventListener('click', (event) => {
      event.stopPropagation();
      openLookupOptions(wrapper);
    });

    button.addEventListener('click', (event) => {
      event.preventDefault();
      event.stopPropagation();
      openLookupOptions(wrapper);
    });

    input.addEventListener('blur', async () => {
      if (input.name === 'commander') {
        const canonicalValue = await canonicalizeCommanderInputValue(input.value);
        if (canonicalValue && canonicalValue !== input.value.trim()) {
          input.value = canonicalValue;
          input.dispatchEvent(new Event('input', { bubbles: true }));
        }
      }
      // When a player field loses focus, refresh sibling rows so they exclude this player.
      if (input.name === 'player') {
        const tableBody = wrapper.closest('tbody');
        const currentRow = wrapper.closest('tr');
        if (tableBody) {
          Array.from(tableBody.querySelectorAll('tr')).forEach((siblingRow) => {
            if (siblingRow !== currentRow) populateRowSelectors(siblingRow);
          });
        }
      }
    });

    menu.addEventListener('mousedown', (event) => {
      event.preventDefault();
    });

    menu.addEventListener('click', (event) => {
      const item = event.target.closest('.dropdown-item');
      if (!item) {
        return;
      }

      event.preventDefault();
      event.stopPropagation();
      applyLookupSelection(wrapper, item.dataset.value || '');

      // If this was a player selection, refresh sibling rows to exclude the chosen player.
      if (input.name === 'player') {
        const tableBody = wrapper.closest('tbody');
        const currentRow = wrapper.closest('tr');
        if (tableBody) {
          Array.from(tableBody.querySelectorAll('tr')).forEach((siblingRow) => {
            if (siblingRow !== currentRow) populateRowSelectors(siblingRow);
          });
        }
      }
    });
  });
}

function updateDropdownLayeringState() {
  const hasActiveDropdown = document.querySelector('.dropdown-menu.active');
  document.querySelectorAll('.player-table-wrapper').forEach((wrapper) => {
    wrapper.classList.toggle('dropdown-open', Boolean(hasActiveDropdown));
  });
}

// Global outside-click handler — registered once
document.addEventListener('click', (e) => {
  if (!e.target.closest('.combined-input-wrapper')) {
    closeAllDropdownMenus();
  }
});

function refreshRowSelectors() {
  Array.from(document.querySelectorAll('tr')).forEach((row) => {
    populateRowSelectors(row);
    attachLookupWrapperHandlers(row);
  });
}
