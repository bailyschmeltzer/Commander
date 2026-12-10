// Shared page chrome: primary menu and commander identity display helpers.
// Classic script loaded before app.js; relies on pageSwitch* elements and other app.js globals at call time.
function getCurrentPageName() {
  const pathName = String(window.location.pathname || '').trim();
  const segments = pathName.split('/').filter(Boolean);
  return (segments[segments.length - 1] || 'index.html').toLowerCase();
}

function closePrimaryMenu() {
  if (!pageSwitch) {
    return;
  }

  pageSwitch.classList.remove('is-open');
  if (pageSwitchToggleButton) {
    pageSwitchToggleButton.setAttribute('aria-expanded', 'false');
  }
}

function togglePrimaryMenu(forceOpen) {
  if (!pageSwitch) {
    return;
  }

  const nextOpen = typeof forceOpen === 'boolean'
    ? forceOpen
    : !pageSwitch.classList.contains('is-open');
  pageSwitch.classList.toggle('is-open', nextOpen);
  if (pageSwitchToggleButton) {
    pageSwitchToggleButton.setAttribute('aria-expanded', String(nextOpen));
  }
}

function initializePrimaryMenu() {
  if (!pageSwitch || !pageSwitchToggleButton || !pageSwitchPanel) {
    return;
  }

  const pageSwitchGrid = pageSwitchPanel.querySelector('.page-switch-grid');
  if (pageSwitchGrid && !pageSwitchGrid.querySelector('.page-link[href="drafts.html"]')) {
    const draftsLink = document.createElement('a');
    draftsLink.href = 'drafts.html';
    draftsLink.className = 'page-link';
    draftsLink.textContent = 'Draft & Prerelease';
    pageSwitchGrid.insertBefore(draftsLink, pageSwitchGrid.querySelector('.page-link[href="keywords.html"]'));
  }

  const currentPageName = getCurrentPageName();
  Array.from(pageSwitchPanel.querySelectorAll('.page-link')).forEach((link) => {
    const href = String(link.getAttribute('href') || '').trim().toLowerCase();
    const isCurrent = href === currentPageName;
    link.classList.toggle('is-current', isCurrent);
    if (isCurrent) {
      link.setAttribute('aria-current', 'page');
    } else {
      link.removeAttribute('aria-current');
    }
  });

  pageSwitchToggleButton.addEventListener('click', () => {
    togglePrimaryMenu();
  });

  pageSwitchPanel.addEventListener('click', (event) => {
    if (event.target.closest('.page-link')) {
      closePrimaryMenu();
    }
  });

  updateAdminLogsShortcutVisibility();
}

function updateAdminLogsShortcutVisibility() {
  if (!pageSwitchPanel) {
    return;
  }

  let adminLinks = Array.from(pageSwitchPanel.querySelectorAll('.page-link')).filter((link) => {
    const rawHref = String(link.getAttribute('href') || '').trim().toLowerCase();
    return rawHref === 'admin-logs.html' || rawHref.endsWith('/admin-logs.html');
  });
  if (!adminLinks.length) {
    const pageSwitchGrid = pageSwitchPanel.querySelector('.page-switch-grid');
    if (!pageSwitchGrid) {
      return;
    }
    const adminLink = document.createElement('a');
    adminLink.href = 'admin-logs.html';
    adminLink.className = 'page-link';
    adminLink.textContent = 'Admin Logs';
    pageSwitchGrid.appendChild(adminLink);
    adminLinks = [adminLink];
  }

  const canViewShortcut = false;
  adminLinks.forEach((link) => {
    link.classList.toggle('admin-link-visible', canViewShortcut);
    link.hidden = !canViewShortcut;
    link.setAttribute('aria-hidden', canViewShortcut ? 'false' : 'true');
    if (canViewShortcut) {
      link.removeAttribute('tabindex');
    } else {
      link.setAttribute('tabindex', '-1');
    }
  });
}

function getCommanderIdentityLabel(identity) {
  if (identity === 'c') {
    return 'Colorless';
  }

  const codes = new Set(String(identity || '').toUpperCase().split(''));
  return COMMANDER_BUILDER_COLOR_OPTIONS
    .filter(({ code }) => codes.has(code))
    .map(({ label }) => label)
    .join(' / ');
}

function getCachedCommanderCardByName(name) {
  const normalizedName = String(name || '').trim();
  const normalizedKey = getIdentityKey(normalizedName);
  if (!normalizedKey) {
    return null;
  }

  const cachedCard = deckBuilderCardCache.get(normalizedName.toLowerCase());
  if (cachedCard) {
    return cachedCard;
  }

  const savedDeckMatch = loadDecks().find((deck) => getIdentityKey(deck?.commander?.name || '') === normalizedKey);
  return savedDeckMatch?.commander || null;
}

function getCommanderIdentitySymbols(name, cardOverride = null) {
  const card = cardOverride || getCachedCommanderCardByName(name);
  if (!card) {
    return null;
  }

  const identity = Array.from(getCardEffectiveColorIdentity(card));
  const orderedIdentity = ['W', 'U', 'B', 'R', 'G'].filter((color) => identity.includes(color));
  return orderedIdentity.length ? orderedIdentity : ['C'];
}

function buildCommanderIdentityPips(name, cardOverride = null) {
  const identitySymbols = getCommanderIdentitySymbols(name, cardOverride);
  if (!identitySymbols) {
    return '';
  }

  return `<span class="commander-identity-pips" aria-label="Color identity ${identitySymbols.map((symbol) => COLOR_LETTER_NAMES[symbol] || 'Colorless').join(', ')}">${identitySymbols.map((symbol) => `<span class="commander-identity-pip commander-identity-pip--${symbol.toLowerCase()}" title="${escapeHtml(COLOR_LETTER_NAMES[symbol] || 'Colorless')}">${escapeHtml(symbol)}</span>`).join('')}</span>`;
}

function buildCommanderDisplayHtml(name, contentHtml, cardOverride = null) {
  const displayName = String(name || '').trim();
  if (!displayName) {
    return '—';
  }

  return `<span class="commander-identity-display">${contentHtml}${buildCommanderIdentityPips(displayName, cardOverride)}</span>`;
}

function buildCommanderTextHtml(name, cardOverride = null) {
  const displayName = String(name || '').trim();
  if (!displayName) {
    return '—';
  }

  return buildCommanderDisplayHtml(displayName, escapeHtml(displayName), cardOverride);
}

let commanderDeckKeys = null;

// Fetched on every page load so a commander links as soon as a deck is built.
async function loadCommanderDeckKeys() {
  try {
    const response = await fetch('/api/decks', { credentials: 'same-origin', cache: 'no-store' });
    const body = await response.json();
    if (!response.ok || !Array.isArray(body?.decks)) return;
    commanderDeckKeys = new Set(body.decks
      .flatMap((deck) => [deck.commander?.name, deck.secondCommanderName])
      .filter(Boolean)
      .map((name) => getIdentityKey(name)));
  } catch (error) {
    // Keep the previous state; links stay available when deck data cannot be checked.
  }
}

function buildCommanderDeckLink(name) {
  const displayName = String(name || '').trim();
  if (!displayName) return '—';
  if (commanderDeckKeys && !commanderDeckKeys.has(getIdentityKey(displayName))) return escapeHtml(displayName);
  const query = new URLSearchParams({ commander: displayName });
  return `<a class="history-drilldown-link" href="decklists.html?${escapeHtml(query)}">${escapeHtml(displayName)}</a>`;
}
