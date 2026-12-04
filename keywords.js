(function () {
  const CATEGORY_LABELS = {
    ability: 'Keyword Ability',
    action: 'Keyword Action',
    word: 'Ability Word',
    jargon: 'Common Term',
  };
  const REMINDER_CONCURRENCY = 3;

  let allKeywords = [];
  let activeCategory = 'all';
  let searchQuery = '';
  let reminderObserver = null;
  let signedIn = false;
  let activeReminderLoads = 0;
  const reminderQueue = [];
  const reminderCache = new Map();
  const keywordsWithoutReminder = new Set();
  const grid = document.getElementById('keyword-grid');
  const status = document.getElementById('keyword-status');
  const search = document.getElementById('keyword-search');

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function titleCase(key) {
    return key.charAt(0).toUpperCase() + key.slice(1);
  }

  function fetchReminder(name) {
    const key = name.toLowerCase();
    if (!reminderCache.has(key)) {
      const request = fetch(`/api/keywords/reminder?name=${encodeURIComponent(name)}`, { credentials: 'same-origin' })
        .then((response) => {
          if (!response.ok) throw new Error('Reminder unavailable.');
          return response.json();
        })
        .then((body) => String(body.reminder || ''));
      request.catch(() => reminderCache.delete(key));
      reminderCache.set(key, request);
    }
    return reminderCache.get(key);
  }

  function pumpReminders() {
    while (activeReminderLoads < REMINDER_CONCURRENCY && reminderQueue.length) {
      const container = reminderQueue.shift();
      activeReminderLoads += 1;
      loadKeywordReminder(container).finally(() => {
        activeReminderLoads -= 1;
        pumpReminders();
      });
    }
  }

  async function loadKeywordReminder(container) {
    const name = container.dataset.keywordReminder || '';
    if (!name || !container.isConnected) return;
    container.innerHTML = '<p class="keyword-reminder-status">Loading keyword reminder…</p>';
    try {
      const reminder = await fetchReminder(name);
      if (!container.isConnected) return;
      if (!reminder) {
        keywordsWithoutReminder.add(name.toLowerCase());
        renderGrid();
        return;
      }
      container.innerHTML = `<p class="keyword-reminder-text">${escapeHtml(reminder)}</p>`;
    } catch {
      if (container.isConnected) {
        container.innerHTML = '<p class="keyword-reminder-status">Keyword reminder text is unavailable right now.</p>';
      }
    }
  }

  function queueReminder(container) {
    reminderQueue.push(container);
    pumpReminders();
  }

  function observeKeywordReminders() {
    reminderObserver?.disconnect();
    reminderQueue.length = 0;
    const containers = grid.querySelectorAll('[data-keyword-reminder]');
    if (!containers.length) return;
    if (!('IntersectionObserver' in window)) {
      containers.forEach(queueReminder);
      return;
    }
    reminderObserver = new IntersectionObserver((entries, observer) => {
      entries.forEach((entry) => {
        if (entry.isIntersecting) {
          observer.unobserve(entry.target);
          queueReminder(entry.target);
        }
      });
    }, { rootMargin: '240px' });
    containers.forEach((container) => reminderObserver.observe(container));
  }

  function descriptionHtml(keyword) {
    if (keyword.description) return escapeHtml(keyword.description);
    if (!signedIn) return '<p class="keyword-reminder-status">Log in to load the reminder text for this keyword.</p>';
    return `<div class="keyword-reminder" data-keyword-reminder="${escapeHtml(keyword.name)}" aria-live="polite"><p class="keyword-reminder-status">Keyword reminder will load when visible.</p></div>`;
  }

  function renderGrid() {
    reminderObserver?.disconnect();
    const query = searchQuery.toLowerCase();
    const filtered = allKeywords.filter((keyword) => {
      if (keywordsWithoutReminder.has(keyword.name.toLowerCase())) return false;
      if (activeCategory !== 'all' && keyword.category !== activeCategory) return false;
      return !query || keyword.name.toLowerCase().includes(query) || (keyword.description || '').toLowerCase().includes(query);
    });

    if (!filtered.length) {
      grid.innerHTML = '';
      status.textContent = allKeywords.length ? 'No keywords match your search.' : '';
      status.className = 'status-muted';
      return;
    }

    status.textContent = `Showing ${filtered.length} keyword${filtered.length === 1 ? '' : 's'}`;
    status.className = 'status-muted';
    grid.innerHTML = filtered.map((keyword) => `
      <article class="keyword-card">
        <div class="keyword-card-header">
          <strong class="keyword-card-name">${escapeHtml(keyword.name)}</strong>
          <span class="keyword-card-badge keyword-card-badge--${escapeHtml(keyword.category)}">${escapeHtml(CATEGORY_LABELS[keyword.category] || keyword.category)}</span>
        </div>
        <div class="keyword-card-description">${descriptionHtml(keyword)}</div>
      </article>`).join('');
    observeKeywordReminders();
  }

  function buildKeywords(catalog) {
    const actionNames = new Set(['adapt', 'amass', 'bolster', 'clash', 'discover', 'explore', 'exert', 'fight', 'investigate', 'learn', 'manifest', 'meld', 'monstrous', 'populate', 'proliferate', 'regenerate', 'scry', 'support', 'surveil', 'transform', 'venture into the dungeon', 'vote']);
    const wordNames = new Set(['addendum', 'alliance', 'battalion', 'channel', 'constellation', 'converge', 'coven', 'delirium', 'domain', 'eminence', 'enrage', 'fateful hour', 'ferocious', 'formidable', 'grandeur', 'hellbent', 'heroic', 'imprint', 'kinship', 'landfall', 'lieutenant', 'magecraft', 'metalcraft', 'morbid', 'pack tactics', 'parley', 'radiance', 'raid', 'rally', 'revolt', 'spell mastery', 'sweep', 'tempting offer', 'threshold', 'undergrowth', 'will of the council']);
    const byKey = new Map();
    Object.entries(KEYWORD_DESCRIPTIONS).forEach(([key, description]) => {
      byKey.set(key, { name: titleCase(key), category: actionNames.has(key) ? 'action' : wordNames.has(key) ? 'word' : 'ability', description });
    });
    const live = [['ability', catalog?.keywordAbilities], ['action', catalog?.keywordActions], ['word', catalog?.abilityWords]];
    live.forEach(([category, names]) => {
      (Array.isArray(names) ? names : []).forEach((name) => {
        const key = String(name).toLowerCase();
        if (!byKey.has(key)) byKey.set(key, { name: String(name), category, description: '' });
      });
    });
    Object.entries(COMMON_TERMS).forEach(([key, description]) => {
      byKey.set(`term:${key}`, { name: titleCase(key), category: 'jargon', description });
    });
    return [...byKey.values()].sort((a, b) => a.name.localeCompare(b.name));
  }

  async function loadKeywords() {
    allKeywords = buildKeywords(null);
    status.textContent = 'Showing built-in keyword definitions.';
    renderGrid();
    if (!signedIn) return;
    try {
      const response = await fetch('/api/keywords', { credentials: 'same-origin' });
      if (!response.ok) throw new Error('Catalog unavailable.');
      allKeywords = buildKeywords(await response.json());
      renderGrid();
    } catch {
      status.textContent = 'Showing built-in keyword definitions; the live Scryfall catalog is unavailable right now.';
    }
  }

  search.addEventListener('input', (event) => {
    searchQuery = event.target.value.trim();
    renderGrid();
  });

  document.querySelectorAll('.keyword-tab').forEach((tab) => {
    tab.addEventListener('click', () => {
      document.querySelectorAll('.keyword-tab').forEach((item) => {
        item.classList.remove('is-active');
        item.setAttribute('aria-selected', 'false');
      });
      tab.classList.add('is-active');
      tab.setAttribute('aria-selected', 'true');
      activeCategory = tab.dataset.category;
      renderGrid();
    });
  });

  window.addEventListener('commander:auth', (event) => {
    signedIn = Boolean(event.detail?.user);
    void loadKeywords();
  });
  allKeywords = buildKeywords(null);
  status.textContent = 'Checking login…';
  renderGrid();
  status.textContent = 'Checking login…';
})();
