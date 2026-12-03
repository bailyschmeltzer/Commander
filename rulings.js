(function () {
  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function formatDate(iso) {
    if (!iso) return '';
    try {
      return new Date(iso + 'T00:00:00').toLocaleDateString('en-US', {
        year: 'numeric', month: 'long', day: 'numeric',
      });
    } catch (_) {
      return iso;
    }
  }

  function renderManaSymbols(text) {
    if (!text) return '';
    return escapeHtml(text).replace(/\{([^}]+)\}/g, (_, sym) => {
      const key = sym.toUpperCase();
      return `<span class="mana-symbol mana-${key.replace(/\//g, '')}" title="{${sym}}">{${escapeHtml(sym)}}</span>`;
    });
  }

  function renderOracleText(text) {
    if (!text) return '';
    return escapeHtml(text)
      .replace(/\{([^}]+)\}/g, (_, sym) => `<span class="mana-sym">{${escapeHtml(sym)}}</span>`)
      .replace(/\n/g, '<br>');
  }

  const searchInput = document.getElementById('rulings-search');
  const autocompleteList = document.getElementById('rulings-autocomplete');
  const form = document.getElementById('rulings-form');
  const statusEl = document.getElementById('rulings-status');
  const resultEl = document.getElementById('rulings-result');
  const imageCol = document.getElementById('rulings-image-col');
  const cardInfoEl = document.getElementById('rulings-card-info');
  const rulingsListEl = document.getElementById('rulings-list');
  let autocompleteDebounce = null;
  let selectedIndex = -1;
  let autocompleteItems = [];

  function closeAutocomplete() {
    autocompleteList.hidden = true;
    autocompleteList.innerHTML = '';
    searchInput.setAttribute('aria-expanded', 'false');
    selectedIndex = -1;
    autocompleteItems = [];
  }

  function renderAutocomplete(names) {
    autocompleteItems = names;
    selectedIndex = -1;
    if (!names.length) {
      closeAutocomplete();
      return;
    }
    autocompleteList.innerHTML = names.map((name, index) =>
      `<li role="option" class="rulings-autocomplete-item" data-index="${index}" aria-selected="false">${escapeHtml(name)}</li>`
    ).join('');
    autocompleteList.hidden = false;
    searchInput.setAttribute('aria-expanded', 'true');
  }

  function highlightAutocompleteItem(index) {
    autocompleteList.querySelectorAll('.rulings-autocomplete-item').forEach((element, itemIndex) => {
      element.classList.toggle('is-highlighted', itemIndex === index);
      element.setAttribute('aria-selected', String(itemIndex === index));
    });
  }

  function proxiedImage(uri) {
    return uri ? `/api/commander-image?url=${encodeURIComponent(uri)}` : '';
  }

  async function requestJson(path) {
    const response = await fetch(path, { credentials: 'same-origin' });
    if (!response.ok) throw new Error(response.status === 401 ? 'Log in to look up cards.' : 'Card lookup is unavailable right now.');
    return response.json();
  }

  let loadToken = 0;
  async function loadRulings(name) {
    if (!signedIn) {
      statusEl.textContent = 'Log in to look up card rulings.';
      return;
    }
    const token = ++loadToken;
    resultEl.hidden = true;
    statusEl.textContent = 'Looking up rulings…';
    try {
      const body = await requestJson(`/api/cards/rulings?name=${encodeURIComponent(name)}`);
      if (token !== loadToken) return;
      if (!body.card) {
        statusEl.textContent = `No card found matching “${name}”.`;
        return;
      }
      searchInput.value = body.card.name;
      statusEl.textContent = '';
      renderResult(body.card, body.rulings || []);
      resultEl.hidden = false;
    } catch (error) {
      if (token === loadToken) statusEl.textContent = error.message;
    }
  }

  function renderResult(card, rulings) {
    const hasFaces = Array.isArray(card.cardFaces) && card.cardFaces.length >= 2 && card.cardFaces[0].imageUri;
    imageCol.innerHTML = '';

    if (hasFaces) {
      const wrap = document.createElement('div');
      wrap.className = 'rulings-dfc-images';
      card.cardFaces.forEach((face) => {
        if (face.imageUri) {
          const image = document.createElement('img');
          image.src = proxiedImage(face.imageLargeUri || face.imageUri);
          image.alt = face.name || card.name;
          image.className = 'rulings-card-image';
          image.loading = 'lazy';
          wrap.appendChild(image);
        }
      });
      imageCol.appendChild(wrap);
    } else if (card.imageUri) {
      const image = document.createElement('img');
      image.src = proxiedImage(card.imageLargeUri || card.imageUri);
      image.alt = card.name;
      image.className = 'rulings-card-image';
      image.loading = 'lazy';
      imageCol.appendChild(image);
    }

    const stats = [
      card.power && card.toughness ? `${card.power}/${card.toughness}` : '',
      card.loyalty ? `Loyalty: ${card.loyalty}` : '',
      card.defense ? `Defense: ${card.defense}` : '',
    ].filter(Boolean).join(' · ');
    const oracleHtml = card.oracleText
      ? `<p class="rulings-oracle-text">${renderOracleText(card.oracleText)}</p>`
      : hasFaces
        ? card.cardFaces.map((face) => face.oracleText ? `<div class="rulings-face-oracle"><p class="rulings-face-name">${escapeHtml(face.name)}</p><p class="rulings-oracle-text">${renderOracleText(face.oracleText)}</p>${face.power && face.toughness ? `<p class="rulings-stat">${escapeHtml(face.power)}/${escapeHtml(face.toughness)}</p>` : ''}</div>` : '').join('')
        : '';

    cardInfoEl.innerHTML = `
      <div class="rulings-card-header"><h2 class="rulings-card-name">${escapeHtml(card.name)}</h2>${card.manaCost ? `<span class="rulings-mana-cost">${renderManaSymbols(card.manaCost)}</span>` : ''}</div>
      <p class="rulings-type-line">${escapeHtml(card.typeLine)}</p>
      ${stats ? `<p class="rulings-stat">${escapeHtml(stats)}</p>` : ''}
      ${oracleHtml}
      <p class="rulings-set-line">${escapeHtml(card.setName)}${card.releasedAt ? ` · ${escapeHtml(card.releasedAt)}` : ''}${card.scryfallUri ? ` · <a href="${escapeHtml(card.scryfallUri)}" target="_blank" rel="noopener noreferrer" class="rulings-scryfall-link">View on Scryfall</a>` : ''}</p>`;

    rulingsListEl.innerHTML = rulings.length
      ? rulings.map((ruling) => `<div class="ruling-item"><p class="ruling-date">${escapeHtml(formatDate(ruling.publishedAt))}</p><p class="ruling-text">${escapeHtml(ruling.comment)}</p></div>`).join('')
      : '<p class="status-muted">No official rulings for this card.</p>';
  }

  searchInput.addEventListener('input', () => {
    clearTimeout(autocompleteDebounce);
    const query = searchInput.value.trim();
    if (query.length < 2) {
      closeAutocomplete();
      return;
    }
    closeAutocomplete();
    if (!signedIn) return;
    autocompleteDebounce = setTimeout(async () => {
      try {
        const body = await requestJson(`/api/cards/autocomplete?q=${encodeURIComponent(query)}`);
        if (searchInput.value.trim() === query) renderAutocomplete(body.names || []);
      } catch {
        closeAutocomplete();
      }
    }, 200);
  });

  searchInput.addEventListener('keydown', (event) => {
    if (autocompleteList.hidden) return;
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      selectedIndex = Math.min(selectedIndex + 1, autocompleteItems.length - 1);
      highlightAutocompleteItem(selectedIndex);
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      selectedIndex = Math.max(selectedIndex - 1, -1);
      highlightAutocompleteItem(selectedIndex);
    } else if (event.key === 'Enter' && selectedIndex >= 0) {
      event.preventDefault();
      searchInput.value = autocompleteItems[selectedIndex];
      closeAutocomplete();
      void loadRulings(searchInput.value);
    } else if (event.key === 'Escape') {
      closeAutocomplete();
    }
  });

  autocompleteList.addEventListener('mousedown', (event) => {
    const item = event.target.closest('.rulings-autocomplete-item');
    if (!item) return;
    event.preventDefault();
    searchInput.value = autocompleteItems[Number(item.dataset.index)];
    closeAutocomplete();
    void loadRulings(searchInput.value);
  });

  form.addEventListener('submit', (event) => {
    event.preventDefault();
    closeAutocomplete();
    if (searchInput.value.trim()) void loadRulings(searchInput.value.trim());
  });

  document.addEventListener('click', (event) => {
    if (!event.target.closest('.rulings-search-wrap')) closeAutocomplete();
  });

  let signedIn = false;
  statusEl.textContent = 'Checking login…';
  window.addEventListener('commander:auth', (event) => {
    signedIn = Boolean(event.detail?.user);
    statusEl.textContent = signedIn ? '' : 'Log in to look up card rulings.';
    const cardParam = new URLSearchParams(location.search).get('card');
    if (signedIn && cardParam) {
      searchInput.value = cardParam;
      void loadRulings(cardParam);
    }
  });
})();
