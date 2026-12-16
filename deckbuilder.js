(function () {
  let deckBuilderUser = null;
  let deckBuilderRevision = null;
  let deckBuilderLoadId = 0;
  let deckBuilderSaving = false;
  let deckBuilderEditVersion = 0;
  let deckBuilderCardRequestQueue = Promise.resolve();
  let deckBuilderLastCardRequest = 0;
  let deckBuilderCardBlockedUntil = 0;
  let deckBuilderPerformance = null;
  let deckBuilderPerformanceError = '';
  let deckBuilderOwners = null;
  let deckBuilderOwnersError = '';
  let deckBuilderOwnerChoice = null;
  let deckBuilderBanList = null;
  let deckBuilderBanListStatus = '';

  function isDeckCardBanned(card) {
    if (!deckBuilderBanList) return false;
    return deckBuilderBanList.has(String(card?.name || '').trim().toLowerCase());
  }

  async function deckBuilderRequest(url, options = {}) {
    const response = await fetch(url, { credentials: 'same-origin', cache: 'no-store', ...options });
    const data = await response.json();
    if (!response.ok) {
      const error = new Error(data.error || 'Deck service unavailable.');
      error.status = response.status;
      if (response.status === 429 && (url.startsWith('/api/deck-cards') || url.startsWith('/api/cards/autocomplete'))) {
        deckBuilderCardBlockedUntil = Date.now() + 30000;
      }
      throw error;
    }
    return data;
  }

  function canCurrentUserEditDeck(deck) {
    return Boolean(deckBuilderUser && deck?.ownerUserId && (deckBuilderUser.isAdmin || deck.ownerUserId === deckBuilderUser.username));
  }

  function getDeckReadOnlyMessage() {
    return deckBuilderUser ? 'Read-only: only the deck owner can edit this deck.' : 'Log in to edit decks.';
  }

  async function fetchDeckSearchResultsList(query) {
    const key = String(query || '').trim().toLowerCase();
    if (deckBuilderSearchCache.has(key)) return deckBuilderSearchCache.get(key);
    if (Date.now() < deckBuilderCardBlockedUntil) throw new Error('Scryfall is rate-limiting requests. Wait 30 seconds before trying again.');
    const { names } = await deckBuilderRequest(`/api/cards/autocomplete?q=${encodeURIComponent(query)}`);
    if (!Array.isArray(names)) throw new Error('Invalid card search response.');
    deckBuilderSearchCache.set(key, names);
    return names;
  }

  async function fetchDeckCardByName(name) {
    const key = String(name || '').trim().toLowerCase();
    if (deckBuilderCardCache.has(key)) return deckBuilderCardCache.get(key);
    const { card } = await deckBuilderCardRequest(`/api/deck-cards?mode=card&name=${encodeURIComponent(name)}`);
    if (card) deckBuilderCardCache.set(card.name.toLowerCase(), card);
    return card;
  }

  function deckBuilderCardRequest(url, options, isCurrent = () => true) {
    const task = deckBuilderCardRequestQueue.then(async () => {
      if (!isCurrent()) throw new DOMException('Search superseded.', 'AbortError');
      if (Date.now() < deckBuilderCardBlockedUntil) throw new Error('Scryfall is rate-limiting requests. Wait 30 seconds before trying again.');
      const delay = Math.max(0, 500 - (Date.now() - deckBuilderLastCardRequest));
      if (delay) await new Promise((resolve) => setTimeout(resolve, delay));
      if (!isCurrent()) throw new DOMException('Search superseded.', 'AbortError');
      deckBuilderLastCardRequest = Date.now();
      try {
        return await deckBuilderRequest(url, options);
      } catch (error) {
        if (error instanceof Error && error.status === 429) {
          deckBuilderCardBlockedUntil = Date.now() + 30000;
        }
        throw error;
      } finally {
        deckBuilderLastCardRequest = Date.now();
      }
    });
    deckBuilderCardRequestQueue = task.catch(() => {});
    return task;
  }

  function applyDeckOwnership(nextDeck) {
    const normalizedDeck = normalizeDeckRecord(nextDeck);
    if (!normalizedDeck) {
      return null;
    }

    return normalizedDeck;
  }

  function isDeckUsedInGame(deck) {
    if (!deck?.id) return false;
    const deckNameKey = getIdentityKey(deck.commander?.name || '');
    const ownerKey = getIdentityKey(deck.owner || '');
    if (!deckNameKey) return false;

    return loadGames().some((game) =>
      getGameRows(game).some((row) => {
        const rowNameKey = getIdentityKey(row.commander || '');
        const rowOwnerKey = getIdentityKey(row.player || '');
        return rowNameKey === deckNameKey && (!ownerKey || rowOwnerKey === ownerKey);
      })
    );
  }

  async function fetchDeckCardsByNamesBulk(names) {
    const normalizedNames = Array.isArray(names)
      ? names.map((value) => String(value || '').trim()).filter(Boolean)
      : [];

    if (!normalizedNames.length) {
      return new Map();
    }

    const { cards } = await deckBuilderCardRequest('/api/deck-cards', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ names: normalizedNames }),
    });
    const results = new Map();
    cards.forEach((card) => {
      results.set(getIdentityKey(card.name), card);
      (card.cardFaces || []).forEach((face) => results.set(getIdentityKey(face.name), card));
      deckBuilderCardCache.set(card.name.toLowerCase(), card);
    });
    return results;
  }

  function getDeckCardRulesText(card) {
    if (!card || typeof card !== 'object') {
      return '';
    }

    const directRulesText = String(card.oracleText || '').trim();
    if (directRulesText) {
      return directRulesText;
    }

    const firstFace = Array.isArray(card.cardFaces) ? card.cardFaces[0] : null;
    return String(firstFace?.oracleText || '').trim();
  }

  function getDeckCardStatLine(card) {
    const firstFace = Array.isArray(card.cardFaces) ? card.cardFaces[0] : null;
    const power = String(card.power || firstFace?.power || '').trim();
    const toughness = String(card.toughness || firstFace?.toughness || '').trim();
    const loyalty = String(card.loyalty || firstFace?.loyalty || '').trim();
    const defense = String(card.defense || firstFace?.defense || '').trim();

    if (power && toughness) {
      return `${power} / ${toughness}`;
    }
    if (loyalty) {
      return `Loyalty: ${loyalty}`;
    }
    if (defense) {
      return `Defense: ${defense}`;
    }
    return '';
  }

  const allowsMultipleCopies = (card) => window.CommanderDeckRules.allowsMultipleCopies(card);
  const getCardOracleTexts = (card) => window.CommanderDeckRules.getCardOracleTexts(card);
  const DECK_BUILDER_META_SAVE_DEBOUNCE_MS = 120;
  const BASIC_LAND_NAMES = ['Plains', 'Island', 'Swamp', 'Mountain', 'Forest', 'Wastes'];
  const DECK_BUILDER_HOLD_REPEAT_START_DELAY_MS = 1000;
  const DECK_BUILDER_HOLD_REPEAT_INTERVAL_MS = 90;
  const deckBuilderPage = document.querySelector('.page-deckbuilder, .page-deck-builder');
  const deckBuilderTitle = document.getElementById('deck-builder-title');
  const deckBuilderAccessBadge = document.getElementById('deck-builder-access-badge');
  const deckBuilderNameInput = document.getElementById('deck-builder-name');
  const deckBuilderOwnerInput = document.getElementById('deck-builder-owner');
  const deckBuilderChangeOwnerButton = document.getElementById('deck-builder-change-owner');
  const deckBuilderOwnerHelp = document.getElementById('deck-builder-owner-help');
  const deckBuilderPowerInput = document.getElementById('deck-builder-power-level');
  const deckBuilderEfficiencyInput = document.getElementById('deck-builder-efficiency');
  const deckBuilderBracketInput = document.getElementById('deck-builder-bracket');
  const deckBuilderScoreInput = document.getElementById('deck-builder-score');
  const deckBuilderRatingInputs = [
    { input: deckBuilderEfficiencyInput, key: 'efficiency', min: 0, max: 10, integer: false, label: 'Efficiency must be between 0 and 10.' },
    { input: deckBuilderBracketInput, key: 'bracket', min: 1, max: 5, integer: true, label: 'Bracket must be a whole number from 1 to 5.' },
    { input: deckBuilderScoreInput, key: 'score', min: 0, max: 1000, integer: true, label: 'Score must be a whole number from 0 to 1000.' },
  ];
  const deckBuilderInRotationInput = document.getElementById('deck-builder-in-rotation');
  const deckBuilderCardCount = document.getElementById('deck-builder-card-count');
  const deckBuilderSaveStatus = document.getElementById('deck-builder-save-status');
  const deckBuilderValidation = document.getElementById('deck-builder-validation');
  const deckBuilderManaCurve = document.getElementById('deck-builder-mana-curve');
  const deckBuilderHealth = document.getElementById('deck-builder-health');
  const deckBuilderRecommendationFilters = document.getElementById('deck-builder-recommendation-filters');
  const deckBuilderRecommendationStatus = document.getElementById('deck-builder-recommendation-status');
  const deckBuilderRecommendationResults = document.getElementById('deck-builder-recommendation-results');
  const deckBuilderRecommendationMore = document.getElementById('deck-builder-recommendation-more');
  const deckBuilderRecommendationSearch = document.getElementById('deck-builder-recommendation-search');
  const deckBuilderCommanderSuggestions = document.getElementById('deck-builder-commander-suggestions');
  const deckBuilderSearchInput = document.getElementById('deck-builder-search');
  const deckBuilderSearchResults = document.getElementById('deck-builder-search-results');
  const deckBuilderSearchStatus = document.getElementById('deck-builder-search-status');
  const deckBuilderImageStatus = document.getElementById('deck-builder-image-status');
  const deckBuilderTokenSearchInput = document.getElementById('deck-builder-token-search');
  const deckBuilderTokenSearchResults = document.getElementById('deck-builder-token-search-results');
  const deckBuilderTokenSearchStatus = document.getElementById('deck-builder-token-search-status');
  const deckBuilderSelection = document.getElementById('deck-builder-selection');
  const deckBuilderCards = document.getElementById('deck-builder-cards');
  const deckBuilderBreakdown = document.getElementById('deck-builder-breakdown');
  const deckBuilderTextList = document.getElementById('deck-builder-text-list');
  const deckBuilderImportButton = document.getElementById('deck-builder-import');
  const deckBuilderImportStatus = document.getElementById('deck-builder-import-status');
  const deckBuilderPreconSelect = document.getElementById('deck-builder-precon');
  const deckBuilderPreconMenu = document.getElementById('deck-builder-precon-menu');
  const deckBuilderPreconLoadButton = document.getElementById('deck-builder-precon-load');
  const deckBuilderSecretLairInput = document.getElementById('deck-builder-secret-lair');
  const deckBuilderSecretLairMenu = document.getElementById('deck-builder-secret-lair-menu');
  const deckBuilderSecretLairLoadButton = document.getElementById('deck-builder-secret-lair-load');
  const deckBuilderUndoButton = document.getElementById('deck-builder-undo');
  const deckBuilderDiscardButton = document.getElementById('deck-builder-discard');
  const deckBuilderSaveButton = document.getElementById('deck-builder-save');

  if (deckBuilderSaveStatus) {
    deckBuilderSaveStatus.setAttribute('role', 'status');
    deckBuilderSaveStatus.setAttribute('aria-live', 'polite');
  }
  if (deckBuilderSearchStatus) {
    deckBuilderSearchStatus.setAttribute('role', 'status');
    deckBuilderSearchStatus.setAttribute('aria-live', 'polite');
  }
  if (deckBuilderTokenSearchStatus) {
    deckBuilderTokenSearchStatus.setAttribute('role', 'status');
    deckBuilderTokenSearchStatus.setAttribute('aria-live', 'polite');
  }

  let activeDeckBuilderId = '';
  let activeDeckBuilderRecord = null;
  let deckBuilderHasUnsavedChanges = false;
  let deckBuilderSaveConfirmTimer = null;
  let deckBuilderSearchRequestId = 0;
  let deckBuilderSearchTimer = null;
  let deckBuilderSearchLoading = false;
  let deckBuilderSearchResultsState = [];
  let deckBuilderTokenSearchRequestId = 0;
  let deckBuilderTokenSearchTimer = null;
  let deckBuilderTokenSearchLoading = false;
  let deckBuilderTokenSearchResultsState = [];
  let deckBuilderSelectedCard = null;
  let deckBuilderSelectedDeckCardId = null;
  let deckBuilderSelectedFaceIndex = 0;
  let deckBuilderSaveTimer = null;
  let deckBuilderArtPickerCardId = '';
  let deckBuilderArtPickerState = { status: 'idle', cardId: '', options: [], message: '' };
  let deckBuilderCommanderPrefill = '';
  const deckBuilderArtOptionsCache = new Map();
  const deckBuilderUndoStacks = {};
  let deckBuilderBasicLandWarmPromise = null;
  let deckBuilderBasicLandWarmAttempted = false;
  let deckBuilderHoldTimerId = null;
  let deckBuilderHoldIntervalId = null;
  let deckBuilderMutationQueue = Promise.resolve();
  let deckBuilderPreconOptions = null;
  let deckBuilderSecretLairOptions = null;
  let deckBuilderPreconCatalogPromise = null;
  let deckBuilderSecretLairCatalogPromise = null;
  let deckBuilderRecommendationRequestId = 0;
  let deckBuilderRecommendationState = null;

  function isDeckHealthLand(card) {
    const typeLine = card?.cardFaces?.[0]?.typeLine || String(card?.typeLine || '').split(' // ')[0];
    return /\bland\b/i.test(typeLine) || (!typeLine && card?.cardType === 'Land');
  }

  function getDeckBuilderHealth(deck) {
    const cards = [deck?.commander, deck?.secondCommander, ...(deck?.cards || [])]
      .filter((card) => card && !card.isToken);
    const health = { lands: 0, ramp: 0, draw: 0, removal: 0, curve: null };
    const manaValues = [];
    cards.forEach((card) => {
      if (isDeckHealthLand(card)) {
        health.lands += 1;
        return;
      }
      const manaValue = card.typeLine || card.cardFaces?.[0]?.typeLine ? getDeckCardManaValue(card) : null;
      if (Number.isFinite(manaValue)) manaValues.push(manaValue);
      const texts = getCardOracleTexts(card);
      if (texts.some((text) => /\badd\b[^\n.]*\{[wubrgc0-9/]+\}/i.test(text)
        || (/\bsearch your library\b/i.test(text) && /\bland\b/i.test(text) && /\bbattlefield\b/i.test(text)))) health.ramp += 1;
      if (texts.some((text) => /\bdraw (?:a|an|one|two|three|four|five|x|\d+|cards?)\b/i.test(text))) health.draw += 1;
      if (texts.some((text) => /\b(?:destroy|exile) (?:target|all)\b/i.test(text))) health.removal += 1;
    });
    if (manaValues.length) health.curve = manaValues.reduce((sum, value) => sum + value, 0) / manaValues.length;
    return health;
  }

  function getDeckRecommendationIdentity(deck) {
    const colors = new Set();
    [deck?.commander, deck?.secondCommander].filter(Boolean).forEach((card) => {
      (card.colorIdentity || []).forEach((color) => colors.add(String(color).toLowerCase()));
    });
    return [...'wubrg'].filter((color) => colors.has(color)).join('') || 'c';
  }

  function getCommanderRecommendationThemes(commanders) {
    const themes = new Map();
    const irregularPlurals = new Map([['elf', 'elves'], ['dwarf', 'dwarves'], ['wolf', 'wolves']]);
    const add = (key, label) => themes.set(key, label);
    commanders.forEach((card) => {
      const oracle = getCardOracleTexts(card).map(withoutReminderText).join('\n');
      const words = oracle.toLowerCase().match(/[a-z]+/g) || [];
      const highColorless = /\bcolorless spells? you cast[^.\n]*\bmana value\s+(\d{1,2})\s+or greater\b/i.exec(oracle);
      if (highColorless && Number(highColorless[1]) >= 1 && Number(highColorless[1]) <= 20) {
        add(`colorless-${Number(highColorless[1])}`, `colorless spells with mana value ${Number(highColorless[1])} or greater`);
      }
      if (/\+1\/\+1 counters?|\bproliferate\b/i.test(oracle)) add('counters', 'counters and proliferate');
      if (/\bexile\b[\s\S]{0,300}\breturn\b[\s\S]{0,120}\bbattlefield\b/i.test(oracle)) add('blink', 'blink and enters-the-battlefield effects');
      if (/\btokens?\b/i.test(oracle)) add('tokens', 'tokens');
      if (/\bgraveyards?\b/i.test(oracle)) add('graveyard', 'graveyard');
      if (/\bartifacts?\b/i.test(oracle)) add('artifacts', 'artifacts');
      if (/\benchantments?\b/i.test(oracle)) add('enchantments', 'enchantments');
      if (/\binstant(?:s)?\s+(?:and|or)\s+sorcer(?:y|ies)\b/i.test(oracle)) add('spells', 'instants and sorceries');
      if (/\blandfall\b|\bwhenever a land enters\b/i.test(oracle)) add('landfall', 'lands and landfall');
      [card.typeLine, ...(card.cardFaces || []).map((face) => face.typeLine)].forEach((line) => {
        const [type, subtypes] = String(line || '').split(/[—–]/, 2);
        if (!/\bcreature\b/i.test(type) || !subtypes) return;
        subtypes.trim().split(/\s+/).forEach((subtype) => {
          if (!/^[a-z]{2,30}$/i.test(subtype)) return;
          const plural = irregularPlurals.get(subtype.toLowerCase()) || `${subtype}s`;
          if (words.includes(subtype.toLowerCase()) || words.includes(plural.toLowerCase())) {
            add(`tribal-${subtype.toLowerCase()}`, `${subtype} creatures`);
          }
        });
      });
    });
    return [...themes].map(([key, label]) => ({ key, label }));
  }

  function getDeckRecommendationKey(deck) {
    return JSON.stringify([deck?.id, deckBuilderLoadId, deckBuilderUser?.username,
      deck?.commander?.name, deck?.secondCommander?.name, getDeckRecommendationIdentity(deck)]);
  }

  function getAvailableDeckRecommendations(deck, state) {
    const included = [deck?.commander, deck?.secondCommander, ...(deck?.cards || []), ...(deck?.maybeboard || [])].filter(Boolean);
    const names = new Set(included.map((card) => getIdentityKey(card.name)));
    const oracleIds = new Set(included.map((card) => card.oracleId).filter(Boolean));
    const colors = new Set(String(state.identity || '').toUpperCase().replace('C', ''));
    const seen = new Set();
    return state.cards.filter((card) => {
      const name = getIdentityKey(card.name);
      if (!name || names.has(name) || (card.oracleId && oracleIds.has(card.oracleId)) || seen.has(name)
        || !state.identity || !card.isCommanderLegal || card.isBanned || card.isToken || !Array.isArray(card.colorIdentity)
        || card.colorIdentity.some((color) => !colors.has(color))
        || (state.maxPrice && (typeof card.priceUsd !== 'string' || !/^\d+(?:\.\d{1,2})?$/.test(card.priceUsd)
          || Number(card.priceUsd) > Number(state.maxPrice)))) return false;
      seen.add(name);
      return true;
    });
  }

  function renderDeckBuilderRecommendations(deck) {
    if (!deckBuilderHealth || !deckBuilderRecommendationStatus || !deckBuilderRecommendationResults || !deckBuilderRecommendationMore) return;
    if (deckBuilderRecommendationState && (!deck || deckBuilderRecommendationState.key !== getDeckRecommendationKey(deck))) {
      deckBuilderRecommendationRequestId += 1;
      deckBuilderRecommendationState = null;
    }
    const health = deck ? getDeckBuilderHealth(deck) : null;
    ['lands', 'ramp', 'draw', 'removal', 'curve'].forEach((category) => {
      const target = document.getElementById(`deck-target-${category}`);
      const output = document.getElementById(`deck-health-${category}`);
      if (!target || !output) return;
      const value = health?.[category];
      if (value == null) {
        output.textContent = '—';
      } else if (target.value === '' || !target.validity.valid) {
        output.textContent = `${category === 'curve' ? value.toFixed(3) : value} — enter a valid target`;
      } else {
        const meetsTarget = category === 'curve' ? value <= Number(target.value) : value >= Number(target.value);
        output.textContent = `${category === 'curve' ? value.toFixed(3) : value} — ${meetsTarget ? 'on target' : category === 'curve' ? 'above target' : 'below target'}`;
      }
    });
    deckBuilderHealth.querySelectorAll('[data-recommendation-category]').forEach((button) => {
      button.disabled = !deck?.commander || !deckBuilderUser;
    });
    if (deckBuilderRecommendationSearch) deckBuilderRecommendationSearch.disabled = !deck?.commander || !deckBuilderUser;
    if (deckBuilderCommanderSuggestions) deckBuilderCommanderSuggestions.disabled = !deck?.commander || !deckBuilderUser;
    const state = deckBuilderRecommendationState;
    if (!state) {
      deckBuilderRecommendationStatus.textContent = !deck?.commander ? 'Set a commander to search for suggestions.' : 'Choose a category to search Scryfall.';
      deckBuilderRecommendationStatus.className = 'status-muted';
      deckBuilderRecommendationResults.innerHTML = '';
      deckBuilderRecommendationMore.hidden = true;
      return;
    }
    const available = getAvailableDeckRecommendations(deck, state);
    const shown = available.slice(0, state.visible);
    const themeSummary = state.themes?.length ? ` Estimated themes: ${state.themes.map((theme) => theme.label).join(', ')}.` : '';
    deckBuilderRecommendationStatus.textContent = state.loading ? 'Searching Scryfall...'
      : state.error || `${shown.length ? `Showing ${shown.length} ${state.category} suggestion${shown.length === 1 ? '' : 's'}.`
        : state.hasMore ? 'No new cards on this page. Show more to search the next page.' : 'No new suggestions found for this category.'}${themeSummary}`;
    deckBuilderRecommendationStatus.className = state.error ? 'status-error' : 'status-muted';
    const readOnly = !canCurrentUserEditDeck(deck);
    const reasons = { lands: 'Nonbasic land', ramp: 'Matches mana or land-ramp text', draw: 'Matches card-draw text', removal: 'Matches targeted destroy or exile text', curve: 'Mana value 2 or less', custom: 'Matches your subtype and ability filters', commander: 'Matches one or more estimated commander themes' };
    deckBuilderRecommendationResults.innerHTML = shown.map((card, index) => renderDeckCardRow(card, {
      isSelected: true, readOnly, recommendationIndex: index, recommendationReason: reasons[state.category],
    })).join('');
    deckBuilderRecommendationMore.hidden = state.loading || Boolean(state.error) || (available.length <= state.visible && !state.hasMore);
  }

  async function loadDeckBuilderRecommendations(category, nextPage = false) {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck?.commander || !deckBuilderUser) return;
    let state = deckBuilderRecommendationState;
    if (!nextPage) {
      const filters = {};
      deckBuilderRecommendationFilters.querySelectorAll('[data-filter]').forEach((input) => {
        const value = input.type === 'checkbox' ? (input.checked ? '1' : '') : input.value.trim();
        if (value) filters[input.dataset.filter] = value;
      });
      const maxPrice = filters.maxPrice || '';
      state = { key: getDeckRecommendationKey(deck), category, identity: '', maxPrice, filters, cards: [], visible: 8, page: 0, hasMore: true, loading: false, error: '' };
      deckBuilderRecommendationState = state;
      const manaPattern = /^\d{1,3}(?:\.\d{1,2})?$/;
      let error = '';
      if (maxPrice && !/^\d{1,6}(?:\.\d{1,2})?$/.test(maxPrice)) {
        error = 'Enter a valid maximum USD price from 0 to 999999.99, with at most two decimal places.';
      } else if (['minManaValue', 'maxManaValue'].some((key) => filters[key] && !manaPattern.test(filters[key]))
        || (filters.minManaValue && filters.maxManaValue && Number(filters.minManaValue) > Number(filters.maxManaValue))) {
        error = 'Enter valid mana values from 0 to 999.99; the minimum cannot exceed the maximum.';
      } else if ((filters.subtype && !/^[a-z][a-z -]{0,49}$/i.test(filters.subtype))
        || (filters.ability && (filters.ability.length > 100 || /[\x00-\x1f\x7f"\\]/.test(filters.ability)))
        || (category === 'custom' && !filters.subtype && !filters.ability)) {
        error = 'Enter a subtype (letters, spaces, and hyphens) or ability (up to 100 characters, without quotes or backslashes).';
      }
      if (error) {
        deckBuilderRecommendationRequestId += 1;
        state.error = error;
        renderDeckBuilderRecommendations(deck);
        return;
      }
    }
    if (!state || state.loading || !state.hasMore || state.key !== getDeckRecommendationKey(deck)) return;
    const requestId = ++deckBuilderRecommendationRequestId;
    state.loading = true;
    renderDeckBuilderRecommendations(deck);
    try {
      if (!nextPage) {
        const commanders = [];
        for (const commander of [deck.commander, deck.secondCommander].filter(Boolean)) {
          const verified = await fetchDeckCardByName(commander.name);
          if (requestId !== deckBuilderRecommendationRequestId || state.key !== getDeckRecommendationKey(activeDeckBuilderRecord)) return;
          if (!verified || !verified.isCommanderLegal || !Array.isArray(verified.colorIdentity)) {
            throw new Error(`Unable to verify ${commander.name}'s Commander legality and color identity with Scryfall.`);
          }
          commanders.push(verified);
        }
        state.identity = getDeckRecommendationIdentity({ commander: commanders[0], secondCommander: commanders[1] });
        if (state.category === 'commander') {
          state.themes = getCommanderRecommendationThemes(commanders);
          if (!state.themes.length) throw new Error('No supported commander theme was detected. Try searching by subtype or ability instead.');
          if (state.themes.length > 24) throw new Error('Too many commander themes were detected. Try searching by subtype or ability instead.');
        }
      }
      const params = new URLSearchParams({ mode: 'recommendations', category: state.category, identity: state.identity, page: String(state.page + 1) });
      if (state.themes?.length) params.set('commanderThemes', state.themes.map((theme) => theme.key).join(','));
      Object.entries(state.filters).forEach(([key, value]) => params.set(key, value));
      const result = await deckBuilderCardRequest(`/api/deck-cards?${params}`);
      if (requestId !== deckBuilderRecommendationRequestId || state.key !== getDeckRecommendationKey(activeDeckBuilderRecord)) return;
      if (!Array.isArray(result.cards) || typeof result.hasMore !== 'boolean') throw new Error('Invalid recommendation response.');
      state.cards.push(...result.cards);
      state.page += 1;
      state.hasMore = result.hasMore;
    } catch (error) {
      if (requestId !== deckBuilderRecommendationRequestId || state.key !== getDeckRecommendationKey(activeDeckBuilderRecord)) return;
      state.error = error instanceof Error ? error.message : 'Unable to load recommendations.';
    } finally {
      if (requestId === deckBuilderRecommendationRequestId && state.key === getDeckRecommendationKey(activeDeckBuilderRecord)) {
        state.loading = false;
        renderDeckBuilderRecommendations(activeDeckBuilderRecord);
      }
    }
  }

  function getDeckBuilderGroupedCards(deck) {
    const typeOrder = ['Creature', 'Artifact', 'Enchantment', 'Planeswalker', 'Battle', 'Instant', 'Sorcery', 'Land', 'Other'];
    const groups = new Map(typeOrder.map((type) => [type, []]));
    (deck?.cards || []).forEach((card) => {
      const type = typeOrder.includes(card.cardType) ? card.cardType : 'Other';
      groups.get(type).push(card);
    });
    typeOrder.forEach((type) => groups.get(type).sort((first, second) => compareTextValues(first.name, second.name)));
    return typeOrder.map((type) => ({ type, cards: groups.get(type) })).filter((group) => group.cards.length);
  }

  function renderDeckBuilderValidation(deck) {
    if (!deckBuilderValidation || !deckBuilderCardCount) return;
    const summary = getDeckValidationSummary(deck, isDeckCardBanned);
    deckBuilderCardCount.textContent = `${summary.totalCards} / 100 cards`;
    const lines = [
      (summary.commanderCount === 1 || summary.commanderCount === 2) ? null : { label: 'Deck needs at least one commander.', tone: 'error' },
      summary.totalCards === 100 ? null : { label: `Deck currently has ${summary.totalCards} cards.`, tone: 'error' },
      summary.duplicates.length ? { label: `Duplicate card names found: ${summary.duplicates.join(', ')}.`, tone: 'error' } : null,
      summary.bannedCards.length ? { label: `Banned cards: ${summary.bannedCards.join(', ')}.`, tone: 'error' } : null,
      deckBuilderBanListStatus ? { label: deckBuilderBanListStatus, tone: 'error' } : null,
      summary.colorViolations.length ? { label: `Color identity violations: ${summary.colorViolations.join(', ')}.`, tone: 'error' } : null,
    ].filter(Boolean);
    deckBuilderValidation.innerHTML = lines.map((line) => `<li class="deck-validation-item deck-validation-${line.tone}">${escapeHtml(line.label)}</li>`).join('');
  }

  function getDeckManaSymbolValue(rawSymbol) {
    const symbol = String(rawSymbol || '').trim().toUpperCase();
    if (!symbol || /^\d+$/.test(symbol) || ['X', 'Y', 'Z'].includes(symbol)) {
      return /^\d+$/.test(symbol) ? Number.parseInt(symbol, 10) : 0;
    }
    if (symbol.includes('/')) {
      const numericPart = symbol.split('/').map((part) => part.trim()).find((part) => /^\d+$/.test(part));
      return numericPart ? Number.parseInt(numericPart, 10) : 1;
    }
    return 1;
  }

  function getDeckCardManaValue(card) {
    const normalizedCard = normalizeDeckCardEntry(card);
    if (!normalizedCard || normalizedCard.cardType === 'Land') return null;
    const manaCost = normalizedCard.manaCost || normalizedCard.cardFaces[0]?.manaCost || '';
    const symbols = manaCost.match(/\{[^}]+\}/g);
    if (!symbols?.length) return 0;
    return symbols.reduce((total, symbol) => total + getDeckManaSymbolValue(symbol.slice(1, -1)), 0);
  }

  function getDeckBuilderManaCurveGroups(deck) {
    const groups = new Map();
    const entries = [];
    if (deck?.commander) entries.push({ card: deck.commander, label: `${deck.commander.name} (Commander)` });
    (deck?.cards || []).forEach((card) => entries.push({ card, label: card.name }));
    entries.forEach(({ card, label }) => {
      const manaValue = getDeckCardManaValue(card);
      if (!Number.isInteger(manaValue) || manaValue < 0) return;
      if (!groups.has(manaValue)) groups.set(manaValue, []);
      groups.get(manaValue).push(label);
    });
    groups.forEach((cards) => cards.sort((first, second) => compareTextValues(first, second)));
    return groups;
  }

  async function showDeckBuilderManaValueCards(manaValue) {
    const deck = ensureActiveDeckBuilderRecord();
    const cards = getDeckBuilderManaCurveGroups(deck).get(manaValue) || [];
    if (!cards.length) return;
    await showLiveModal({
      title: `Mana value ${manaValue}`,
      description: `${cards.length} card${cards.length === 1 ? '' : 's'}\n${cards.join('\n')}`,
      confirmLabel: 'Close',
      showCancel: false,
      showInput: false,
    });
  }

  function renderDeckBuilderManaCurve(deck) {
    if (!deckBuilderManaCurve) return;
    const groups = getDeckBuilderManaCurveGroups(deck);
    const manaValues = [...groups.keys()].sort((first, second) => first - second);
    if (!manaValues.length) {
      deckBuilderManaCurve.innerHTML = '<div class="deck-breakdown-section"><h3>Mana Curve</h3><p class="status-muted">Add nonland cards to see the curve.</p></div>';
      return;
    }
    const maxManaValue = manaValues[manaValues.length - 1];
    const maxCount = Math.max(...manaValues.map((manaValue) => groups.get(manaValue)?.length || 0), 1);
    const bars = Array.from({ length: maxManaValue + 1 }, (_, manaValue) => {
      const count = groups.get(manaValue)?.length || 0;
      const heightPercent = count ? Math.max(Math.round((count / maxCount) * 100), 14) : 8;
      return `<button type="button" class="deck-builder-curve-bar${count ? '' : ' is-empty'}" data-mana-value="${manaValue}" aria-label="Mana value ${manaValue}: ${count} card${count === 1 ? '' : 's'}"${count ? '' : ' disabled'}><span class="deck-builder-curve-count">${count}</span><span class="deck-builder-curve-column" style="height:${heightPercent}%"></span><span class="deck-builder-curve-label">${manaValue}</span></button>`;
    }).join('');
    deckBuilderManaCurve.innerHTML = `<div class="deck-breakdown-section"><h3>Mana Curve</h3><div class="deck-builder-mana-curve-chart" role="group" aria-label="Deck mana curve">${bars}</div></div>`;
  }

  function renderDeckBuilderBreakdown(deck) {
    if (!deckBuilderBreakdown) return;
    const typeOrder = ['Creature', 'Artifact', 'Enchantment', 'Planeswalker', 'Battle', 'Instant', 'Sorcery', 'Land', 'Other'];
    const typeCounts = new Map(typeOrder.map((type) => [type, 0]));
    (deck?.cards || []).forEach((card) => {
      const type = typeOrder.includes(card.cardType) ? card.cardType : 'Other';
      typeCounts.set(type, typeCounts.get(type) + 1);
    });
    const totalDeckCards = (deck?.cards || []).length + (deck?.commander ? 1 : 0) + (deck?.secondCommander ? 1 : 0);
    const gameChangerCards = [deck?.commander, deck?.secondCommander, ...(deck?.cards || [])].filter((card) => card?.isGameChanger);
    const commanderRows = [deck?.commander, deck?.secondCommander].filter(Boolean).map((card) => `<tr><td>Commander</td><td class="deck-breakdown-count">1</td></tr>`).join('');
    const typeRows = typeOrder.filter((type) => typeCounts.get(type) > 0)
      .map((type) => `<tr><td>${escapeHtml(type)}</td><td class="deck-breakdown-count">${typeCounts.get(type)}</td></tr>`).join('');
    const typeMarkup = `<div class="deck-breakdown-section"><h3>Card Types</h3><table class="deck-breakdown-table"><tbody>${commanderRows}${typeRows}<tr class="deck-breakdown-total"><td>Total</td><td class="deck-breakdown-count">${totalDeckCards}</td></tr>${gameChangerCards.length ? `<tr><td>&#9889; Game Changers</td><td class="deck-breakdown-count">${gameChangerCards.length}</td></tr>` : ''}</tbody></table></div>`;

    const commanderMap = buildCanonicalIdentityMapFromValues([
      ...(deckBuilderPerformance || []).map((entry) => entry.name),
      deck?.commander?.name || '', deck?.secondCommander?.name || '',
    ]);
    const commanderKeys = [deck?.commander, deck?.secondCommander].filter(Boolean)
      .map((card) => getIdentityKey(canonicalizeIdentityValue(card.name, commanderMap)));
    const matched = (deckBuilderPerformance || []).filter((entry) => commanderKeys.includes(
      getIdentityKey(canonicalizeIdentityValue(entry.name, commanderMap)),
    ));
    let performanceMessage = deckBuilderPerformanceError || (deckBuilderPerformance ? 'No games registered' : 'Loading performance...');
    let performanceMarkup = `<div class="deck-breakdown-section"><h3>Performance</h3><p class="status-muted">${escapeHtml(performanceMessage)}</p></div>`;
    if (matched.length) {
      const games = matched.reduce((sum, entry) => sum + entry.games, 0);
      const wins = matched.reduce((sum, entry) => sum + entry.wins, 0);
      const winRate = Math.round((wins / games) * 100);
      const totalKills = matched.reduce((sum, entry) => sum + entry.kills, 0);
      const avgKills = (totalKills / games).toFixed(1);
      const placementGames = matched.reduce((sum, entry) => sum + entry.placementGames, 0);
      const avgPlace = placementGames ? (matched.reduce((sum, entry) => sum + (entry.avgPlace || 0) * entry.placementGames, 0) / placementGames).toFixed(1) : '—';
      performanceMarkup = `<div class="deck-breakdown-section"><h3>Performance</h3><table class="deck-breakdown-table"><tbody><tr><td>Games played</td><td class="deck-breakdown-count">${games}</td></tr><tr><td>Wins</td><td class="deck-breakdown-count">${wins}</td></tr><tr><td>Win rate</td><td class="deck-breakdown-count">${winRate}%</td></tr><tr><td>Avg kills / game</td><td class="deck-breakdown-count">${avgKills}</td></tr><tr><td>Avg finish position</td><td class="deck-breakdown-count">${avgPlace}</td></tr></tbody></table></div>`;
    }
    deckBuilderBreakdown.innerHTML = `<div class="deck-breakdown-grid">${typeMarkup}<div class="deck-builder-mana-curve-slot"></div>${performanceMarkup}</div>`;
    const curveSlot = deckBuilderBreakdown.querySelector('.deck-builder-mana-curve-slot');
    if (curveSlot && deckBuilderManaCurve) curveSlot.appendChild(deckBuilderManaCurve);
  }

  function queueDeckBuilderMetaSave() {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck || !canCurrentUserEditDeck(deck)) return;
    deckBuilderHasUnsavedChanges = true;
    deckBuilderEditVersion += 1;
    updateDeckBuilderSaveButton();
    setDeckBuilderSaveStatus('Unsaved changes', 'muted');
    if (deckBuilderSaveTimer) clearTimeout(deckBuilderSaveTimer);
    deckBuilderSaveTimer = null;
    const invalidRating = getInvalidDeckBuilderRating();
    if (invalidRating) {
      setDeckBuilderSaveStatus(invalidRating.label, 'error');
      return;
    }
    const capturedDeck = applyDeckBuilderDraftMeta(deck);
    renderDeckBuilderBreakdown(capturedDeck);
    deckBuilderSaveTimer = setTimeout(() => {
      deckBuilderSaveTimer = null;
      const currentDeck = ensureActiveDeckBuilderRecord();
      if (currentDeck) persistDeckBuilderRecord({
        ...currentDeck, name: capturedDeck.name, powerLevel: capturedDeck.powerLevel, inRotation: capturedDeck.inRotation,
        efficiency: capturedDeck.efficiency, bracket: capturedDeck.bracket, score: capturedDeck.score,
      }, 'Unsaved changes', 'muted');
    }, DECK_BUILDER_META_SAVE_DEBOUNCE_MS);
  }

  function populateDeckBuilderLookupMenus() {
    renderDeckBuilderOwner(activeDeckBuilderRecord);
  }

  function renderDeckBuilderOwner(deck) {
    if (!deckBuilderOwnerInput) return;
    const isAdmin = Boolean(deckBuilderUser?.isAdmin);
    const owners = isAdmin && deckBuilderOwners ? deckBuilderOwners : [];
    const currentOwner = { username: deck?.ownerUserId || '', displayName: deck?.owner || 'Unknown owner' };
    const choices = owners.some((owner) => owner.username === currentOwner.username) ? owners : [currentOwner, ...owners];
    deckBuilderOwnerInput.replaceChildren(...choices.map((owner) => {
      const option = document.createElement('option');
      option.value = owner.username;
      option.textContent = owner.displayName;
      return option;
    }));
    deckBuilderOwnerInput.value = deckBuilderOwnerChoice ?? currentOwner.username;
    deckBuilderOwnerInput.disabled = !deck || !isAdmin || !deckBuilderOwners || deckBuilderSaving;
    if (deckBuilderChangeOwnerButton) {
      deckBuilderChangeOwnerButton.hidden = !isAdmin || !deckBuilderRevision;
      deckBuilderChangeOwnerButton.disabled = !deck || !deckBuilderOwners || deckBuilderSaving
        || deckBuilderHasUnsavedChanges || !deckBuilderOwnerInput.value
        || deckBuilderOwnerInput.value === currentOwner.username;
    }
    if (deckBuilderOwnerHelp) {
      const message = isAdmin && deckBuilderOwnersError ? deckBuilderOwnersError
        : isAdmin && deckBuilderRevision && deckBuilderHasUnsavedChanges ? 'Save deck changes before changing its owner.'
          : '';
      deckBuilderOwnerHelp.textContent = message;
      deckBuilderOwnerHelp.hidden = !message;
    }
  }

  window.CommanderDeckBuilder = {
    hasView: () => Boolean(deckBuilderPage),
    getActiveDeckId: () => activeDeckBuilderId,
    setCommanderPrefill: (value) => { deckBuilderCommanderPrefill = String(value || ''); },
    render: renderDeckBuilderPage,
    renderSelection: renderDeckBuilderSelection,
    renderCards: renderDeckBuilderCards,
    renderCardRow: renderDeckCardRow,
    renderDeckGroupCardRows,
    renderBreakdown: renderDeckBuilderBreakdown,
    applyDeckBuilderDraftMeta,
    populateDeckBuilderLookupMenus,
    setDeckBuilderSaveStatus,
    flashDeckBuilderSaveConfirmation,
    getCurrentDeckBuilderSelectedCard,
    addSelectedCardToDeck,
    addSelectedCardToMaybeboard,
    addSelectedCardToTokens,
    ensureActiveDeckBuilderRecord,
    hasUnsavedDeckBuilderChanges,
  };

  function createEmptyDeckRecord() {
    const timestamp = new Date().toISOString();
    return normalizeDeckRecord({
      id: generateId(),
      name: 'Untitled Deck',
      owner: deckBuilderUser?.displayName || '',
      ownerUserId: deckBuilderUser?.username || '',
      commander: null,
      secondCommander: null,
      cards: [],
      maybeboard: [],
      tokens: [],
      inRotation: true,
      powerLevel: null,
      createdAt: timestamp,
      updatedAt: timestamp,
    });
  }

  function applyDeckBuilderAccessState(deck) {
    const isReadOnly = !deck || !canCurrentUserEditDeck(deck);
    if (deckBuilderAccessBadge) {
      deckBuilderAccessBadge.hidden = !isReadOnly;
      deckBuilderAccessBadge.textContent = isReadOnly ? 'Read-only' : '';
    }
    if (deckBuilderNameInput) deckBuilderNameInput.disabled = isReadOnly;
    renderDeckBuilderOwner(deck);
    if (deckBuilderPowerInput) deckBuilderPowerInput.disabled = isReadOnly;
    deckBuilderRatingInputs.forEach(({ input }) => { if (input) input.disabled = isReadOnly; });
    if (deckBuilderInRotationInput) deckBuilderInRotationInput.disabled = isReadOnly;
    if (deckBuilderSearchInput) deckBuilderSearchInput.disabled = isReadOnly;
    if (deckBuilderTokenSearchInput) deckBuilderTokenSearchInput.disabled = isReadOnly;
    if (deckBuilderImportButton) deckBuilderImportButton.disabled = isReadOnly;
    if (deckBuilderTextList) deckBuilderTextList.disabled = isReadOnly;
    if (deckBuilderPreconSelect) deckBuilderPreconSelect.disabled = isReadOnly;
    if (deckBuilderPreconLoadButton) deckBuilderPreconLoadButton.disabled = isReadOnly || !deckBuilderPreconSelect?.value;
    if (deckBuilderSecretLairInput) deckBuilderSecretLairInput.disabled = isReadOnly;
    if (deckBuilderSecretLairLoadButton) deckBuilderSecretLairLoadButton.disabled = isReadOnly || !deckBuilderSecretLairInput?.value;
    if (deckBuilderUndoButton) {
      deckBuilderUndoButton.disabled = isReadOnly || ((deckBuilderUndoStacks[deck?.id || ''] || []).length === 0);
    }
    if (deckBuilderDiscardButton) {
      deckBuilderDiscardButton.hidden = isReadOnly || !deck?.id || isDeckUsedInGame(deck);
    }
    updateDeckBuilderSaveButton();
  }

  function setDeckBuilderSaveStatus(message, tone = 'muted') {
    if (!deckBuilderSaveStatus) return;
    deckBuilderSaveStatus.textContent = message;
    deckBuilderSaveStatus.classList.remove('status-muted', 'status-success', 'status-error', 'status-neutral');
    deckBuilderSaveStatus.classList.add(`status-${tone}`);
  }

  function flashDeckBuilderSaveConfirmation(message) {
    setDeckBuilderSaveStatus(message, 'success');
    if (deckBuilderSaveConfirmTimer) {
      clearTimeout(deckBuilderSaveConfirmTimer);
      deckBuilderSaveConfirmTimer = null;
    }
    if (deckBuilderSaveButton) {
      deckBuilderSaveButton.classList.remove('save-confirm-flash');
      void deckBuilderSaveButton.offsetWidth;
      deckBuilderSaveButton.classList.add('save-confirm-flash');
    }
    deckBuilderSaveConfirmTimer = setTimeout(() => {
      deckBuilderSaveConfirmTimer = null;
      if (deckBuilderSaveButton) deckBuilderSaveButton.classList.remove('save-confirm-flash');
      if (!deckBuilderHasUnsavedChanges) setDeckBuilderSaveStatus('Changes saved.', 'muted');
    }, 2600);
  }

  function getCurrentDeckBuilderSelectedCard() {
    const normalizedSelectedCard = normalizeDeckCardEntry(deckBuilderSelectedCard);
    if (normalizedSelectedCard) return normalizedSelectedCard;
    const serializedCard = deckBuilderSelection?.dataset.selectedCard || '';
    if (!serializedCard) return null;
    try {
      return normalizeDeckCardEntry(JSON.parse(serializedCard));
    } catch (error) {
      setDeckBuilderSaveStatus('Selected card data is invalid. Select the card again.', 'error');
      return null;
    }
  }

  function getInvalidDeckBuilderRating() {
    return deckBuilderRatingInputs.find(({ input, min, max, integer }) => {
      if (!input) return false;
      if (input.validity && !input.validity.valid) return true;
      return input.value !== '' && normalizeDeckRating(input.value, min, max, integer) === null;
    });
  }

  function applyDeckBuilderDraftMeta(deck) {
    if (!deck || !deckBuilderPage) return deck;
    const nextName = String(deckBuilderNameInput ? deckBuilderNameInput.value : deck.name || '').trim() || 'Untitled Deck';
    const powerInputValue = String(deckBuilderPowerInput?.value || '').trim();
    const nextPowerLevel = deckBuilderPowerInput ? normalizeDeckPowerLevel(powerInputValue) : normalizeDeckPowerLevel(deck.powerLevel);
    const nextInRotation = deckBuilderInRotationInput ? deckBuilderInRotationInput.checked : (deck.inRotation !== false);
    const ratings = {};
    deckBuilderRatingInputs.forEach(({ input, key, min, max, integer }) => {
      ratings[key] = input && (!input.validity || input.validity.valid)
        ? normalizeDeckRating(input.value, min, max, integer) : deck[key];
    });
    return { ...deck, name: nextName, powerLevel: nextPowerLevel, inRotation: nextInRotation, ...ratings };
  }

  function deckCardShowPartnerCommanderButton(deck, card) {
    if (!isCommanderEligibleCard(card)) return false;
    if (!deck?.commander) return true;
    if (!cardHasPairingMechanic(deck.commander)) return false;
    if (!cardHasPairingMechanic(card)) return false;
    return true;
  }

  function cardHasGenericPartner(card) {
    return getCardOracleTexts(card).some((text) => /\bpartner\b(?!\s+with\b)/i.test(text));
  }

  function getCardPartnerWithName(card) {
    for (const text of getCardOracleTexts(card)) {
      const match = text.match(/\bpartner with ([^\n(]+)/i);
      if (match) return match[1].trim();
    }
    return null;
  }

  function cardHasPartnerWith(card) {
    return Boolean(getCardPartnerWithName(card));
  }

  function cardHasFriendsForever(card) {
    return getCardOracleTexts(card).some((text) => /\bfriends forever\b/i.test(text));
  }

  function cardHasChooseABackground(card) {
    return getCardOracleTexts(card).some((text) => /\bchoose a background\b/i.test(text));
  }

  function cardIsBackground(card) {
    const texts = [
      String(card?.typeLine || ''),
      ...(Array.isArray(card?.cardFaces) ? card.cardFaces.map((face) => String(face?.typeLine || '')) : []),
    ];
    return texts.some((text) => /\bbackground\b/i.test(text));
  }

  function cardHasDoctorsCompanion(card) {
    return getCardOracleTexts(card).some((text) => /\bdoctor's companion\b/i.test(text));
  }

  function cardIsTheDoctor(card) {
    return /^the doctor$/i.test(String(card?.name || '').trim());
  }

  function getCardPairingMechanicLabel(card) {
    if (cardHasGenericPartner(card)) return 'Partner';
    if (cardHasPartnerWith(card)) return `Partner with ${getCardPartnerWithName(card)}`;
    if (cardHasFriendsForever(card)) return 'Friends forever';
    if (cardHasChooseABackground(card)) return 'Choose a Background';
    if (cardIsBackground(card)) return 'Background';
    if (cardHasDoctorsCompanion(card)) return "Doctor's companion";
    if (cardIsTheDoctor(card)) return 'The Doctor';
    return null;
  }

  function isCompatiblePartnerPair(card1, card2) {
    if (cardHasGenericPartner(card1) && cardHasGenericPartner(card2)) return true;
    const target1 = getCardPartnerWithName(card1);
    const target2 = getCardPartnerWithName(card2);
    if (target1 && target2 && getIdentityKey(target1) === getIdentityKey(card2.name) && getIdentityKey(target2) === getIdentityKey(card1.name)) {
      return true;
    }
    if (cardHasFriendsForever(card1) && cardHasFriendsForever(card2)) return true;
    if (cardHasChooseABackground(card1) && cardIsBackground(card2)) return true;
    if (cardHasChooseABackground(card2) && cardIsBackground(card1)) return true;
    if (cardHasDoctorsCompanion(card1) && cardIsTheDoctor(card2)) return true;
    if (cardHasDoctorsCompanion(card2) && cardIsTheDoctor(card1)) return true;
    return false;
  }

  function cardHasPairingMechanic(card) {
    return cardHasGenericPartner(card)
      || cardHasPartnerWith(card)
      || cardHasFriendsForever(card)
      || cardHasChooseABackground(card)
      || cardIsBackground(card)
      || cardHasDoctorsCompanion(card)
      || cardIsTheDoctor(card);
  }

  function isCommanderEligibleCard(card) {
    if (!card || isDeckCardBanned(card) || !card.isCommanderLegal) return false;
    const typeText = [
      String(card.typeLine || ''),
      ...(Array.isArray(card.cardFaces) ? card.cardFaces.map((face) => String(face?.typeLine || '')) : []),
    ].join(' ').toLowerCase();
    const rulesText = [
      String(card.oracleText || ''),
      ...(Array.isArray(card.cardFaces) ? card.cardFaces.map((face) => String(face?.oracleText || '')) : []),
    ].join(' ').toLowerCase();
    return (/\blegendary\b/.test(typeText) && /\bcreature\b/.test(typeText)) || /can be your commander/.test(rulesText);
  }

  function canSetCardAsCommanderForDeck(deck, card) {
    if (!isCommanderEligibleCard(card)) return false;
    if (!deck?.commander || deck.secondCommander) return true;
    return true;
  }

  function getDeckBuilderCardNameSet(deck) {
    const nameSet = new Set();
    if (deck?.commander?.name) nameSet.add(getIdentityKey(deck.commander.name));
    if (deck?.secondCommander?.name) nameSet.add(getIdentityKey(deck.secondCommander.name));
    (deck?.cards || []).forEach((card) => {
      if (card?.name) nameSet.add(getIdentityKey(card.name));
    });
    return nameSet;
  }

  async function resolveCommanderLegalCard(card) {
    if (!card || !card.name) return null;
    if (isCommanderEligibleCard(card)) return card;
    try {
      const refreshed = await fetchDeckCardByName(card.name);
      if (isCommanderEligibleCard(refreshed)) return refreshed;
    } catch (error) {
    }
    return null;
  }

  function warmDeckBuilderBasicLandCache() {
    const missingNames = BASIC_LAND_NAMES.filter((name) => !deckBuilderCardCache.has(name.toLowerCase()));
    if (!missingNames.length) {
      return Promise.resolve(new Map());
    }

    if (deckBuilderBasicLandWarmPromise) {
      return deckBuilderBasicLandWarmPromise;
    }
    if (deckBuilderBasicLandWarmAttempted) return Promise.resolve(new Map());

    deckBuilderBasicLandWarmAttempted = true;
    deckBuilderBasicLandWarmPromise = fetchDeckCardsByNamesBulk(missingNames)
      .catch((error) => {
        setDeckBuilderSaveStatus(error instanceof Error ? error.message : 'Unable to load basic lands.', 'error');
        return new Map();
      })
      .finally(() => {
        deckBuilderBasicLandWarmPromise = null;
      });

    return deckBuilderBasicLandWarmPromise;
  }

  function queueDeckBuilderMutation(task) {
    const runTask = async () => task();
    const queuedTask = deckBuilderMutationQueue.then(runTask, runTask);
    deckBuilderMutationQueue = queuedTask.catch(() => {});
    return queuedTask;
  }

  function stopDeckBuilderHoldRepeat() {
    if (deckBuilderHoldTimerId) {
      clearTimeout(deckBuilderHoldTimerId);
      deckBuilderHoldTimerId = null;
    }
    if (deckBuilderHoldIntervalId) {
      clearInterval(deckBuilderHoldIntervalId);
      deckBuilderHoldIntervalId = null;
    }
  }

  function getDeckBuilderBasicLandHoldAction(target) {
    const button = target?.closest?.('[data-add-basic], [data-remove-basic]');
    if (!button || button.disabled) {
      return null;
    }

    const addBasicName = String(button.dataset.addBasic || '').trim();
    if (addBasicName) {
      return () => {
        void addBasicLandToDeck(addBasicName);
      };
    }

    const removeBasicName = String(button.dataset.removeBasic || '').trim();
    if (removeBasicName) {
      return () => {
        removeBasicLandFromDeck(removeBasicName);
      };
    }

    return null;
  }

  function startDeckBuilderHoldRepeat(target, { applyInitialChange = false } = {}) {
    stopDeckBuilderHoldRepeat();

    const action = getDeckBuilderBasicLandHoldAction(target);
    if (!action) {
      return;
    }

    if (applyInitialChange) {
      action();
    }

    deckBuilderHoldTimerId = setTimeout(() => {
      deckBuilderHoldIntervalId = setInterval(() => {
        action();
      }, DECK_BUILDER_HOLD_REPEAT_INTERVAL_MS);
    }, DECK_BUILDER_HOLD_REPEAT_START_DELAY_MS);
  }

  async function addUnlimitedCopyCardToDeck(cardName) {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck) return;

    let card = deckBuilderCardCache.get(cardName.toLowerCase());
    if (!card) {
      const existing = (deck.cards || []).find((entry) => getIdentityKey(entry.name) === getIdentityKey(cardName));
      card = existing || null;
    }
    if (!card) {
      try {
        card = await fetchDeckCardByName(cardName);
      } catch (error) {
        setDeckBuilderSaveStatus(`Could not find ${cardName}.`, 'error');
        return;
      }
    }
    if (!card) {
      setDeckBuilderSaveStatus(`Could not find ${cardName}.`, 'error');
      return;
    }

    const latestDeck = ensureActiveDeckBuilderRecord();
    if (!latestDeck) return;

    persistDeckBuilderRecord({ ...latestDeck, cards: [...latestDeck.cards, { ...card, id: generateId() }] }, `${cardName} added.`, 'success', {
      skipFullRefresh: true,
      persistDelayMs: DECKS_RAPID_ACTION_PERSIST_DEBOUNCE_MS,
    });
  }

  async function addBasicLandToDeck(landName) {
    return queueDeckBuilderMutation(async () => {
      const deck = ensureActiveDeckBuilderRecord({ createIfMissing: true });
      if (!deck || !canCurrentUserEditDeck(deck)) return;
      let card = deckBuilderCardCache.get(landName.toLowerCase());
      if (!card) {
        await warmDeckBuilderBasicLandCache();
        card = deckBuilderCardCache.get(landName.toLowerCase());
      }
      if (!card) {
        try {
          card = await fetchDeckCardByName(landName);
        } catch (error) {
          setDeckBuilderSaveStatus(`Could not find ${landName}.`, 'error');
          return;
        }
      }
      if (!card) {
        setDeckBuilderSaveStatus(`Could not find ${landName}.`, 'error');
        return;
      }

      const latestDeck = ensureActiveDeckBuilderRecord({ createIfMissing: true });
      if (!latestDeck) return;

      persistDeckBuilderRecord({ ...latestDeck, cards: [...latestDeck.cards, { ...card, id: generateId() }] }, `${landName} added.`, 'success', {
        skipFullRefresh: true,
        persistDelayMs: DECKS_RAPID_ACTION_PERSIST_DEBOUNCE_MS,
      });
    });
  }

  function removeBasicLandFromDeck(landName) {
    return queueDeckBuilderMutation(() => {
      const deck = ensureActiveDeckBuilderRecord();
      if (!deck) return;

      const match = (deck.cards || []).find((card) => getIdentityKey(card?.name) === getIdentityKey(landName));
      if (!match?.id) return;

      removeDeckBuilderCard(match.id);
    });
  }

  async function fetchDeckCardArtOptions(card) {
    const oracleId = String(card?.oracleId || '').trim();
    const name = String(card?.name || '').trim();
    if (!oracleId && !name) return [];
    const params = new URLSearchParams({ mode: 'art', name, oracleId });
    const { prints } = await deckBuilderCardRequest(`/api/deck-cards?${params}`);
    return prints;
  }

  function getDeckBuilderArtCacheKey(card) {
    const oracleId = String(card?.oracleId || '').trim().toLowerCase();
    if (oracleId) return `oracle:${oracleId}`;
    const nameKey = getIdentityKey(card?.name || '');
    return nameKey ? `name:${nameKey}` : '';
  }

  function findDeckBuilderCardById(deck, cardId) {
    if (!deck || !cardId) return null;
    if (deck.commander?.id === cardId) return { zone: 'commander', card: deck.commander };
    if (deck.secondCommander?.id === cardId) return { zone: 'secondCommander', card: deck.secondCommander };

    const mainCard = (deck.cards || []).find((card) => card.id === cardId);
    if (mainCard) return { zone: 'cards', card: mainCard };
    const tokenCard = (deck.tokens || []).find((card) => card.id === cardId);
    if (tokenCard) return { zone: 'tokens', card: tokenCard };
    const maybeCard = (deck.maybeboard || []).find((card) => card.id === cardId);
    if (maybeCard) return { zone: 'maybeboard', card: maybeCard };
    return null;
  }

  async function openDeckBuilderArtPicker(cardId) {
    const deck = ensureActiveDeckBuilderRecord();
    const located = findDeckBuilderCardById(deck, cardId);
    if (!deck || !located?.card) return;

    const card = located.card;
    const cacheKey = getDeckBuilderArtCacheKey(card);
    deckBuilderArtPickerCardId = cardId;
    if (cacheKey && deckBuilderArtOptionsCache.has(cacheKey)) {
      deckBuilderArtPickerState = {
        status: 'ready', cardId, options: deckBuilderArtOptionsCache.get(cacheKey), message: '',
      };
      renderDeckBuilderCards(deck);
      return;
    }

    deckBuilderArtPickerState = { status: 'loading', cardId, options: [], message: 'Loading art options...' };
    renderDeckBuilderCards(deck);
    try {
      const options = await fetchDeckCardArtOptions(card);
      if (cacheKey) deckBuilderArtOptionsCache.set(cacheKey, options);
      deckBuilderArtPickerState = {
        status: 'ready',
        cardId,
        options,
        message: options.length ? '' : 'No alternate arts found for this card.',
      };
    } catch (error) {
      deckBuilderArtPickerState = {
        status: 'error',
        cardId,
        options: [],
        message: error instanceof Error ? error.message : 'Unable to load art options right now.',
      };
    }
    renderDeckBuilderCards(deck);
  }

  function applyDeckBuilderCardArt(cardId, print) {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck || !print || !cardId) return;

    const located = findDeckBuilderCardById(deck, cardId);
    const targetNameKey = getIdentityKey(located?.card?.name || '');
    const shouldApplyToSameNameCopies = located?.zone === 'cards' && Boolean(targetNameKey) && allowsMultipleCopies(located.card);
    const applyPrint = (card) => ({
      ...card,
      imageUri: String(print.imageUri || card.imageUri || '').trim(),
      imageLargeUri: String(print.imageLargeUri || card.imageLargeUri || '').trim(),
      cardFaces: Array.isArray(print.cardFaces) && print.cardFaces.length ? print.cardFaces : (card.cardFaces || []),
      scryfallUri: String(print.scryfallUri || card.scryfallUri || '').trim(),
    });

    let changed = false;
    const nextCommander = deck.commander?.id === cardId ? applyPrint(deck.commander) : deck.commander;
    changed = changed || Boolean(deck.commander?.id === cardId);
    const nextSecondCommander = deck.secondCommander?.id === cardId ? applyPrint(deck.secondCommander) : deck.secondCommander;
    changed = changed || Boolean(deck.secondCommander?.id === cardId);
    const updateList = (list) => (list || []).map((card) => {
      const matchesById = card.id === cardId;
      const matchesSameNameCopy = shouldApplyToSameNameCopies && getIdentityKey(card.name) === targetNameKey;
      if (!matchesById && !matchesSameNameCopy) return card;
      changed = true;
      return applyPrint(card);
    });

    const nextDeck = {
      ...deck,
      commander: nextCommander,
      secondCommander: nextSecondCommander,
      cards: updateList(deck.cards),
      tokens: updateList(deck.tokens),
      maybeboard: updateList(deck.maybeboard),
    };
    if (changed) persistDeckBuilderRecord(nextDeck, 'Card art updated.');
  }

  async function selectDeckCardByName(cardName, deckCardId = '') {
    try {
      const card = await fetchDeckCardByName(cardName);
      if (!card) return;
      deckBuilderSelectedCard = card;
      deckBuilderSelectedFaceIndex = 0;
      if (deckCardId && card.cardFaces?.length > 1) applyDeckBuilderCardArt(deckCardId, card);
      if (deckBuilderSearchResults) {
        deckBuilderSearchResults.innerHTML = '';
        deckBuilderSearchResults.hidden = true;
      }
      renderDeckBuilderSelection();
    } catch (error) {
      console.warn('Failed to select deck card:', error);
    }
  }

  function getDeckImportSectionType(value) {
    const normalized = String(value || '').toLowerCase();
    if (!normalized) {
      return '';
    }

    if (normalized.includes('command zone') || normalized.includes('commander')) {
      return 'commander';
    }

    if (normalized.includes('maybeboard') || normalized.includes('sideboard') || normalized.includes('considering') || normalized.includes('wishlist')) {
      return 'maybeboard';
    }

    if (normalized.includes('token')) {
      return 'tokens';
    }

    if (normalized.includes('mainboard') || normalized.includes('main board') || normalized.includes('deck')) {
      return 'deck';
    }

    return '';
  }

  function getDeckImportLineEntry(value) {
    const line = String(value || '').trim().replace(/^[-*]\s+/, '');
    if (!line) {
      return null;
    }

    let section = '';
    let working = line;

    const sideboardPrefix = working.match(/^(sb|sideboard)\s*:\s*(.+)$/i);
    if (sideboardPrefix) {
      section = 'maybeboard';
      working = sideboardPrefix[2].trim();
    }

    const commanderPrefix = working.match(/^(cmdr|commander|command\s*zone)\s*:\s*(.+)$/i);
    if (commanderPrefix) {
      section = 'commander';
      working = commanderPrefix[2].trim();
    }

    let count = 1;
    let name = '';

    const csvLeadingCount = working.match(/^(\d+)\s*,\s*(.+)$/);
    const leadingCount = working.match(/^(\d+)\s*x?\s+(.+)$/i);
    const compactLeadingCount = working.match(/^(\d+)x\s*(.+)$/i);
    const trailingCount = working.match(/^(.+?)\s+x\s*(\d+)$/i);

    if (csvLeadingCount) {
      count = Math.max(1, parseInt(csvLeadingCount[1], 10));
      name = csvLeadingCount[2].trim();
    } else if (leadingCount) {
      count = Math.max(1, parseInt(leadingCount[1], 10));
      name = leadingCount[2].trim();
    } else if (compactLeadingCount) {
      count = Math.max(1, parseInt(compactLeadingCount[1], 10));
      name = compactLeadingCount[2].trim();
    } else if (trailingCount) {
      count = Math.max(1, parseInt(trailingCount[2], 10));
      name = trailingCount[1].trim();
    } else {
      name = working.trim();
    }

    if (!name) {
      return null;
    }

    name = name
      .replace(/\s*\[[^\]]*\]\s*/g, ' ')
      .replace(/\s*\*[^*]+\*\s*/g, ' ')
      .replace(/\s*\([A-Za-z0-9]{2,}\)\s*\d+[A-Za-z]*$/i, '')
      .replace(/\s+\d+[A-Za-z]*$/i, '')
      .replace(/\s+#.*$/, '')
      .replace(/^"|"$/g, '')
      .replace(/\s+/g, ' ')
      .trim();

    if (!name) {
      return null;
    }

    if (/\s*\(Commander\)\s*$/i.test(name)) {
      section = 'commander';
      name = name.replace(/\s*\(Commander\)\s*$/i, '').trim();
    }

    return { name, count, section };
  }

  function parseDeckTextList(text) {
    const commanderNames = [];
    let currentSection = 'deck';
    let hasMaybeboardSection = false;
    let hasTokenSection = false;
    const deckCounts = new Map();
    const deckNames = new Map();
    const maybeboardCounts = new Map();
    const maybeboardNames = new Map();
    const tokenCounts = new Map();
    const tokenNames = new Map();

    const addEntry = (countsMap, namesMap, name, count) => {
      const key = getIdentityKey(name);
      if (!key) {
        return;
      }
      countsMap.set(key, (countsMap.get(key) || 0) + Math.max(1, count));
      if (!namesMap.has(key)) {
        namesMap.set(key, name);
      }
    };

    String(text || '').split(/\r?\n/).forEach((line) => {
      const trimmed = String(line || '').trim();
      if (!trimmed) {
        return;
      }

      const headerLine = trimmed.replace(/^\/\/\s*|^#\s*/, '').trim();
      const explicitHeader = getDeckImportSectionType(headerLine.replace(/:$/, ''));
      if (explicitHeader && /^([a-z\s]+:?|\[[^\]]+\])$/i.test(headerLine)) {
        currentSection = explicitHeader;
        if (explicitHeader === 'maybeboard') {
          hasMaybeboardSection = true;
        }
        if (explicitHeader === 'tokens') {
          hasTokenSection = true;
        }
        return;
      }

      if (trimmed.startsWith('//') || trimmed.startsWith('#')) {
        const sectionFromComment = getDeckImportSectionType(headerLine);
        if (sectionFromComment) {
          currentSection = sectionFromComment;
          if (sectionFromComment === 'maybeboard') {
            hasMaybeboardSection = true;
          }
          if (sectionFromComment === 'tokens') {
            hasTokenSection = true;
          }
        }
        return;
      }

      const parsed = getDeckImportLineEntry(trimmed);
      if (!parsed) {
        return;
      }

      const entrySection = parsed.section || currentSection;
      if (entrySection === 'commander') {
        commanderNames.push(parsed.name);
        return;
      }

      if (entrySection === 'maybeboard') {
        hasMaybeboardSection = true;
        addEntry(maybeboardCounts, maybeboardNames, parsed.name, parsed.count);
        return;
      }

      if (entrySection === 'tokens') {
        hasTokenSection = true;
        addEntry(tokenCounts, tokenNames, parsed.name, parsed.count);
        return;
      }

      addEntry(deckCounts, deckNames, parsed.name, parsed.count);
    });

    const toEntries = (countsMap, namesMap) => [...countsMap.entries()].map(([key, count]) => ({
      name: namesMap.get(key) || key,
      count,
    }));

    return {
      commanderNames,
      entries: toEntries(deckCounts, deckNames),
      maybeboardEntries: toEntries(maybeboardCounts, maybeboardNames),
      tokenEntries: toEntries(tokenCounts, tokenNames),
      hasMaybeboardSection,
      hasTokenSection,
    };
  }

  function getDeckImportNameVariants(name) {
    const raw = String(name || '').trim();
    if (!raw) {
      return [];
    }

    const variants = [];
    const pushVariant = (value) => {
      const normalized = String(value || '').replace(/\s+/g, ' ').trim();
      if (!normalized) {
        return;
      }
      const key = normalized.toLowerCase();
      if (!variants.some((entry) => entry.toLowerCase() === key)) {
        variants.push(normalized);
      }
    };

    pushVariant(raw);
    pushVariant(raw.replace(/[’‘`´]/g, "'"));
    pushVariant(raw.split(/\s*\/\/\s*/)[0]);
    pushVariant(raw.replace(/\s+\([A-Za-z0-9]+\)\s+\d+[A-Za-z]*$/i, ''));
    pushVariant(raw.replace(/\s+\d+[A-Za-z]*$/i, ''));

    return variants;
  }

  function getPrimaryDeckImportLookupName(name) {
    const variants = getDeckImportNameVariants(name);
    return variants.find((value) => !value.includes('//')) || variants[0] || String(name || '').trim();
  }

  function getBulkResolvedImportCard(entryName, bulkCardsByQuery) {
    const variants = getDeckImportNameVariants(entryName);
    for (let i = 0; i < variants.length; i += 1) {
      const key = getIdentityKey(variants[i]);
      if (!key) {
        continue;
      }

      const card = bulkCardsByQuery.get(key);
      if (card) {
        return card;
      }
    }

    return null;
  }

  async function fetchDeckCardForImport(name) {
    const candidates = getDeckImportNameVariants(name);
    for (let i = 0; i < candidates.length; i += 1) {
      const card = await fetchDeckCardByName(candidates[i]);
      if (card) return card;
    }

    return null;
  }

  async function fetchPreconList() {
    if (!deckBuilderPreconCatalogPromise) {
      deckBuilderPreconCatalogPromise = fetch('https://mtgjson.com/api/v5/DeckList.json')
        .then(async (response) => {
          if (!response.ok) throw new Error(`Failed to load precon list (${response.status})`);
          return response.json();
        })
        .then((payload) => (Array.isArray(payload?.data) ? payload.data : [])
          .filter((deck) => deck.type === 'Commander Deck' && deck.fileName)
          .sort((first, second) => String(second.releaseDate || '').localeCompare(String(first.releaseDate || ''))))
        .catch((error) => {
          deckBuilderPreconCatalogPromise = null;
          throw error;
        });
    }
    return deckBuilderPreconCatalogPromise;
  }

  async function loadPreconDeckText(fileName) {
    const res = await fetch(`https://mtgjson.com/api/v5/decks/${encodeURIComponent(fileName)}.json`);
    if (!res.ok) throw new Error(`Failed to load deck (${res.status})`);
    const json = await res.json();
    const data = json.data || {};
    const lines = [];
    const commanders = data.commander || [];
    if (commanders.length) {
      lines.push('Commander:');
      commanders.forEach((card) => lines.push(`${card.count || 1} ${card.name}`));
      lines.push('');
    }
    lines.push('Deck:');
    (data.mainBoard || []).forEach((card) => lines.push(`${card.count || 1} ${card.name}`));
    return lines.join('\n');
  }

  async function fetchSecretLairCatalog() {
    if (!deckBuilderSecretLairCatalogPromise) {
      deckBuilderSecretLairCatalogPromise = fetch('https://mtgjson.com/api/v5/SLD.json')
        .then(async (response) => {
          if (!response.ok) throw new Error(`Failed to load Secret Lair products (${response.status})`);
          return response.json();
        })
        .then((payload) => {
          const data = payload?.data || {};
          const decksByName = new Map(
            (Array.isArray(data.decks) ? data.decks : [])
              .map((deck) => [getIdentityKey(deck?.name), deck])
              .filter(([key]) => key)
          );
          const products = (Array.isArray(data.sealedProduct) ? data.sealedProduct : [])
            .filter((product) => product.subtype === 'secret_lair')
            .filter((product) => (product.contents?.deck || []).some((deck) => decksByName.has(getIdentityKey(deck?.name))))
            .sort((first, second) => String(second.releaseDate || '').localeCompare(String(first.releaseDate || '')));
          const cardsByUuid = new Map(
            [...(data.cards || []), ...(data.tokens || [])]
              .filter((card) => card?.uuid)
              .map((card) => [String(card.uuid), card])
          );
          return { products, decksByName, cardsByUuid };
        })
        .catch((error) => {
          deckBuilderSecretLairCatalogPromise = null;
          throw error;
        });
    }
    return deckBuilderSecretLairCatalogPromise;
  }

  function getMtgJsonDeckEntriesText(entries, cardsByUuid) {
    return (Array.isArray(entries) ? entries : [])
      .map((entry) => {
        const card = cardsByUuid.get(String(entry?.uuid || ''));
        const name = String(card?.name || entry?.name || '').trim();
        const count = Number.isFinite(Number(entry?.count)) ? Math.max(1, Number(entry.count)) : 1;
        return name ? `${count} ${name}` : '';
      })
      .filter(Boolean);
  }

  async function loadSecretLairDeckText(productName) {
    const catalog = await fetchSecretLairCatalog();
    const product = catalog.products.find((entry) => entry.name === productName);
    if (!product) throw new Error('Secret Lair product was not found.');

    const decks = (product.contents?.deck || [])
      .map((entry) => catalog.decksByName.get(getIdentityKey(entry?.name)))
      .filter(Boolean);
    if (!decks.length) throw new Error('No card list was found for this Secret Lair product.');

    const commanders = decks.flatMap((deck) => getMtgJsonDeckEntriesText(deck.commander, catalog.cardsByUuid));
    const mainBoard = decks.flatMap((deck) => getMtgJsonDeckEntriesText(deck.mainBoard, catalog.cardsByUuid));
    const maybeboard = decks.flatMap((deck) => getMtgJsonDeckEntriesText(deck.sideBoard, catalog.cardsByUuid));
    const tokens = decks.flatMap((deck) => getMtgJsonDeckEntriesText(deck.tokens, catalog.cardsByUuid));
    const lines = [];
    if (commanders.length) lines.push('Commander:', ...commanders, '');
    if (mainBoard.length) lines.push('Deck:', ...mainBoard);
    if (maybeboard.length) lines.push('', 'Maybeboard:', ...maybeboard);
    if (tokens.length) lines.push('', 'Tokens:', ...tokens);
    if (!lines.length) throw new Error('No card list was found for this Secret Lair product.');
    return lines.join('\n');
  }

  function renderDeckBuilderProductMenu(input, menu, options, { loading = false, errorMessage = '' } = {}) {
    if (!input || !menu) return;
    if (loading) {
      menu.innerHTML = '<div class="dropdown-empty">Loading products…</div>';
    } else if (errorMessage) {
      menu.innerHTML = `<div class="dropdown-empty">${escapeHtml(errorMessage)}</div>`;
    } else {
      const query = String(input.value || '').trim().toLocaleLowerCase();
      const matches = options.filter((option) => !query || option.label.toLocaleLowerCase().includes(query));
      const visibleOptions = query || isMobileDropdownMode() ? matches : matches.slice(0, 100);
      menu.innerHTML = visibleOptions.length
        ? visibleOptions.map((option) => `<div class="dropdown-item" data-value="${escapeHtml(option.label)}">${escapeHtml(option.label)}</div>`).join('')
        : '<div class="dropdown-empty">No products match this search.</div>';
      if (!query && matches.length > visibleOptions.length) {
        menu.insertAdjacentHTML('beforeend', `<div class="dropdown-empty">Type to filter ${matches.length} products.</div>`);
      }
    }
    syncMobileLookupSelect(menu.closest('.combined-input-wrapper'));
  }

  function getDeckBuilderPreconOptions(decks) {
    const options = decks.map((deck) => ({
      value: deck.fileName,
      label: `${deck.name} (${deck.code})`,
    }));
    const counts = new Map();
    options.forEach((option) => counts.set(option.label, (counts.get(option.label) || 0) + 1));
    return options.map((option) => counts.get(option.label) > 1
      ? { ...option, label: `${option.label} - ${option.value}` }
      : option);
  }

  function getDeckBuilderSecretLairOptions(products) {
    return products.map((product) => ({
      value: product.name,
      label: `${product.name}${product.releaseDate ? ` (${String(product.releaseDate).slice(0, 4)})` : ''}`,
    }));
  }

  async function loadDeckBuilderPreconOptions() {
    if (!deckBuilderPreconSelect || !deckBuilderPreconMenu) return;
    renderDeckBuilderProductMenu(deckBuilderPreconSelect, deckBuilderPreconMenu, [], { loading: true });
    try {
      const options = getDeckBuilderPreconOptions(await fetchPreconList());
      deckBuilderPreconOptions = options;
      renderDeckBuilderProductMenu(deckBuilderPreconSelect, deckBuilderPreconMenu, options);
      updateDeckBuilderProductLoadButtons();
    } catch (error) {
      renderDeckBuilderProductMenu(deckBuilderPreconSelect, deckBuilderPreconMenu, [], {
        errorMessage: 'Precon catalog could not be loaded. Focus here to retry.',
      });
      setDeckBuilderImportStatus(error instanceof Error ? error.message : 'Failed to load precons.', 'error');
    }
  }

  async function loadDeckBuilderSecretLairOptions() {
    if (!deckBuilderSecretLairInput || !deckBuilderSecretLairMenu) return;
    renderDeckBuilderProductMenu(deckBuilderSecretLairInput, deckBuilderSecretLairMenu, [], { loading: true });
    try {
      const catalog = await fetchSecretLairCatalog();
      const options = getDeckBuilderSecretLairOptions(catalog.products);
      deckBuilderSecretLairOptions = options;
      renderDeckBuilderProductMenu(deckBuilderSecretLairInput, deckBuilderSecretLairMenu, options);
      updateDeckBuilderProductLoadButtons();
    } catch (error) {
      renderDeckBuilderProductMenu(deckBuilderSecretLairInput, deckBuilderSecretLairMenu, [], {
        errorMessage: 'Secret Lair catalog could not be loaded. Focus here to retry.',
      });
      setDeckBuilderImportStatus(error instanceof Error ? error.message : 'Failed to load Secret Lair products.', 'error');
    }
  }

  function updateDeckBuilderProductLoadButtons() {
    const deck = ensureActiveDeckBuilderRecord();
    const isReadOnly = Boolean(deck) && !canCurrentUserEditDeck(deck);
    const preconIsSelected = Boolean(deckBuilderPreconOptions?.some((option) => option.label === deckBuilderPreconSelect?.value));
    const secretLairIsSelected = Boolean(deckBuilderSecretLairOptions?.some((option) => option.label === deckBuilderSecretLairInput?.value));
    if (deckBuilderPreconLoadButton) deckBuilderPreconLoadButton.disabled = isReadOnly || !preconIsSelected;
    if (deckBuilderSecretLairLoadButton) deckBuilderSecretLairLoadButton.disabled = isReadOnly || !secretLairIsSelected;
  }

  function setDeckBuilderSearchStatus(message, tone = 'muted') {
    if (!deckBuilderSearchStatus) {
      return;
    }

    deckBuilderSearchStatus.textContent = message;
    deckBuilderSearchStatus.classList.remove('status-muted', 'status-success', 'status-error', 'status-neutral');
    deckBuilderSearchStatus.classList.add(`status-${tone}`);
  }

  function renderDeckBuilderSearchResults() {
    if (!deckBuilderSearchResults) {
      return;
    }

    if (!deckBuilderSearchResultsState.length) {
      deckBuilderSearchResults.innerHTML = '';
      deckBuilderSearchResults.hidden = true;
      return;
    }

    deckBuilderSearchResults.innerHTML = deckBuilderSearchResultsState
      .map((name) => `<button type="button" class="deck-search-result" data-name="${escapeHtml(name)}">${escapeHtml(name)}</button>`)
      .join('');
    deckBuilderSearchResults.hidden = false;
  }

  async function runDeckBuilderSearch(query) {
    const normalizedQuery = String(query || '').trim();
    const requestId = deckBuilderSearchRequestId + 1;
    deckBuilderSearchRequestId = requestId;

    if (normalizedQuery.length < 3) {
      deckBuilderSearchLoading = false;
      deckBuilderSearchResultsState = [];
      renderDeckBuilderSearchResults();
      setDeckBuilderSearchStatus('Type at least 3 characters to search for a card.', 'muted');
      return;
    }

    deckBuilderSearchLoading = true;
    setDeckBuilderSearchStatus(`Searching for ${normalizedQuery}...`, 'neutral');

    try {
      const results = await fetchDeckSearchResultsList(normalizedQuery);
      if (requestId !== deckBuilderSearchRequestId) {
        return;
      }

      deckBuilderSearchLoading = false;
      deckBuilderSearchResultsState = results;
      renderDeckBuilderSearchResults();
      setDeckBuilderSearchStatus(results.length ? `Found ${results.length} matching cards.` : 'No cards matched that search.', results.length ? 'success' : 'muted');
    } catch (error) {
      if (requestId !== deckBuilderSearchRequestId) {
        return;
      }

      deckBuilderSearchLoading = false;
      deckBuilderSearchResultsState = [];
      renderDeckBuilderSearchResults();
      setDeckBuilderSearchStatus(error instanceof Error ? error.message : 'Unable to search cards right now.', 'error');
    }
  }

  function queueDeckBuilderSearch(query) {
    if (deckBuilderSearchTimer) {
      clearTimeout(deckBuilderSearchTimer);
    }

    deckBuilderSearchTimer = setTimeout(() => {
      deckBuilderSearchTimer = null;
      runDeckBuilderSearch(query);
    }, 320);
  }

  async function selectDeckBuilderSearchResult(name) {
    const normalizedName = String(name || '').trim();
    if (!normalizedName) {
      return;
    }

    setDeckBuilderSearchStatus(`Loading ${normalizedName}...`, 'neutral');
    deckBuilderSelectedCard = null;
    try {
      const card = await fetchDeckCardByName(normalizedName);
      if (!card) {
        setDeckBuilderSearchStatus(`${normalizedName} was not found.`, 'error');
        renderDeckBuilderSelection();
        return;
      }
      if (card.isToken) {
        setDeckBuilderSearchStatus('That is a token card. Use Token Search to add it to the token pool.', 'error');
        return;
      }
      deckBuilderSelectedFaceIndex = 0;
      deckBuilderSelectedCard = card;
      renderDeckBuilderSelection();
      setDeckBuilderSearchStatus(`${normalizedName} loaded. Choose Add to Deck or Add to Maybeboard.`, 'success');
    } catch (error) {
      setDeckBuilderSearchStatus(error instanceof Error ? error.message : 'Unable to load that card right now.', 'error');
    }
  }

  async function selectAndAddDeckSearchResult(name) {
    const normalizedName = String(name || '').trim();
    if (!normalizedName) {
      return;
    }

    setDeckBuilderSearchStatus(`Adding ${normalizedName}...`, 'neutral');
    deckBuilderSelectedCard = null;
    try {
      const card = await fetchDeckCardByName(normalizedName);
      if (!card) {
        setDeckBuilderSearchStatus(`${normalizedName} was not found.`, 'error');
        renderDeckBuilderSelection();
        return;
      }
      if (card.isToken) {
        setDeckBuilderSearchStatus('That is a token card. Use Token Search to add it to the token pool.', 'error');
        return;
      }
      deckBuilderSelectedCard = card;
      renderDeckBuilderSelection();
      await addSelectedCardToDeck();
      if (deckBuilderSearchInput) {
        deckBuilderSearchInput.value = '';
      }
      deckBuilderSearchResultsState = [];
      renderDeckBuilderSearchResults();
      setDeckBuilderSearchStatus('Search for a card to preview it before adding it to the deck.', 'muted');
    } catch (error) {
      setDeckBuilderSearchStatus(error instanceof Error ? error.message : 'Unable to load that card right now.', 'error');
    }
  }

  function setDeckBuilderTokenSearchStatus(message, tone = 'muted') {
    if (!deckBuilderTokenSearchStatus) {
      return;
    }

    deckBuilderTokenSearchStatus.textContent = message;
    deckBuilderTokenSearchStatus.classList.remove('status-muted', 'status-success', 'status-error', 'status-neutral');
    deckBuilderTokenSearchStatus.classList.add(`status-${tone}`);
  }

  function renderDeckBuilderTokenSearchResults() {
    if (!deckBuilderTokenSearchResults) {
      return;
    }

    if (!deckBuilderTokenSearchResultsState.length) {
      deckBuilderTokenSearchResults.innerHTML = '';
      deckBuilderTokenSearchResults.hidden = true;
      return;
    }

    deckBuilderTokenSearchResults.innerHTML = deckBuilderTokenSearchResultsState
      .map((name) => `<button type="button" class="deck-search-result" data-token-name="${escapeHtml(name)}">${escapeHtml(name)}</button>`)
      .join('');
    deckBuilderTokenSearchResults.hidden = false;
  }

  async function fetchTokenSearchResultsList(query, requestId) {
    const normalizedQuery = String(query || '').trim().toLowerCase();
    if (!normalizedQuery) {
      return [];
    }

    const { names } = await deckBuilderCardRequest(`/api/deck-cards?mode=tokens&q=${encodeURIComponent(query)}`, undefined,
      () => requestId === deckBuilderTokenSearchRequestId);
    return names;
  }

  async function runDeckBuilderTokenSearch(query) {
    const normalizedQuery = String(query || '').trim();
    const requestId = deckBuilderTokenSearchRequestId + 1;
    deckBuilderTokenSearchRequestId = requestId;

    if (normalizedQuery.length < 3) {
      deckBuilderTokenSearchLoading = false;
      deckBuilderTokenSearchResultsState = [];
      renderDeckBuilderTokenSearchResults();
      setDeckBuilderTokenSearchStatus('Type at least 3 characters to search tokens.', 'muted');
      return;
    }

    deckBuilderTokenSearchLoading = true;
    setDeckBuilderTokenSearchStatus(`Searching token cards for ${normalizedQuery}...`, 'neutral');

    try {
      const results = await fetchTokenSearchResultsList(normalizedQuery, requestId);
      if (requestId !== deckBuilderTokenSearchRequestId) {
        return;
      }

      deckBuilderTokenSearchLoading = false;
      deckBuilderTokenSearchResultsState = results;
      renderDeckBuilderTokenSearchResults();
      setDeckBuilderTokenSearchStatus(results.length ? `Found ${results.length} matching token cards.` : 'No token cards matched that search.', results.length ? 'success' : 'muted');
    } catch (error) {
      if (requestId !== deckBuilderTokenSearchRequestId) {
        return;
      }

      deckBuilderTokenSearchLoading = false;
      deckBuilderTokenSearchResultsState = [];
      renderDeckBuilderTokenSearchResults();
      setDeckBuilderTokenSearchStatus(error instanceof Error ? error.message : 'Unable to search token cards right now.', 'error');
    }
  }

  function queueDeckBuilderTokenSearch(query) {
    deckBuilderTokenSearchRequestId += 1;
    if (deckBuilderTokenSearchTimer) {
      clearTimeout(deckBuilderTokenSearchTimer);
    }

    deckBuilderTokenSearchTimer = setTimeout(() => {
      deckBuilderTokenSearchTimer = null;
      runDeckBuilderTokenSearch(query);
    }, 320);
  }

  async function selectAndAddDeckTokenSearchResult(name) {
    const normalizedName = String(name || '').trim();
    if (!normalizedName) {
      return;
    }

    setDeckBuilderTokenSearchStatus(`Adding ${normalizedName} to tokens...`, 'neutral');
    try {
      const result = await deckBuilderCardRequest(`/api/deck-cards?mode=token-card&name=${encodeURIComponent(normalizedName)}`);
      deckBuilderSelectedCard = result.card;
      if (!deckBuilderSelectedCard?.isToken) {
        setDeckBuilderTokenSearchStatus(`${normalizedName} is not a token card.`, 'error');
        return;
      }

      await addSelectedCardToTokens();
      if (deckBuilderTokenSearchInput) {
        deckBuilderTokenSearchInput.value = '';
      }
      deckBuilderTokenSearchResultsState = [];
      renderDeckBuilderTokenSearchResults();
    } catch (error) {
      setDeckBuilderTokenSearchStatus(error instanceof Error ? error.message : 'Unable to load that token right now.', 'error');
    }
  }

  async function addSelectedCardToDeck() {
    const deck = ensureActiveDeckBuilderRecord({ createIfMissing: true });
    const card = getCurrentDeckBuilderSelectedCard();
    if (!deck) {
      setDeckBuilderSaveStatus('Unable to open or create a deck right now.', 'error');
      return;
    }

    if (!card) {
      setDeckBuilderSaveStatus('Select a card first, then try Add to Deck again.', 'error');
      return;
    }

    if (card.isToken) {
      await promptLiveAlert('Token cards can only be added to the Tokens section.', 'Token card');
      return;
    }

    const isMultiAllowed = allowsMultipleCopies(card);
    const cardNameKey = getIdentityKey(card.name);
    const deckCardNameSet = getDeckBuilderCardNameSet(deck);

    if (!isMultiAllowed && deckCardNameSet.has(cardNameKey)) {
      const isCommanderMatch = (deck.commander && getIdentityKey(deck.commander.name) === cardNameKey)
        || (deck.secondCommander && getIdentityKey(deck.secondCommander.name) === cardNameKey);
      const message = isCommanderMatch
        ? `${card.name} is already set as commander and cannot also be in the main deck.`
        : `${card.name} is already in this deck. Only basic lands and cards that explicitly allow multiple copies can be added more than once.`;
      await promptLiveAlert(message, 'Duplicate card');
      return;
    }

    persistDeckBuilderRecord({
      ...deck,
      cards: [...deck.cards, { ...card, id: generateId() }],
    }, `${card.name} added to ${deck.name}.`);
  }

  async function addSelectedCardToMaybeboard() {
    const deck = ensureActiveDeckBuilderRecord({ createIfMissing: true });
    const card = getCurrentDeckBuilderSelectedCard();
    if (!deck) {
      setDeckBuilderSaveStatus('Unable to open or create a deck right now.', 'error');
      return;
    }

    if (!card) {
      setDeckBuilderSaveStatus('Select a card first, then try Add to Maybeboard again.', 'error');
      return;
    }

    if (!await addCardToMaybeboard(deck, card)) return;
    deckBuilderSelectedCard = null;
    renderDeckBuilderSelection();
  }

  async function addCardToMaybeboard(deck, card) {
    if (!canCurrentUserEditDeck(deck)) {
      setDeckBuilderSaveStatus(getDeckReadOnlyMessage(deck), 'error');
      return false;
    }
    if (card.isToken) {
      await promptLiveAlert('Token cards can only be added to the Tokens section.', 'Token card');
      return false;
    }

    const cardNameKey = getIdentityKey(card.name);
    const existsInMaybeboard = (deck.maybeboard || []).some((entry) => getIdentityKey(entry.name) === cardNameKey);
    if (existsInMaybeboard) {
      setDeckBuilderSaveStatus(`${card.name} is already in the maybeboard.`, 'neutral');
      return false;
    }

    persistDeckBuilderRecord({
      ...deck,
      maybeboard: [...(deck.maybeboard || []), card],
    }, `${card.name} added to maybeboard.`);
    return true;
  }

  async function addSelectedCardToTokens() {
    const deck = ensureActiveDeckBuilderRecord({ createIfMissing: true });
    const card = getCurrentDeckBuilderSelectedCard();
    if (!deck) {
      setDeckBuilderSaveStatus('Unable to open or create a deck right now.', 'error');
      return;
    }

    if (!card) {
      setDeckBuilderSaveStatus('Select a card first, then try Add to Tokens again.', 'error');
      return;
    }

    if (!card.isToken) {
      await promptLiveAlert('Only token cards can be added to the Tokens section.', 'Token card');
      return;
    }

    const existingTokens = Array.isArray(deck.tokens) ? [...deck.tokens] : [];
    const cardKey = getIdentityKey(card.name);
    const existingToken = existingTokens.find((entry) => getIdentityKey(entry.name) === cardKey);
    if (existingToken) {
      const updatedTokens = existingTokens.map((entry) => {
        if (getIdentityKey(entry.name) !== cardKey) {
          return entry;
        }
        return {
          ...entry,
          count: (Number.isFinite(Number(entry.count)) ? Math.max(1, Number(entry.count)) : 1) + 1,
        };
      });
      persistDeckBuilderRecord({
        ...deck,
        tokens: updatedTokens,
      }, `${card.name} quantity increased in tokens.`);
      return;
    }

    persistDeckBuilderRecord({
      ...deck,
      tokens: [...existingTokens, { ...card, count: 1 }],
    }, `${card.name} added to tokens.`);
  }

  async function setSelectedCardAsCommander() {
    const deck = ensureActiveDeckBuilderRecord({ createIfMissing: true });
    const selectedCard = getCurrentDeckBuilderSelectedCard();
    if (!deck) {
      setDeckBuilderSaveStatus('Unable to open or create a deck right now.', 'error');
      return;
    }

    if (!selectedCard) {
      setDeckBuilderSaveStatus('Select a card first, then try Set as Commander again.', 'error');
      return;
    }

    const card = await resolveCommanderLegalCard(selectedCard);
    if (!card) {
      await promptLiveAlert(`${selectedCard.name} is not legal as a commander.`, 'Commander legality');
      return;
    }

    const selectedDeckCard = deck.cards.find((entry) => entry.id === deckBuilderSelectedDeckCardId
      && getIdentityKey(entry.name) === getIdentityKey(card.name)) || null;
    const duplicateInDeck = deck.cards.some((entry) => getIdentityKey(entry.name) === getIdentityKey(card.name)
      && entry.id !== selectedDeckCard?.id);
    if (duplicateInDeck) {
      await promptLiveAlert(`${card.name} is already in the main deck. Remove it there before setting it as commander.`, 'Duplicate card');
      return;
    }

    if (!deck.commander) {
      const nextDeck = applyDeckBuilderDraftMeta(deck);
      deckBuilderSelectedDeckCardId = null;
      const nextCards = selectedDeckCard
        ? deck.cards.filter((entry) => entry.id !== selectedDeckCard.id)
        : deck.cards;
      persistDeckBuilderRecord({ ...nextDeck, commander: card, cards: nextCards }, `${card.name} set as commander.`);
      return;
    }

    if (getIdentityKey(deck.commander.name) === getIdentityKey(card.name)) {
      return;
    }

    if (deck.secondCommander && getIdentityKey(deck.secondCommander.name) === getIdentityKey(card.name)) {
      return;
    }

    if (!deck.secondCommander && isCompatiblePartnerPair(deck.commander, card)) {
      const nextDeck = applyDeckBuilderDraftMeta(deck);
      persistDeckBuilderRecord({ ...nextDeck, secondCommander: card }, `${card.name} added as partner commander.`);
      return;
    }

    if (!deck.secondCommander && (cardHasPairingMechanic(card) || cardHasPairingMechanic(deck.commander))) {
      const c1Label = getCardPairingMechanicLabel(deck.commander);
      const c2Label = getCardPairingMechanicLabel(card);
      const detail = c1Label && c2Label
        ? `${deck.commander.name} has "${c1Label}" and ${card.name} has "${c2Label}" — these mechanics are not compatible with each other.`
        : c1Label
          ? `${deck.commander.name} has "${c1Label}" but ${card.name} is not a valid pairing for it.`
          : `${card.name} has "${c2Label}" but ${deck.commander.name} is not a valid pairing for it.`;
      await promptLiveAlert(detail, 'Incompatible pairing');
      return;
    }

    const replacingPair = deck.secondCommander
      ? `This will also remove ${deck.secondCommander.name} from the command zone.`
      : '';
    const confirmed = await promptLiveConfirm(
      `Replace ${deck.commander.name} as the commander for ${deck.name}?${replacingPair ? ' ' + replacingPair : ''}`,
      { title: 'Replace commander', confirmLabel: 'Set commander' }
    );
    if (!confirmed) return;

    const nextDeck = applyDeckBuilderDraftMeta(deck);
    persistDeckBuilderRecord({
      ...nextDeck,
      commander: card,
      secondCommander: null,
    }, `${card.name} set as commander.`);
  }

  async function setDeckBuilderCardAsCommander(cardId) {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck) {
      setDeckBuilderSaveStatus('Unable to open the deck right now.', 'error');
      return;
    }

    const selectedCard = deck.cards.find((entry) => entry.id === cardId) || null;
    if (!selectedCard) {
      setDeckBuilderSaveStatus('Could not find that card in your deck.', 'error');
      return;
    }

    const nextCommander = await resolveCommanderLegalCard(selectedCard);
    if (!nextCommander) {
      await promptLiveAlert(`${selectedCard.name} is not legal as a commander.`, 'Commander legality');
      return;
    }

    if (!deck.commander) {
      const nextCards = deck.cards.filter((entry) => entry.id !== cardId);
      deckBuilderSelectedDeckCardId = null;
      const nextDeck = applyDeckBuilderDraftMeta(deck);
      persistDeckBuilderRecord({ ...nextDeck, commander: nextCommander, cards: nextCards }, `${nextCommander.name} set as commander.`);
      return;
    }

    if (getIdentityKey(deck.commander.name) === getIdentityKey(nextCommander.name)) {
      return;
    }

    if (!deck.secondCommander && isCompatiblePartnerPair(deck.commander, nextCommander)) {
      const nextCards = deck.cards.filter((entry) => entry.id !== cardId);
      deckBuilderSelectedDeckCardId = null;
      const nextDeck = applyDeckBuilderDraftMeta(deck);
      persistDeckBuilderRecord({ ...nextDeck, secondCommander: nextCommander, cards: nextCards }, `${nextCommander.name} added as partner commander.`);
      return;
    }

    if (!deck.secondCommander && (cardHasPairingMechanic(nextCommander) || cardHasPairingMechanic(deck.commander))) {
      const c1Label = getCardPairingMechanicLabel(deck.commander);
      const c2Label = getCardPairingMechanicLabel(nextCommander);
      const detail = c1Label && c2Label
        ? `${deck.commander.name} has "${c1Label}" and ${nextCommander.name} has "${c2Label}" — these mechanics are not compatible with each other.`
        : c1Label
          ? `${deck.commander.name} has "${c1Label}" but ${nextCommander.name} is not a valid pairing for it.`
          : `${nextCommander.name} has "${c2Label}" but ${deck.commander.name} is not a valid pairing for it.`;
      await promptLiveAlert(detail, 'Incompatible pairing');
      return;
    }

    const replacingPair = deck.secondCommander
      ? ` This will also remove ${deck.secondCommander.name} from the command zone.`
      : '';
    const confirmed = await promptLiveConfirm(
      `Replace ${deck.commander.name} as the commander for ${deck.name}?${replacingPair}`,
      { title: 'Replace commander', confirmLabel: 'Set commander' }
    );
    if (!confirmed) return;

    const nextCards = deck.cards.filter((entry) => entry.id !== cardId);
    deckBuilderSelectedDeckCardId = null;
    const nextDeck = applyDeckBuilderDraftMeta(deck);
    persistDeckBuilderRecord({
      ...nextDeck,
      commander: nextCommander,
      secondCommander: null,
      cards: nextCards,
    }, `${nextCommander.name} set as commander.`);
  }

  async function addMaybeboardCardToDeck(cardId) {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck) {
      setDeckBuilderSaveStatus('Unable to open the deck right now.', 'error');
      return;
    }

    const card = (deck.maybeboard || []).find((entry) => entry.id === cardId) || null;
    if (!card) {
      setDeckBuilderSaveStatus('Could not find that maybeboard card.', 'error');
      return;
    }

    if (card.isToken) {
      await promptLiveAlert('Token cards cannot be added to the main deck.', 'Token card');
      return;
    }

    const isMultiAllowed = allowsMultipleCopies(card);
    const cardNameKey = getIdentityKey(card.name);
    const deckCardNameSet = getDeckBuilderCardNameSet(deck);
    if (!isMultiAllowed && deckCardNameSet.has(cardNameKey)) {
      await promptLiveAlert(`${card.name} is already in this deck. Only basic lands and cards that explicitly allow multiple copies can be added more than once.`, 'Duplicate card');
      return;
    }

    persistDeckBuilderRecord({
      ...deck,
      cards: [...deck.cards, { ...card, id: generateId() }],
      maybeboard: (deck.maybeboard || []).filter((entry) => entry.id !== cardId),
    }, `${card.name} moved from maybeboard to deck.`);
  }

  async function moveDeckCardToMaybeboard(cardId) {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck) {
      setDeckBuilderSaveStatus('Unable to open the deck right now.', 'error');
      return;
    }

    const card = (deck.cards || []).find((entry) => entry.id === cardId) || null;
    if (!card) {
      setDeckBuilderSaveStatus('Could not find that card in your deck.', 'error');
      return;
    }

    const existsInMaybeboard = (deck.maybeboard || []).some((entry) => getIdentityKey(entry.name) === getIdentityKey(card.name));
    if (existsInMaybeboard) {
      await promptLiveAlert(`${card.name} is already in the maybeboard.`, 'Duplicate card');
      return;
    }

    persistDeckBuilderRecord({
      ...deck,
      cards: (deck.cards || []).filter((entry) => entry.id !== cardId),
      maybeboard: [...(deck.maybeboard || []), { ...card, id: generateId() }],
    }, `${card.name} moved to maybeboard.`);
  }

  function updateDeckBuilderTokenQuantity(cardId, delta) {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck) {
      return;
    }

    const existingTokens = Array.isArray(deck.tokens) ? [...deck.tokens] : [];
    let updated = false;
    const nextTokens = existingTokens.reduce((result, entry) => {
      if (entry.id !== cardId) {
        result.push(entry);
        return result;
      }

      const currentCount = Number.isFinite(Number(entry.count)) ? Math.max(1, Number(entry.count)) : 1;
      const nextCount = currentCount + delta;
      if (nextCount <= 0) {
        updated = true;
        return result;
      }

      updated = true;
      result.push({ ...entry, count: nextCount });
      return result;
    }, []);

    if (!updated) {
      return;
    }

    persistDeckBuilderRecord({
      ...deck,
      tokens: nextTokens,
    }, delta < 0 ? 'Token quantity decreased.' : 'Token quantity increased.', 'success', {
      persistDelayMs: DECKS_RAPID_ACTION_PERSIST_DEBOUNCE_MS,
    });
  }

  function removeDeckBuilderCard(cardId, { isCommander = false, isSecondCommander = false } = {}) {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck) {
      return;
    }

    if (isSecondCommander) {
      persistDeckBuilderRecord({
        ...deck,
        secondCommander: null,
      }, 'Partner commander removed.', 'neutral');
      return;
    }

    if (isCommander) {
      persistDeckBuilderRecord({
        ...deck,
        commander: null,
        secondCommander: null,
      }, 'Commander removed.', 'neutral');
      return;
    }

    const removedMainDeckCard = (deck.cards || []).find((card) => card.id === cardId) || null;
    const useRapidDelay = Boolean(removedMainDeckCard && allowsMultipleCopies(removedMainDeckCard));

    persistDeckBuilderRecord({
      ...deck,
      cards: deck.cards.filter((card) => card.id !== cardId),
      maybeboard: (deck.maybeboard || []).filter((card) => card.id !== cardId),
      tokens: (deck.tokens || []).filter((card) => card.id !== cardId),
    }, 'Card removed.', 'neutral', useRapidDelay
      ? { persistDelayMs: DECKS_RAPID_ACTION_PERSIST_DEBOUNCE_MS }
      : undefined);
  }

  function ensureActiveDeckBuilderRecord({ createIfMissing = false } = {}) {
    if (!deckBuilderPage) {
      return null;
    }

    if (!deckBuilderUser) return null;
    if (activeDeckBuilderRecord) return activeDeckBuilderRecord;
    const requestedDeckId = getQueryParam('deckId');
    const shouldCreateNew = getQueryParam('new') === '1';

    if (requestedDeckId) return null;

    if (shouldCreateNew) {
      const newDeck = createEmptyDeckRecord();
      activeDeckBuilderId = newDeck.id;
      activeDeckBuilderRecord = newDeck;
      deckBuilderHasUnsavedChanges = true;
      updateDeckBuilderSaveButton();
      setDeckBuilderSaveStatus('New deck has unsaved changes.', 'muted');
      window.history.replaceState({}, '', getDeckBuilderHref(newDeck.id));
      return newDeck;
    }

    if (createIfMissing) {
      const newDeck = createEmptyDeckRecord();
      activeDeckBuilderId = newDeck.id;
      activeDeckBuilderRecord = newDeck;
      deckBuilderHasUnsavedChanges = true;
      updateDeckBuilderSaveButton();
      window.history.replaceState({}, '', getDeckBuilderHref(newDeck.id));
      setDeckBuilderSaveStatus(getDeckReadOnlyMessage(newDeck), 'error');
      return newDeck;
    }

    activeDeckBuilderId = '';
    activeDeckBuilderRecord = null;
    return null;
  }

  function updateDeckBuilderUndoButton() {
    if (!deckBuilderUndoButton) return;
    if (activeDeckBuilderRecord && !canCurrentUserEditDeck(activeDeckBuilderRecord)) {
      deckBuilderUndoButton.disabled = true;
      return;
    }
    const stackLen = activeDeckBuilderRecord
      ? (deckBuilderUndoStacks[activeDeckBuilderRecord.id] || []).length
      : 0;
    deckBuilderUndoButton.disabled = stackLen === 0;
  }

  async function undoDeckBuilderChange() {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck) return;
    const stack = deckBuilderUndoStacks[deck.id] || [];
    if (stack.length === 0) {
      setDeckBuilderSaveStatus('Nothing to undo.', 'muted');
      return;
    }
    const previousState = stack.pop();
    persistDeckBuilderRecord(previousState, 'Change undone.', 'muted', { skipUndo: true });
  }

  function persistDeckBuilderRecord(nextDeck, statusMessage = 'Unsaved changes.', tone = 'success', {
    skipUndo = false,
    skipFullRefresh = false,
    persistDelayMs = DECKS_RAPID_ACTION_PERSIST_DEBOUNCE_MS,
  } = {}) {
    const ownedDeck = applyDeckOwnership(nextDeck);
    if (!ownedDeck) {
      return;
    }

    if (!canCurrentUserEditDeck(ownedDeck)) {
      setDeckBuilderSaveStatus(getDeckReadOnlyMessage(ownedDeck), 'error');
      return;
    }

    if (!skipUndo && activeDeckBuilderRecord) {
      if (!deckBuilderUndoStacks[activeDeckBuilderRecord.id]) {
        deckBuilderUndoStacks[activeDeckBuilderRecord.id] = [];
      }
      deckBuilderUndoStacks[activeDeckBuilderRecord.id].push(JSON.parse(JSON.stringify(activeDeckBuilderRecord)));
    }
    const normalizedDeck = normalizeDeckRecord({
      ...ownedDeck,
      updatedAt: new Date().toISOString(),
    });

    activeDeckBuilderId = normalizedDeck.id;
    activeDeckBuilderRecord = normalizedDeck;
    deckBuilderEditVersion += 1;
    deckBuilderHasUnsavedChanges = true;

    setDeckBuilderSaveStatus(statusMessage, tone);
    updateDeckBuilderUndoButton();
    updateDeckBuilderSaveButton();

    if (deckBuilderPage) {
      renderDeckBuilderPage();
    }
  }

  function hasUnsavedDeckBuilderChanges() {
    return deckBuilderHasUnsavedChanges;
  }

  function updateDeckBuilderSaveButton() {
    if (!deckBuilderSaveButton) {
      return;
    }
    const deck = activeDeckBuilderRecord;
    const readOnly = deck ? !canCurrentUserEditDeck(deck) : true;
    deckBuilderSaveButton.disabled = readOnly || !deckBuilderHasUnsavedChanges || deckBuilderSaving;
    deckBuilderSaveButton.classList.toggle('has-unsaved-changes', deckBuilderHasUnsavedChanges && !readOnly);
    renderDeckBuilderOwner(deck);
  }

  async function saveActiveDeckBuilderDeck() {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck) {
      return;
    }

    if (!canCurrentUserEditDeck(deck)) {
      setDeckBuilderSaveStatus(getDeckReadOnlyMessage(deck), 'error');
      return;
    }

    const invalidRating = getInvalidDeckBuilderRating();
    if (invalidRating) {
      setDeckBuilderSaveStatus(invalidRating.label, 'error');
      invalidRating.input.focus();
      return;
    }
    const stagedDeck = applyDeckBuilderDraftMeta(deck);
    const selectedOwner = !deckBuilderRevision && deckBuilderUser?.isAdmin
      ? deckBuilderOwners?.find((owner) => owner.username === deckBuilderOwnerChoice)
      : null;
    const normalizedDeck = normalizeDeckRecord({
      ...stagedDeck,
      ...(selectedOwner ? { owner: selectedOwner.displayName, ownerUserId: selectedOwner.username } : {}),
      updatedAt: new Date().toISOString(),
    });

    if (deckBuilderSaveTimer) {
      clearTimeout(deckBuilderSaveTimer);
      deckBuilderSaveTimer = null;
    }
    const version = deckBuilderEditVersion;
    deckBuilderSaving = true;
    updateDeckBuilderSaveButton();
    setDeckBuilderSaveStatus('Saving deck...', 'muted');
    try {
      const result = await deckBuilderRequest('/api/decks/detail', {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ deck: normalizedDeck, revision: deckBuilderRevision }),
      });
      deckBuilderRevision = result.revision;
      if (version === deckBuilderEditVersion) {
        activeDeckBuilderRecord = normalizeDeckRecord(result.deck);
        deckBuilderHasUnsavedChanges = false;
        deckBuilderOwnerChoice = result.deck.ownerUserId;
        renderDeckBuilderPage();
        flashDeckBuilderSaveConfirmation('✓ Deck saved.');
      } else {
        activeDeckBuilderRecord = { ...activeDeckBuilderRecord, owner: result.deck.owner, ownerUserId: result.deck.ownerUserId };
        renderDeckBuilderPage();
        setDeckBuilderSaveStatus(canCurrentUserEditDeck(activeDeckBuilderRecord)
          ? 'Saved; newer changes are still unsaved.'
          : 'Saved with a new owner; newer changes are retained but must be saved by that owner.', 'error');
      }
    } catch (error) {
      setDeckBuilderSaveStatus(error instanceof Error ? error.message : 'Unable to save deck.', 'error');
    } finally {
      deckBuilderSaving = false;
      updateDeckBuilderSaveButton();
    }

  }

  function formatCommanderBuilderRichText(value) {
    return String(value || '')
      .replace(/\r\n?/g, '\n')
      .split('\n')
      .map((line) => escapeHtml(line))
      .join('<br>');
  }

  function renderDeckBuilderSelection() {
    if (!deckBuilderSelection) {
      return;
    }

    const deck = ensureActiveDeckBuilderRecord();
    const card = normalizeDeckCardEntry(deckBuilderSelectedCard);
    const isReadOnly = deck ? !canCurrentUserEditDeck(deck) : false;

    if (!card) {
      delete deckBuilderSelection.dataset.selectedCard;

      if (deck?.commander) {
        const commander = deck.commander;
        const commanderFaces = Array.isArray(commander.cardFaces) ? commander.cardFaces : [];
        const activeFaceIndex = commanderFaces.length
          ? Math.min(Math.max(0, deckBuilderSelectedFaceIndex), commanderFaces.length - 1)
          : 0;
        const activeFace = commanderFaces[activeFaceIndex] || null;
        const activeFaceName = activeFace?.name || commander.name;
        const activeFaceImage = activeFace?.imageLargeUri || activeFace?.imageUri || commander.imageLargeUri || commander.imageUri || '';
        const activeFaceTypeLine = activeFace?.typeLine || commander.typeLine || 'No type line available';
        const activeFaceManaCost = activeFace?.manaCost || commander.manaCost || '—';
        const badges = [
          isDeckCardBanned(commander) ? '<span class="deck-card-badge deck-card-badge-banned">Banned</span>' : '',
          commander.isGameChanger ? '<span class="deck-card-badge deck-card-badge-gamechanger" title="Game Changer" aria-label="Game Changer">&#9889;</span>' : '',
        ].filter(Boolean).join('');
        const rulesText = activeFace?.oracleText || getDeckCardRulesText(commander);
        const statLine = getDeckCardStatLine(activeFace || commander);

        deckBuilderSelection.innerHTML = `
        <article class="deck-card-preview">
          ${activeFaceImage ? `<img class="deck-card-preview-image" src="${escapeHtml(cardImageUrl(activeFaceImage))}" alt="${escapeHtml(activeFaceName)}" loading="lazy" />` : ''}
          <div class="deck-card-preview-copy">
            <p class="deck-card-preview-kicker">Current Commander</p>
            <h3>${buildCommanderDisplayHtml(activeFaceName, escapeHtml(activeFaceName), commander)}</h3>
            <p class="deck-card-preview-meta">${escapeHtml(activeFaceTypeLine)}</p>
            <p class="deck-card-preview-meta">Mana cost: ${escapeHtml(activeFaceManaCost)}</p>
            ${statLine ? `<p class="deck-card-preview-meta">${escapeHtml(statLine)}</p>` : ''}
            ${rulesText ? `<div class="deck-card-preview-rules-text">${formatCommanderBuilderRichText(rulesText)}</div>` : ''}
            ${badges ? `<div class="deck-card-badge-row">${badges}</div>` : ''}
          </div>
          <div class="actions deck-card-preview-actions">
            ${commanderFaces.length > 1 ? `<button type="button" id="deck-builder-flip-card" class="secondary-button">Flip</button>` : ''}
            <button type="button" class="secondary-button" onclick="window.__deckBuilderRemoveCommander && window.__deckBuilderRemoveCommander(event)"${isReadOnly ? ' disabled' : ''}>Remove Commander</button>
          </div>
        </article>`;

        deckBuilderSelection.querySelector('#deck-builder-flip-card')?.addEventListener('click', () => {
          deckBuilderSelectedFaceIndex = (activeFaceIndex + 1) % commanderFaces.length;
          renderDeckBuilderSelection();
        });

        const removeButton = deckBuilderSelection.querySelector('[onclick*="RemoveCommander"]');
        if (removeButton) {
          removeButton.addEventListener('click', async (event) => {
            event.preventDefault();
            event.stopPropagation();
            removeDeckBuilderCard('', { isCommander: true });
          });
        }
      } else {
        deckBuilderSelection.innerHTML = '<p class="status-muted">Search for a card or click a card in your deck to see its details here.</p>';
      }
      return;
    }

    deckBuilderSelection.dataset.selectedCard = JSON.stringify(card);

    const cardFaces = Array.isArray(card.cardFaces) ? card.cardFaces : [];
    const activeFaceIndex = cardFaces.length
      ? Math.min(Math.max(0, deckBuilderSelectedFaceIndex), cardFaces.length - 1)
      : 0;
    const activeFace = cardFaces[activeFaceIndex] || null;
    const activeFaceName = activeFace?.name || card.name;
    const activeFaceImage = activeFace?.imageLargeUri || activeFace?.imageUri || card.imageLargeUri || card.imageUri || '';
    const activeFaceTypeLine = activeFace?.typeLine || card.typeLine || 'No type line available';
    const activeFaceManaCost = activeFace?.manaCost || card.manaCost || '—';
    const activeFaceRulesText = activeFace?.oracleText || getDeckCardRulesText(card);
    const activeFaceStatLine = getDeckCardStatLine(activeFace || card);
    const canFlipFaces = cardFaces.length > 1;
    const badges = [
      isDeckCardBanned(card) ? '<span class="deck-card-badge deck-card-badge-banned">Banned</span>' : '',
      card.isGameChanger ? '<span class="deck-card-badge deck-card-badge-gamechanger" title="Game Changer" aria-label="Game Changer">&#9889;</span>' : '',
    ].filter(Boolean).join('');
    const canSetCommander = canSetCardAsCommanderForDeck(deck, card);

    deckBuilderSelection.innerHTML = `
    <article class="deck-card-preview">
      ${activeFaceImage ? `<img class="deck-card-preview-image" src="${escapeHtml(cardImageUrl(activeFaceImage))}" alt="${escapeHtml(activeFaceName)}" loading="lazy" />` : ''}
      <div class="deck-card-preview-copy">
        <p class="deck-card-preview-kicker">Selected Card</p>
        <h3>${escapeHtml(activeFaceName)}</h3>
        <p class="deck-card-preview-meta">${escapeHtml(activeFaceTypeLine)}</p>
        <p class="deck-card-preview-meta">Mana cost: ${escapeHtml(activeFaceManaCost)}</p>
        ${activeFaceStatLine ? `<p class="deck-card-preview-meta">${escapeHtml(activeFaceStatLine)}</p>` : ''}
        ${activeFaceRulesText ? `<div class="deck-card-preview-rules-text">${formatCommanderBuilderRichText(activeFaceRulesText)}</div>` : ''}
        ${badges ? `<div class="deck-card-badge-row">${badges}</div>` : ''}
      </div>
      <div class="actions deck-card-preview-actions">
        ${canFlipFaces ? `<button type="button" id="deck-builder-flip-card" class="secondary-button">Flip</button>` : ''}
        <button type="button" id="deck-builder-add-card" onclick="window.__deckBuilderAddSelectedCard && window.__deckBuilderAddSelectedCard(event)"${isReadOnly ? ' disabled' : ''}>Add to Deck</button>
        ${card.isToken ? `<button type="button" id="deck-builder-add-token" class="secondary-button" onclick="window.__deckBuilderAddSelectedToken && window.__deckBuilderAddSelectedToken(event)"${isReadOnly ? ' disabled' : ''}>Add to Tokens</button>` : ''}
        <button type="button" id="deck-builder-add-maybeboard" class="secondary-button" onclick="window.__deckBuilderAddSelectedMaybeboard && window.__deckBuilderAddSelectedMaybeboard(event)"${isReadOnly ? ' disabled' : ''}>Add to Maybeboard</button>
        ${canSetCommander ? `<button type="button" id="deck-builder-set-commander" class="secondary-button" onclick="window.__deckBuilderSetCommander && window.__deckBuilderSetCommander(event)"${isReadOnly ? ' disabled' : ''}>Set as Commander</button>` : ''}
      </div>
    </article>`;

    deckBuilderSelection.querySelector('#deck-builder-flip-card')?.addEventListener('click', () => {
      deckBuilderSelectedFaceIndex = (activeFaceIndex + 1) % cardFaces.length;
      renderDeckBuilderSelection();
    });
  }

  function renderDeckCardRow(card, options = {}) {
    const isReadOnly = Boolean(options.readOnly);
    const isRecommendation = Number.isInteger(options.recommendationIndex);
    const cardNameMarkup = options.isCommander ? buildCommanderDisplayHtml(card.name, escapeHtml(card.name), card) : escapeHtml(card.name);
    const badges = [
      isDeckCardBanned(card) ? '<span class="deck-card-badge deck-card-badge-banned">Banned</span>' : '',
      card.isGameChanger ? '<span class="deck-card-badge deck-card-badge-gamechanger" title="Game Changer" aria-label="Game Changer">&#9889;</span>' : '',
    ].filter(Boolean).join('');
    const rulesText = getDeckCardRulesText(card);
    const statLine = getDeckCardStatLine(card);
    const isExpanded = options.isCommander || options.isSelected || Boolean(options.showArtPicker);

    const faceImages = isRecommendation && Array.isArray(card.cardFaces)
      ? card.cardFaces.filter((face) => face.imageLargeUri || face.imageUri)
      : [];
    const images = faceImages.length > 1 ? faceImages : [{ name: card.name, imageLargeUri: card.imageLargeUri, imageUri: card.imageUri }];
    const imageMarkup = isExpanded ? images.filter((image) => image.imageLargeUri || image.imageUri).map((image) => `
      <div class="deck-card-row-media">
        <img class="deck-card-row-image" src="${escapeHtml(cardImageUrl(image.imageLargeUri || image.imageUri))}"
          alt="${escapeHtml(image.name || card.name)}" loading="lazy" decoding="async" />
      </div>`).join('') : '';
    const removeAction = isExpanded && !isRecommendation
      ? (options.isSecondCommander
        ? `<button type="button" class="history-delete-button deck-builder-remove-card" data-remove-commander="true" data-remove-second-commander="true"${isReadOnly ? ' disabled' : ''}>Remove</button>`
        : options.isCommander
          ? `<button type="button" class="history-delete-button deck-builder-remove-card" data-remove-commander="true"${isReadOnly ? ' disabled' : ''}>Remove</button>`
          : `<button type="button" class="history-delete-button deck-builder-remove-card" data-card-id="${escapeHtml(card.id)}"${isReadOnly ? ' disabled' : ''}>Remove</button>`)
      : '';
    const commanderAction = (isExpanded || !options.deckHasCommander)
      && !isRecommendation
      && !options.isCommander
      && !options.fromMaybeboard
      && !options.fromTokens
      && Boolean(options.canSetCommander)
      ? `<button type="button" class="secondary-button deck-builder-set-row-commander" data-set-commander-id="${escapeHtml(card.id)}"${isReadOnly ? ' disabled' : ''}>Set as Commander</button>`
      : '';
    const addToDeckAction = isExpanded && options.fromMaybeboard
      ? `<button type="button" class="secondary-button deck-builder-maybe-to-deck" data-add-from-maybeboard-id="${escapeHtml(card.id)}"${isReadOnly ? ' disabled' : ''}>Add to Deck</button>`
      : '';
    const moveToMaybeboardAction = isExpanded && !isRecommendation && !options.isCommander && !options.fromMaybeboard && !options.fromTokens
      ? `<button type="button" class="secondary-button deck-builder-move-to-maybeboard" data-move-to-maybeboard-id="${escapeHtml(card.id)}"${isReadOnly ? ' disabled' : ''}>To Maybeboard</button>`
      : '';
    const tokenQuantityAction = options.fromTokens
      ? `
      <button type="button" class="deck-token-minus" data-remove-token-id="${escapeHtml(card.id)}" aria-label="Remove one ${escapeHtml(card.name)}"${isReadOnly ? ' disabled' : ''}>−</button>
      <span class="deck-token-quantity">×${escapeHtml(String(Number.isFinite(Number(card.count)) ? Math.max(1, Number(card.count)) : 1))}</span>
      <button type="button" class="deck-token-plus" data-add-token-id="${escapeHtml(card.id)}" aria-label="Add one ${escapeHtml(card.name)}"${isReadOnly ? ' disabled' : ''}>+</button>
    `
      : '';
    const artAction = isExpanded && !isRecommendation && !options.isBasicLand
      ? `<button type="button" class="secondary-button deck-builder-change-art" data-change-art-id="${escapeHtml(card.id)}"${isReadOnly ? ' disabled' : ''}>Change Art</button>`
      : '';
    const isArtPickerOpen = Boolean(options.showArtPicker);
    const artState = isArtPickerOpen ? deckBuilderArtPickerState : null;
    const artBody = isArtPickerOpen
      ? `
      <div class="deck-card-art-picker">
        ${artState?.status === 'loading' ? `<p class="deck-card-art-status">${escapeHtml(artState.message || 'Loading art options...')}</p>` : ''}
        ${artState?.status === 'error' ? `<p class="deck-card-art-status status-error">${escapeHtml(artState.message || 'Unable to load art options.')}</p>` : ''}
        ${artState?.status === 'ready' && !(artState.options || []).length ? `<p class="deck-card-art-status status-muted">${escapeHtml(artState.message || 'No alternate arts found for this card.')}</p>` : ''}
        ${artState?.status === 'ready' && (artState.options || []).length ? `
          <div class="deck-card-art-grid">
            ${(artState.options || []).map((print) => `
              <button
                type="button"
                class="deck-card-art-option"
                data-apply-art-card-id="${escapeHtml(card.id)}"
                data-apply-art-print-id="${escapeHtml(print.id || '')}"
                title="${escapeHtml(`${print.setName || print.set || 'Print'} ${print.collectorNumber || ''}`.trim())}"
              >
                ${print.imageUri ? `<img src="${escapeHtml(cardImageUrl(print.imageUri))}" alt="${escapeHtml(print.name || card.name)}" loading="lazy" decoding="async" />` : ''}
                <span>${escapeHtml(`${(print.set || '').toUpperCase()} ${print.collectorNumber || ''}`.trim() || (print.lang || 'Print'))}</span>
              </button>
            `).join('')}
          </div>` : ''}
      </div>`
      : '';

    const cardDataAttr = options.isCommander || isRecommendation ? '' : ` data-card-id="${escapeHtml(card.id)}" data-card-name="${escapeHtml(card.name)}"`;
    const faceDetails = isRecommendation && Array.isArray(card.cardFaces) && card.cardFaces.length > 1
      ? card.cardFaces.map((face) => `<div class="deck-card-recommendation-face"><p class="deck-card-meta"><strong>${escapeHtml(face.name || '')}</strong> ${escapeHtml(face.typeLine || '')}${face.manaCost ? ` — ${escapeHtml(face.manaCost)}` : ''}</p>${face.oracleText ? `<div class="deck-card-rules-text">${formatCommanderBuilderRichText(face.oracleText)}</div>` : ''}</div>`).join('')
      : '';

    return `
    <div class="deck-card-row${isDeckCardBanned(card) ? ' is-banned' : ''}${options.isCommander ? ' is-commander' : ''}${options.isSelected ? ' is-selected' : ''}${options.isIllegal ? ' is-illegal' : ''}"${cardDataAttr}>
      ${imageMarkup}
      <div class="deck-card-row-main">
        <div class="deck-card-row-copy">
          <p class="deck-card-name">${cardNameMarkup}${Number.isFinite(Number(card.count)) && Number(card.count) > 1 ? `<span class="deck-card-count">×${escapeHtml(String(card.count))}</span>` : ''}</p>
          <p class="deck-card-meta">${escapeHtml(card.typeLine || card.cardType || 'Unknown')}</p>
          ${isExpanded && card.manaCost ? `<p class="deck-card-meta">Mana cost: ${escapeHtml(card.manaCost)}</p>` : ''}
          ${isExpanded && statLine ? `<p class="deck-card-meta">${escapeHtml(statLine)}</p>` : ''}
          ${faceDetails || (isExpanded && rulesText ? `<div class="deck-card-rules-text">${formatCommanderBuilderRichText(rulesText)}</div>` : '')}
          ${isRecommendation ? `<p class="deck-card-meta">${escapeHtml(options.recommendationReason || '')}</p>` : ''}
          ${isRecommendation ? `<p class="deck-card-meta">${card.priceUsd != null ? `Nonfoil: $${escapeHtml(card.priceUsd)} USD` : 'Nonfoil price unavailable'}</p>` : ''}
          ${badges ? `<div class="deck-card-badge-row">${badges}</div>` : ''}
        </div>
        <div class="deck-card-row-actions">
          ${options.fromTokens ? tokenQuantityAction : ''}
          ${isRecommendation ? `<button type="button" class="secondary-button" data-recommendation-add="${options.recommendationIndex}"${isReadOnly ? ' disabled' : ''}>Add to maybeboard</button>` : ''}
          ${addToDeckAction}
          ${moveToMaybeboardAction}
          ${commanderAction}
          ${artAction}
          ${removeAction}
        </div>
      </div>
      ${artBody}
    </div>`;
  }

  function renderDeckGroupCardRows(cards, { deck, isIllegalCard, isReadOnly }) {
    const unlimitedGroups = new Map();
    const regularCards = [];
    cards.forEach((card) => {
      if (window.CommanderDeckRules.isUnlimitedCopiesCard(card)) {
        const key = getIdentityKey(card.name);
        if (!unlimitedGroups.has(key)) unlimitedGroups.set(key, { name: card.name, typeLine: card.typeLine || '', cards: [] });
        unlimitedGroups.get(key).cards.push(card);
      } else {
        regularCards.push(card);
      }
    });
    const unlimitedRows = [...unlimitedGroups.values()]
      .map(({ name, cards: groupedCards }) => renderUnlimitedCopyCardRow(name, groupedCards))
      .join('');
    const regularRows = regularCards.map((card) => renderDeckCardRow(card, {
      isSelected: card.id === deckBuilderSelectedDeckCardId,
      isIllegal: isIllegalCard(card),
      canSetCommander: deckCardShowPartnerCommanderButton(deck, card),
      deckHasCommander: Boolean(deck?.commander),
      showArtPicker: card.id === deckBuilderArtPickerCardId,
      readOnly: isReadOnly,
    })).join('');
    return unlimitedRows + regularRows;
  }

  function renderUnlimitedCopyCardRow(name, cards) {
    const count = cards.length;
    const sampleId = cards[0]?.id || '';
    const typeLine = cards[0]?.typeLine || '';
    const deck = ensureActiveDeckBuilderRecord();
    const isReadOnly = deck ? !canCurrentUserEditDeck(deck) : false;
    const isExpanded = sampleId && (deckBuilderSelectedDeckCardId === sampleId || deckBuilderArtPickerCardId === sampleId);
    const artButton = sampleId && isExpanded
      ? `<button type="button" class="secondary-button deck-builder-change-art" data-change-art-id="${escapeHtml(sampleId)}" aria-label="Change art for ${escapeHtml(name)}"${isReadOnly ? ' disabled' : ''}>Art</button>`
      : '';
    return `
    <div class="deck-card-row deck-card-row-basic-land${isExpanded ? ' is-selected' : ''}" data-card-id="${escapeHtml(sampleId)}" data-card-name="${escapeHtml(name)}">
      <div class="deck-card-row-copy">
        <p class="deck-card-name">${escapeHtml(name)}</p>
        ${typeLine ? `<p class="deck-card-meta">${escapeHtml(typeLine)}</p>` : ''}
      </div>
      <div class="deck-card-row-actions deck-card-row-actions-land">
        <button type="button" class="deck-land-minus deck-builder-remove-card" data-card-id="${escapeHtml(sampleId)}" aria-label="Remove one ${escapeHtml(name)}"${isReadOnly ? ' disabled' : ''}>−</button>
        <span class="deck-land-count">×${escapeHtml(String(count))}</span>
        <button type="button" class="deck-land-plus" data-add-unlimited="${escapeHtml(name)}" aria-label="Add one ${escapeHtml(name)}"${isReadOnly ? ' disabled' : ''}>+</button>
        ${artButton}
      </div>
    </div>`;
  }

  function renderBasicLandRow(name, cards) {
    const count = cards.length;
    const sampleId = cards[0]?.id || '';
    const deck = ensureActiveDeckBuilderRecord();
    const isReadOnly = deck ? !canCurrentUserEditDeck(deck) : false;
    const isExpanded = sampleId && (deckBuilderSelectedDeckCardId === sampleId || deckBuilderArtPickerCardId === sampleId);
    const artButton = sampleId && isExpanded
      ? `<button type="button" class="secondary-button deck-builder-change-art" data-change-art-id="${escapeHtml(sampleId)}" aria-label="Change art for ${escapeHtml(name)}"${isReadOnly ? ' disabled' : ''}>Art</button>`
      : '';
    return `
    <div class="deck-card-row deck-card-row-basic-land${isExpanded ? ' is-selected' : ''}" data-basic-land-name="${escapeHtml(name)}" data-card-id="${escapeHtml(sampleId)}" data-card-name="${escapeHtml(name)}">
      <div class="deck-card-row-copy">
        <p class="deck-card-name">${escapeHtml(name)}</p>
        <p class="deck-card-meta">Basic Land</p>
      </div>
      <div class="deck-card-row-actions deck-card-row-actions-land">
        <button type="button" class="deck-land-minus deck-builder-remove-card" data-card-id="${escapeHtml(sampleId)}" data-remove-basic="${escapeHtml(name)}" aria-label="Remove one ${escapeHtml(name)}"${isReadOnly ? ' disabled' : ''}>−</button>
        <span class="deck-land-count">×${escapeHtml(String(count))}</span>
        <button type="button" class="deck-land-plus" data-add-basic="${escapeHtml(name)}" aria-label="Add one ${escapeHtml(name)}"${isReadOnly ? ' disabled' : ''}>+</button>
        ${artButton}
      </div>
    </div>`;
  }

  function renderDeckBuilderCards(deck) {
    if (!deckBuilderCards) {
      return;
    }

    const groups = getDeckBuilderGroupedCards(deck);
    const summary = getDeckValidationSummary(deck);
    const colorViolationNames = new Set(
      summary.colorViolations.map((violation) => getIdentityKey(violation.replace(/\s*\([^)]*\)$/, '').trim()))
    );
    const duplicateCardNames = new Set(
      summary.duplicates.map((name) => getIdentityKey(name))
    );
    const isIllegalCard = (card) => {
      const key = getIdentityKey(card?.name);
      return Boolean(key) && (colorViolationNames.has(key) || duplicateCardNames.has(key));
    };
    const isReadOnly = !canCurrentUserEditDeck(deck);

    const commanderCards = [deck?.commander, deck?.secondCommander].filter(Boolean);
    const commanderMarkup = commanderCards.length
      ? `
      <section class="deck-builder-group">
        <div class="deck-builder-group-header">
          <h3>Commander</h3>
          <p>${commanderCards.length === 2 ? '2 cards — Partner' : '1 card'}</p>
        </div>
        <div class="deck-builder-group-cards deck-builder-group-cards--single">
          ${renderDeckCardRow(deck.commander, { isCommander: true, isIllegal: isIllegalCard(deck.commander), showArtPicker: deck.commander?.id === deckBuilderArtPickerCardId, readOnly: isReadOnly })}
          ${deck.secondCommander ? renderDeckCardRow(deck.secondCommander, { isCommander: true, isSecondCommander: true, isIllegal: isIllegalCard(deck.secondCommander), showArtPicker: deck.secondCommander?.id === deckBuilderArtPickerCardId, readOnly: isReadOnly }) : ''}
        </div>
      </section>`
      : `
      <section class="deck-builder-group">
        <div class="deck-builder-group-header">
          <h3>Commander</h3>
          <p>Not set</p>
        </div>
        <p class="deck-builder-empty-copy">Choose a card from search and use Set as Commander.</p>
      </section>`;

    const basicLandKeySet = new Set(BASIC_LAND_NAMES.map((name) => getIdentityKey(name)));

    const groupMarkup = groups.map((group) => {
      if (group.type === 'Land') {
        const basicGroups = new Map();
        const nonBasics = [];
        group.cards.forEach((card) => {
          if (basicLandKeySet.has(getIdentityKey(card.name))) {
            const key = getIdentityKey(card.name);
            if (!basicGroups.has(key)) basicGroups.set(key, { name: card.name, cards: [] });
            basicGroups.get(key).cards.push(card);
          } else {
            nonBasics.push(card);
          }
        });
        const totalCards = group.cards.length;
        const basicRows = [...basicGroups.values()].map(({ name, cards }) => renderBasicLandRow(name, cards)).join('');
        const nonBasicRows = renderDeckGroupCardRows(nonBasics, { deck, isIllegalCard, isReadOnly });
        const quickAddButtons = BASIC_LAND_NAMES.map((name) =>
          `<button type="button" class="secondary-button deck-land-quick-add" data-add-basic="${escapeHtml(name)}"${isReadOnly ? ' disabled' : ''}>${escapeHtml(name)}</button>`
        ).join('');
        return `
        <section class="deck-builder-group">
          <div class="deck-builder-group-header">
            <h3>Land</h3>
            <p>${escapeHtml(String(totalCards))} card${totalCards === 1 ? '' : 's'}</p>
          </div>
          <div class="deck-builder-group-cards">${basicRows}${nonBasicRows}</div>
          <div class="deck-land-quick-add-row">
            <p class="deck-land-quick-add-label">Add basic land:</p>
            ${quickAddButtons}
          </div>
        </section>`;
      }
      return `
      <section class="deck-builder-group">
        <div class="deck-builder-group-header">
          <h3>${escapeHtml(group.type)}</h3>
          <p>${escapeHtml(String(group.cards.length))} card${group.cards.length === 1 ? '' : 's'}</p>
        </div>
        <div class="deck-builder-group-cards">${renderDeckGroupCardRows(group.cards, { deck, isIllegalCard, isReadOnly })}</div>
      </section>`;
    }).join('');

    const landGroupExists = groups.some((group) => group.type === 'Land');
    const quickAddButtons = BASIC_LAND_NAMES.map((name) =>
      `<button type="button" class="secondary-button deck-land-quick-add" data-add-basic="${escapeHtml(name)}"${isReadOnly ? ' disabled' : ''}>${escapeHtml(name)}</button>`
    ).join('');
    const landQuickAddSection = landGroupExists ? '' : `
    <section class="deck-builder-group">
      <div class="deck-builder-group-header">
        <h3>Land</h3>
        <p>0 cards</p>
      </div>
      <div class="deck-land-quick-add-row">
        <p class="deck-land-quick-add-label">Add basic land:</p>
        ${quickAddButtons}
      </div>
    </section>`;

    const tokenCards = (deck?.tokens || []).slice().sort((first, second) => compareTextValues(first.name, second.name));
    const tokenCount = tokenCards.reduce((sum, card) => sum + (Number.isFinite(Number(card.count)) ? Math.max(1, Number(card.count)) : 1), 0);
    const tokensMarkup = `
    <section class="deck-builder-group">
      <div class="deck-builder-group-header">
        <h3>Tokens</h3>
        <p>${escapeHtml(String(tokenCount))} token${tokenCount === 1 ? '' : 's'}</p>
      </div>
      ${tokenCards.length
        ? `<div class="deck-builder-group-cards">${tokenCards.map((card) => renderDeckCardRow(card, {
          isSelected: card.id === deckBuilderSelectedDeckCardId,
          fromTokens: true,
          canSetCommander: false,
          showArtPicker: card.id === deckBuilderArtPickerCardId,
          readOnly: isReadOnly,
        })).join('')}</div>`
        : '<p class="deck-builder-empty-copy">Track token cards here. Tokens do not count toward deck legality.</p>'}
    </section>`;

    const maybeboardCards = (deck?.maybeboard || []).slice().sort((first, second) => compareTextValues(first.name, second.name));
    const maybeboardMarkup = `
    <section class="deck-builder-group">
      <div class="deck-builder-group-header">
        <h3>Maybeboard</h3>
        <p>${escapeHtml(String(maybeboardCards.length))} card${maybeboardCards.length === 1 ? '' : 's'}</p>
      </div>
      ${maybeboardCards.length
        ? `<div class="deck-builder-group-cards">${maybeboardCards.map((card) => renderDeckCardRow(card, {
          isSelected: card.id === deckBuilderSelectedDeckCardId,
          fromMaybeboard: true,
          canSetCommander: deckCardShowPartnerCommanderButton(deck, card),
          showArtPicker: card.id === deckBuilderArtPickerCardId,
          readOnly: isReadOnly,
        })).join('')}</div>`
        : '<p class="deck-builder-empty-copy">Add cards here as possible includes. Maybeboard cards do not affect deck legality.</p>'}
    </section>`;

    deckBuilderCards.innerHTML = `${commanderMarkup}${groupMarkup || ''}${landQuickAddSection}${tokensMarkup}${maybeboardMarkup}`;
  }

  function renderDeckBuilderPage() {
    if (!deckBuilderPage) {
      return;
    }

    const prefilledCommanderName = deckBuilderCommanderPrefill;
    const deck = ensureActiveDeckBuilderRecord({ createIfMissing: !!prefilledCommanderName });
    if (!deck) {
      applyDeckBuilderAccessState(null);
      if (deckBuilderCards) {
        deckBuilderCards.innerHTML = '<p>No deck selected. Go back to the deck list page and create or open a deck.</p>';
      }
      if (deckBuilderValidation) {
        deckBuilderValidation.innerHTML = '';
      }
      if (deckBuilderBreakdown) {
        deckBuilderBreakdown.innerHTML = '';
      }
      renderDeckBuilderRecommendations(null);
      return;
    }

    const invalidRating = getInvalidDeckBuilderRating();
    if (deckBuilderTitle) {
      deckBuilderTitle.textContent = deck.name;
    }
    if (deckBuilderNameInput && deckBuilderNameInput.value !== deck.name && !deckBuilderSaveTimer && !invalidRating && document.activeElement !== deckBuilderNameInput) {
      deckBuilderNameInput.value = deck.name;
    }
    if (deckBuilderPowerInput && !invalidRating && document.activeElement !== deckBuilderPowerInput) {
      const fallbackExpectedPower = deck.commander?.name ? getCommanderExpectedPower(deck.commander.name) : '';
      const displayPower = typeof deck.powerLevel === 'number' ? deck.powerLevel : fallbackExpectedPower;
      const nextValue = typeof displayPower === 'number' ? String(displayPower) : '';
      if (deckBuilderPowerInput.value !== nextValue) {
        deckBuilderPowerInput.value = nextValue;
      }
    }
    deckBuilderRatingInputs.forEach(({ input, key }) => {
      if (!input || deckBuilderSaveTimer || invalidRating || document.activeElement === input) return;
      const nextValue = deck[key] == null ? '' : String(deck[key]);
      if (input.value !== nextValue) input.value = nextValue;
    });
    if (deckBuilderInRotationInput && !invalidRating && document.activeElement !== deckBuilderInRotationInput) {
      const nextInRotationValue = deck.inRotation !== false;
      if (deckBuilderInRotationInput.checked !== nextInRotationValue) {
        deckBuilderInRotationInput.checked = nextInRotationValue;
      }
    }

    applyDeckBuilderAccessState(deck);
    if (!canCurrentUserEditDeck(deck)) {
      setDeckBuilderSaveStatus(getDeckReadOnlyMessage(deck), 'muted');
    } else if (invalidRating) {
      setDeckBuilderSaveStatus(invalidRating.label, 'error');
    }
    renderDeckBuilderValidation(deck);
    renderDeckBuilderManaCurve(deck);
    renderDeckBuilderSelection();
    renderDeckBuilderCards(deck);
    renderDeckBuilderBreakdown(deck);
    renderDeckBuilderRecommendations(deck);
    renderDeckBuilderSearchResults();
    renderDeckBuilderTokenSearchResults();

    if (prefilledCommanderName && !deck.commander && canCurrentUserEditDeck(deck)) {
      fetchDeckCardByName(prefilledCommanderName).then((card) => {
        if (!card) return;
        const currentDeck = ensureActiveDeckBuilderRecord();
        if (!currentDeck || currentDeck.commander) return;
        const eligibleCard = isCommanderEligibleCard(card) ? card : null;
        if (!eligibleCard) {
          deckBuilderSelectedCard = card;
          renderDeckBuilderSelection();
          setDeckBuilderSaveStatus(`${card.name} pre-selected. Use Set as Commander if eligible.`, 'neutral');
          return;
        }
        persistDeckBuilderRecord({
          ...currentDeck,
          name: eligibleCard.name,
          commander: eligibleCard,
        }, `${eligibleCard.name} set as commander.`);
      }).catch((error) => setDeckBuilderSaveStatus(error instanceof Error ? error.message : 'Unable to load commander.', 'error'));
    }
  }

  function exportDeckAsText(deck) {
    const lines = [];
    if (deck.commander) {
      lines.push('// Commander');
      lines.push(`1 ${deck.commander.name}`);
      if (deck.secondCommander) lines.push(`1 ${deck.secondCommander.name}`);
      lines.push('');
      lines.push('// Deck');
    }
    const counts = new Map();
    deck.cards.forEach((card) => {
      const key = card.name;
      counts.set(key, (counts.get(key) || 0) + 1);
    });
    [...counts.entries()]
      .sort((a, b) => a[0].localeCompare(b[0]))
      .forEach(([name, count]) => lines.push(`${count} ${name}`));

    const tokens = Array.isArray(deck.tokens) ? deck.tokens : [];
    if (tokens.length > 0) {
      lines.push('');
      lines.push('// Tokens');
      [...tokens]
        .sort((a, b) => String(a.name).localeCompare(String(b.name)))
        .forEach((token) => lines.push(`${token.count || 1} ${token.name}`));
    }

    const maybeboard = Array.isArray(deck.maybeboard) ? deck.maybeboard : [];
    if (maybeboard.length > 0) {
      lines.push('');
      lines.push('// Maybeboard');
      [...maybeboard]
        .sort((a, b) => String(a.name).localeCompare(String(b.name)))
        .forEach((card) => lines.push(`1 ${card.name}`));
    }

    return lines.join('\n');
  }

  function buildEdhPowerLevelDeckText(deck) {
    const lines = [];
    if (deck?.commander?.name) {
      lines.push(`1 ${deck.commander.name}`);
    }
    if (deck?.secondCommander?.name) lines.push(`1 ${deck.secondCommander.name}`);

    const counts = new Map();
    (deck?.cards || []).forEach((card) => {
      if (!card?.name) {
        return;
      }
      counts.set(card.name, (counts.get(card.name) || 0) + 1);
    });

    [...counts.entries()]
      .sort((a, b) => a[0].localeCompare(b[0]))
      .forEach(([name, count]) => lines.push(`${count} ${name}`));

    return lines.join('\n');
  }

  function encodeEdhPowerLevelDeck(deckText) {
    const rows = String(deckText || '').split(/[\r\n~]/);
    const cleaned = rows
      .map((row) => row
        .split('(')[0]
        .replace(/ *\[[^\]]*\] */g, ' ')
        .replace(/ *<[^>]*> */g, ' ')
        .trim())
      .filter(Boolean);

    return `${encodeURIComponent(cleaned.join('~')).replace(/%20/g, '+')}~Z~`;
  }

  function setDeckBuilderImportStatus(message, tone = 'muted') {
    if (!importStatus) return;
    importStatus.textContent = message;
    importStatus.className = `deck-builder-import-status status-${tone}`;
  }

  async function importDeckFromText(text) {
    const deck = ensureActiveDeckBuilderRecord({ createIfMissing: true });
    if (!deck) { setDeckBuilderImportStatus('No active deck.', 'error'); return; }
    const initialVersion = deckBuilderEditVersion;

    const {
      entries,
      maybeboardEntries,
      tokenEntries,
      commanderNames,
      hasMaybeboardSection,
      hasTokenSection,
    } = parseDeckTextList(text);
    const allEntries = [
      ...entries.map((entry) => ({ ...entry, target: 'deck' })),
      ...maybeboardEntries.map((entry) => ({ ...entry, target: 'maybeboard' })),
      ...tokenEntries.map((entry) => ({ ...entry, target: 'tokens' })),
    ];
    if (!allEntries.length && !commanderNames.length) { setDeckBuilderImportStatus('No cards found in the import text.', 'error'); return; }
    if (commanderNames.length > 2) { setDeckBuilderImportStatus('A deck can have at most two commanders.', 'error'); return; }

    const totalUnique = allEntries.length + commanderNames.length;
    setDeckBuilderImportStatus(`Importing 0 / ${totalUnique}...`, 'neutral');

    if (importButton) importButton.disabled = true;

    const bulkLookupNames = [];
    const seenBulkNameKeys = new Set();
    const lookupEntries = [...commanderNames.map((name) => ({ name, count: 1 })), ...allEntries];

    lookupEntries.forEach((entry) => {
      const variants = getDeckImportNameVariants(getPrimaryDeckImportLookupName(entry.name));
      variants.forEach((variant) => {
        const key = getIdentityKey(variant);
        if (!key || seenBulkNameKeys.has(key)) {
          return;
        }
        seenBulkNameKeys.add(key);
        bulkLookupNames.push(variant);
      });
    });

    let bulkCardsByQuery = new Map();
    try {
      setDeckBuilderImportStatus(`Bulk loading ${totalUnique} cards...`, 'neutral');
      bulkCardsByQuery = await fetchDeckCardsByNamesBulk(bulkLookupNames);
    } catch (error) {
      if (importButton) importButton.disabled = false;
      setDeckBuilderImportStatus(error instanceof Error ? error.message : 'Unable to load cards for import.', 'error');
      return;
    }

    const newCards = [];
    const importedMaybeboard = [];
    const importedTokens = [];
    let newCommander = null;
    let newSecondCommander = null;
    const failed = [];

    for (const [index, commanderName] of commanderNames.entries()) {
      try {
        const bulkCard = getBulkResolvedImportCard(commanderName, bulkCardsByQuery);
        const commanderCard = bulkCard || await fetchDeckCardForImport(commanderName);
        if (commanderCard) {
          if (index === 0) newCommander = commanderCard;
          else newSecondCommander = commanderCard;
        } else {
          failed.push(commanderName);
        }
      } catch (error) {
        if (importButton) importButton.disabled = false;
        setDeckBuilderImportStatus(error instanceof Error ? error.message : 'Unable to load commander.', 'error');
        return;
      }
    }

    for (let i = 0; i < allEntries.length; i++) {
      const { count, name, target } = allEntries[i];
      setDeckBuilderImportStatus(`Importing ${i + 1} / ${totalUnique} — ${name}`, 'neutral');
      try {
        const bulkCard = getBulkResolvedImportCard(name, bulkCardsByQuery);
        let card = bulkCard || await fetchDeckCardForImport(name);
        if (target === 'tokens' && !card?.isToken) {
          card = (await deckBuilderCardRequest(`/api/deck-cards?mode=token-card&name=${encodeURIComponent(name)}`)).card;
        }
        if (!card) { failed.push(name); continue; }

        if (card.isToken || target === 'tokens') {
          importedTokens.push({ ...card, id: generateId(), count });
        } else if (target === 'maybeboard') {
          importedMaybeboard.push({ ...card, id: generateId() });
        } else {
          for (let c = 0; c < count; c++) {
            newCards.push({ ...card, id: generateId() });
          }
        }
      } catch (error) {
        if (importButton) importButton.disabled = false;
        setDeckBuilderImportStatus(error instanceof Error ? error.message : 'Unable to load cards for import.', 'error');
        return;
      }

    }

    if (importButton) importButton.disabled = false;
    if (initialVersion !== deckBuilderEditVersion || activeDeckBuilderRecord?.id !== deck.id || !canCurrentUserEditDeck(activeDeckBuilderRecord)) {
      setDeckBuilderImportStatus('The deck changed during import. Nothing was imported; try again.', 'error');
      return;
    }
    if (commanderNames.length === 2 && (!newCommander || !newSecondCommander
      || !isCompatiblePartnerPair(newCommander, newSecondCommander))) {
      setDeckBuilderImportStatus('Both imported commanders must be found and form a compatible pair. Nothing was imported.', 'error');
      return;
    }

    const importedTokenCount = importedTokens.reduce((sum, token) => sum + (Number.isFinite(Number(token.count)) ? Math.max(1, Number(token.count)) : 1), 0);
    const nextDeck = applyDeckBuilderDraftMeta(deck);
    const importOnlyAcceptedCards = [];
    const importOnlyNameCounts = new Map();
    const skippedImportDuplicateNames = new Set();

    if (newCommander?.name) {
      const commanderKey = getIdentityKey(newCommander.name);
      if (commanderKey) {
        importOnlyNameCounts.set(commanderKey, 1);
      }
      if (newSecondCommander?.name) importOnlyNameCounts.set(getIdentityKey(newSecondCommander.name), 1);
    }

    newCards.forEach((card) => {
      const key = getIdentityKey(card?.name);
      if (!key) {
        importOnlyAcceptedCards.push(card);
        return;
      }

      if (!allowsMultipleCopies(card) && (importOnlyNameCounts.get(key) || 0) > 0) {
        skippedImportDuplicateNames.add(card.name);
        return;
      }

      importOnlyAcceptedCards.push(card);
      importOnlyNameCounts.set(key, (importOnlyNameCounts.get(key) || 0) + 1);
    });

    const importedDeckCardTotal = importOnlyAcceptedCards.length + (newCommander ? 1 : 0) + (newSecondCommander ? 1 : 0);
    const shouldReplaceDeckContents = importedDeckCardTotal === 100 && !failed.length;
    const baseCommander = shouldReplaceDeckContents ? (newCommander || null) : (nextDeck.commander ?? newCommander);
    const baseSecondCommander = shouldReplaceDeckContents ? newSecondCommander : (nextDeck.secondCommander || (
      newSecondCommander && baseCommander && isCompatiblePartnerPair(baseCommander, newSecondCommander) ? newSecondCommander : null
    ));
    const existingCards = shouldReplaceDeckContents ? [] : (Array.isArray(nextDeck.cards) ? nextDeck.cards : []);
    const acceptedNewCards = [];
    const overflowDeckCards = [];
    const skippedDuplicateNames = new Set(skippedImportDuplicateNames);
    const mainDeckNameCounts = new Map();
    const commanderCount = (baseCommander ? 1 : 0) + (baseSecondCommander ? 1 : 0);
    let remainingDeckSlots = shouldReplaceDeckContents
      ? Math.max(0, 100 - commanderCount)
      : Math.max(0, 100 - (existingCards.length + commanderCount));

    if (baseCommander?.name) {
      const commanderKey = getIdentityKey(baseCommander.name);
      if (commanderKey) {
        mainDeckNameCounts.set(commanderKey, 1);
      }
    }

    if (baseSecondCommander?.name) {
      const secondCommanderKey = getIdentityKey(baseSecondCommander.name);
      if (secondCommanderKey) {
        mainDeckNameCounts.set(secondCommanderKey, 1);
      }
    }

    existingCards.forEach((card) => {
      const key = getIdentityKey(card?.name);
      if (!key) {
        return;
      }
      mainDeckNameCounts.set(key, (mainDeckNameCounts.get(key) || 0) + 1);
    });

    importOnlyAcceptedCards.forEach((card) => {
      const key = getIdentityKey(card?.name);
      if (!key) {
        if (remainingDeckSlots > 0) {
          acceptedNewCards.push(card);
          remainingDeckSlots -= 1;
        } else {
          overflowDeckCards.push(card);
        }
        return;
      }

      if (!allowsMultipleCopies(card) && (mainDeckNameCounts.get(key) || 0) > 0) {
        skippedDuplicateNames.add(card.name);
        return;
      }

      if (remainingDeckSlots <= 0) {
        overflowDeckCards.push(card);
        return;
      }

      acceptedNewCards.push(card);
      mainDeckNameCounts.set(key, (mainDeckNameCounts.get(key) || 0) + 1);
      remainingDeckSlots -= 1;
    });

    const existingMaybeboard = Array.isArray(nextDeck.maybeboard) ? nextDeck.maybeboard : [];
    const maybeboardNameSet = new Set(
      existingMaybeboard
        .map((card) => getIdentityKey(card?.name))
        .filter(Boolean)
    );
    const acceptedMaybeboardCards = [];
    const skippedMaybeboardNames = new Set();
    const partialOverflowNames = new Set();

    overflowDeckCards.forEach((card) => {
      const key = getIdentityKey(card?.name);
      if (!key) {
        acceptedMaybeboardCards.push(card);
        return;
      }

      if (maybeboardNameSet.has(key) || mainDeckNameCounts.has(key)) {
        skippedMaybeboardNames.add(card.name);
        return;
      }

      acceptedMaybeboardCards.push(card);
      maybeboardNameSet.add(key);
      partialOverflowNames.add(card.name);
    });

    importedMaybeboard.forEach((card) => {
      const key = getIdentityKey(card?.name);
      if (!key) {
        acceptedMaybeboardCards.push(card);
        return;
      }

      if (maybeboardNameSet.has(key) || mainDeckNameCounts.has(key)) {
        skippedMaybeboardNames.add(card.name);
        return;
      }

      acceptedMaybeboardCards.push(card);
      maybeboardNameSet.add(key);
    });

    const mergedMaybeboard = [
      ...existingMaybeboard,
      ...acceptedMaybeboardCards,
    ];

    const existingTokens = Array.isArray(nextDeck.tokens) ? nextDeck.tokens : [];
    const mergedTokens = mergeDeckBuilderTokenCards([...existingTokens, ...importedTokens]);

    const importedCardCount = acceptedNewCards.length + acceptedMaybeboardCards.length + importedTokenCount + (newCommander ? 1 : 0) + (baseSecondCommander === newSecondCommander && newSecondCommander ? 1 : 0);
    const statusParts = [];
    if (importedCardCount) {
      statusParts.push(`Imported ${importedCardCount} card(s).`);
    }
    if (shouldReplaceDeckContents) {
      statusParts.push('Detected a 100-card import and replaced the current deck contents.');
    } else if (partialOverflowNames.size) {
      const overflowNames = [...partialOverflowNames];
      statusParts.push(`Partial import filled the deck to 100 cards and moved ${overflowNames.length} extra card(s) to the maybeboard: ${overflowNames.slice(0, 3).join(', ')}${overflowNames.length > 3 ? '…' : ''}.`);
    }
    if (failed.length) {
      statusParts.push(`Could not find ${failed.length} card(s): ${failed.slice(0, 3).join(', ')}${failed.length > 3 ? '…' : ''}.`);
    }
    if (skippedDuplicateNames.size) {
      const skippedNames = [...skippedDuplicateNames];
      statusParts.push(`Skipped ${skippedNames.length} duplicate singleton card(s): ${skippedNames.slice(0, 3).join(', ')}${skippedNames.length > 3 ? '…' : ''}.`);
    }
    if (skippedMaybeboardNames.size) {
      const skippedNames = [...skippedMaybeboardNames];
      statusParts.push(`Skipped ${skippedNames.length} maybeboard duplicate card(s): ${skippedNames.slice(0, 3).join(', ')}${skippedNames.length > 3 ? '…' : ''}.`);
    }
    const statusMsg = statusParts.join(' ') || 'Import finished.';
    const tone = failed.length || skippedDuplicateNames.size || skippedMaybeboardNames.size ? 'error' : 'success';

    persistDeckBuilderRecord({
      ...nextDeck,
      commander: baseCommander,
      secondCommander: baseSecondCommander,
      cards: [...existingCards, ...acceptedNewCards],
      maybeboard: mergedMaybeboard,
      tokens: mergedTokens,
    }, statusMsg, tone);
    setDeckBuilderImportStatus(statusMsg, tone);
  }

  const nameInput = document.getElementById('deck-builder-name');
  const ownerInput = document.getElementById('deck-builder-owner');
  const powerInput = document.getElementById('deck-builder-power-level');
  const inRotationInput = document.getElementById('deck-builder-in-rotation');
  const searchInput = document.getElementById('deck-builder-search');
  const tokenSearchInput = document.getElementById('deck-builder-token-search');
  const searchResults = document.getElementById('deck-builder-search-results');
  const tokenSearchResults = document.getElementById('deck-builder-token-search-results');
  const selection = document.getElementById('deck-builder-selection');
  const cards = document.getElementById('deck-builder-cards');
  const exportButton = document.getElementById('deck-builder-export');
  const importButton = document.getElementById('deck-builder-import');
  const textList = document.getElementById('deck-builder-text-list');
  const importStatus = document.getElementById('deck-builder-import-status');
  const edhplButton = document.getElementById('deck-builder-edhpl');
  const preconSelect = document.getElementById('deck-builder-precon');
  const preconLoadButton = document.getElementById('deck-builder-precon-load');
  const discardButton = document.getElementById('deck-builder-discard');
  const saveButton = document.getElementById('deck-builder-save');
  const historyLoad = document.getElementById('deck-history-load');
  const historySelect = document.getElementById('deck-history-select');
  const historyCompare = document.getElementById('deck-history-compare');
  const historyRestore = document.getElementById('deck-history-restore');
  const historyStatus = document.getElementById('deck-history-status');
  const historyComparison = document.getElementById('deck-history-comparison');
  let historyDeckId = '';

  historyLoad?.addEventListener('click', async () => {
    const id = activeDeckBuilderRecord?.id;
    if (!id || !deckBuilderRevision) {
      historyStatus.textContent = 'Save the deck before loading versions.';
      return;
    }
    historyStatus.textContent = 'Loading versions...';
    historySelect.replaceChildren();
    historyComparison.textContent = '';
    historyDeckId = '';
    try {
      const result = await deckBuilderRequest(`/api/decks/history?id=${encodeURIComponent(id)}`);
      if (activeDeckBuilderRecord?.id !== id) return;
      historyDeckId = id;
      for (const version of result.versions) {
        const option = document.createElement('option');
        option.value = version.revision;
        option.textContent = `${new Date(version.saved_at).toLocaleString()} — ${version.name}`;
        historySelect.appendChild(option);
      }
      historyStatus.textContent = result.versions.length ? `${result.versions.length} saved version(s).` : 'No previous versions yet.';
    } catch (error) {
      historyStatus.textContent = error.message || 'Unable to load versions.';
    }
  });

  historyCompare?.addEventListener('click', async () => {
    const deck = activeDeckBuilderRecord;
    const version = historySelect.value;
    if (!deck || deck.id !== historyDeckId || !version) {
      historyStatus.textContent = 'Load and select a saved version first.';
      return;
    }
    try {
      const result = await deckBuilderRequest(`/api/decks/history?id=${encodeURIComponent(deck.id)}&version=${encodeURIComponent(version)}`);
      if (activeDeckBuilderRecord?.id !== deck.id || historySelect.value !== version) return;
      const counts = (record) => {
        const map = new Map();
        for (const card of [record.commander, record.secondCommander, ...record.cards].filter(Boolean)) {
          const name = String(card.name || '').trim();
          if (name) map.set(name, (map.get(name) || 0) + 1);
        }
        return map;
      };
      const old = counts(result.deck);
      const current = counts(activeDeckBuilderRecord);
      const names = [...new Set([...old.keys(), ...current.keys()])].sort((a, b) => a.localeCompare(b));
      const differences = names.filter((name) => (old.get(name) || 0) !== (current.get(name) || 0))
        .map((name) => `${name}: ${old.get(name) || 0} → ${current.get(name) || 0}`);
      historyComparison.textContent = `Version → current\nName: ${result.deck.name} → ${activeDeckBuilderRecord.name}\n${differences.length ? differences.join('\n') : 'No card count changes.'}`;
      historyStatus.textContent = 'Comparison includes commanders and main-deck cards.';
    } catch (error) {
      historyStatus.textContent = error.message || 'Unable to compare versions.';
    }
  });

  historyRestore?.addEventListener('click', async () => {
    const deck = activeDeckBuilderRecord;
    const version = historySelect.value;
    if (!deck || deck.id !== historyDeckId || !version || !deckBuilderRevision) {
      historyStatus.textContent = 'Load and select a saved version first.';
      return;
    }
    if (!canCurrentUserEditDeck(deck) || deckBuilderHasUnsavedChanges || deckBuilderSaving) {
      historyStatus.textContent = 'Only the owner or an administrator can restore; save pending changes first.';
      return;
    }
    const revision = deckBuilderRevision;
    const confirmed = await promptLiveConfirm('Restore this version? The current saved version will remain in history.', {
      title: 'Restore deck version', confirmLabel: 'Restore',
    });
    if (!confirmed) return;
    if (activeDeckBuilderRecord?.id !== deck.id || deckBuilderRevision !== revision || deckBuilderHasUnsavedChanges || deckBuilderSaving) {
      historyStatus.textContent = 'The deck changed. Save or reload before restoring.';
      return;
    }
    const editVersion = deckBuilderEditVersion;
    deckBuilderSaving = true;
    try {
      const result = await deckBuilderRequest('/api/decks/history', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id: deck.id, revision, version }),
      });
      if (activeDeckBuilderRecord?.id !== deck.id) return;
      deckBuilderRevision = result.revision;
      if (editVersion === deckBuilderEditVersion) {
        activeDeckBuilderRecord = normalizeDeckRecord(result.deck);
        deckBuilderHasUnsavedChanges = false;
        renderDeckBuilderPage();
        historyStatus.textContent = 'Version restored. Load versions again to refresh the list.';
      } else {
        historyStatus.textContent = 'Version restored on the server; unsaved edits were retained.';
      }
      historyDeckId = '';
      historyComparison.textContent = '';
    } catch (error) {
      historyStatus.textContent = error.message || 'Unable to restore the version.';
    } finally {
      deckBuilderSaving = false;
      renderDeckBuilderPage();
    }
  });
  const undoButton = document.getElementById('deck-builder-undo');
  const manaCurve = document.getElementById('deck-builder-mana-curve');
  document.addEventListener('error', (event) => {
    const image = event.target;
    if (!(image instanceof HTMLImageElement) || !deckBuilderImageStatus
      || !image.matches('.deck-card-preview-image, .deck-card-row-image, .deck-card-art-option img, #card-image-modal-img')) return;
    deckBuilderImageStatus.textContent = 'Some card images could not be loaded. Check your connection or try again later.';
    deckBuilderImageStatus.hidden = false;
  }, true);

  nameInput?.addEventListener('input', () => queueDeckBuilderMetaSave());
  ownerInput?.addEventListener('change', () => {
    deckBuilderOwnerChoice = ownerInput.value;
    renderDeckBuilderOwner(activeDeckBuilderRecord);
  });
  deckBuilderChangeOwnerButton?.addEventListener('click', async () => {
    const deck = activeDeckBuilderRecord;
    if (!deck || !deckBuilderRevision || !deckBuilderUser?.isAdmin || deckBuilderHasUnsavedChanges || deckBuilderSaving) return;
    const version = deckBuilderEditVersion;
    deckBuilderSaving = true;
    updateDeckBuilderSaveButton();
    setDeckBuilderSaveStatus('Changing owner...', 'muted');
    try {
      const result = await deckBuilderRequest('/api/decks/detail', {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id: deck.id, revision: deckBuilderRevision, ownerUserId: deckBuilderOwnerChoice }),
      });
      deckBuilderRevision = result.revision;
      if (version === deckBuilderEditVersion) {
        activeDeckBuilderRecord = normalizeDeckRecord(result.deck);
      } else {
        activeDeckBuilderRecord = { ...activeDeckBuilderRecord, owner: result.deck.owner, ownerUserId: result.deck.ownerUserId };
      }
      deckBuilderOwnerChoice = result.deck.ownerUserId;
      renderDeckBuilderPage();
      setDeckBuilderSaveStatus(version === deckBuilderEditVersion
        ? 'Owner changed.'
        : 'Owner changed; newer changes are retained but must be saved by the deck owner.',
      version === deckBuilderEditVersion ? 'success' : 'error');
    } catch (error) {
      setDeckBuilderSaveStatus(error instanceof Error ? error.message : 'Unable to change owner.', 'error');
    } finally {
      deckBuilderSaving = false;
      updateDeckBuilderSaveButton();
    }
  });
  powerInput?.addEventListener('input', () => queueDeckBuilderMetaSave());
  deckBuilderRatingInputs.forEach(({ input }) => input?.addEventListener('input', () => queueDeckBuilderMetaSave()));
  inRotationInput?.addEventListener('change', () => queueDeckBuilderMetaSave());

  searchInput?.addEventListener('input', () => queueDeckBuilderSearch(searchInput.value));
  searchInput?.addEventListener('keydown', async (event) => {
    if (event.key !== 'Enter' || deckBuilderSearchResultsState.length !== 1) return;
    event.preventDefault();
    await selectAndAddDeckSearchResult(deckBuilderSearchResultsState[0]);
  });

  tokenSearchInput?.addEventListener('input', () => queueDeckBuilderTokenSearch(tokenSearchInput.value));
  tokenSearchInput?.addEventListener('keydown', async (event) => {
    if (event.key !== 'Enter' || deckBuilderTokenSearchResultsState.length !== 1) return;
    event.preventDefault();
    await selectAndAddDeckTokenSearchResult(deckBuilderTokenSearchResultsState[0]);
  });

  searchResults?.addEventListener('click', async (event) => {
    const option = event.target.closest('.deck-search-result');
    if (option) await selectDeckBuilderSearchResult(option.dataset.name || '');
  });
  searchResults?.addEventListener('dblclick', async (event) => {
    const option = event.target.closest('.deck-search-result');
    if (option) await selectAndAddDeckSearchResult(option.dataset.name || '');
  });

  tokenSearchResults?.addEventListener('click', async (event) => {
    const option = event.target.closest('[data-token-name]');
    if (option) await selectAndAddDeckTokenSearchResult(option.dataset.tokenName || '');
  });
  tokenSearchResults?.addEventListener('dblclick', async (event) => {
    const option = event.target.closest('[data-token-name]');
    if (option) await selectAndAddDeckTokenSearchResult(option.dataset.tokenName || '');
  });

  selection?.addEventListener('click', async (event) => {
    if (event.target.closest('#deck-builder-add-card')) {
      event.stopPropagation();
      await addSelectedCardToDeck();
      return;
    }
    if (event.target.closest('#deck-builder-add-token')) {
      event.stopPropagation();
      await addSelectedCardToTokens();
      return;
    }
    if (event.target.closest('#deck-builder-add-maybeboard')) {
      event.stopPropagation();
      await addSelectedCardToMaybeboard();
      return;
    }
    if (event.target.closest('#deck-builder-set-commander')) {
      event.stopPropagation();
      await setSelectedCardAsCommander();
    }
  });

  document.addEventListener('click', async (event) => {
    if (event.target.closest('#deck-builder-add-card')) {
      await addSelectedCardToDeck();
      return;
    }
    if (event.target.closest('#deck-builder-add-token')) {
      await addSelectedCardToTokens();
      return;
    }
    if (event.target.closest('#deck-builder-add-maybeboard')) {
      await addSelectedCardToMaybeboard();
      return;
    }
    if (event.target.closest('#deck-builder-set-commander')) await setSelectedCardAsCommander();
  });

  cards?.addEventListener('pointerdown', (event) => {
    const holdButton = event.target.closest('[data-add-basic], [data-remove-basic]');
    if (holdButton) startDeckBuilderHoldRepeat(holdButton, { applyInitialChange: true });
  });

  cards?.addEventListener('click', async (event) => {
    const cardImage = event.target.closest('.deck-card-row-image');
    if (cardImage) {
      event.preventDefault();
      event.stopPropagation();
      openCardImageModal(cardImage.currentSrc || cardImage.src, cardImage.alt || 'Card image');
      return;
    }

    const changeArtButton = event.target.closest('[data-change-art-id]');
    if (changeArtButton) {
      const cardId = changeArtButton.dataset.changeArtId || '';
      if (!cardId) return;
      if (deckBuilderArtPickerCardId === cardId) {
        deckBuilderArtPickerCardId = '';
        deckBuilderArtPickerState = { status: 'idle', cardId: '', options: [], message: '' };
        const deck = ensureActiveDeckBuilderRecord();
        if (deck) renderDeckBuilderCards(deck);
        return;
      }
      await openDeckBuilderArtPicker(cardId);
      return;
    }

    const applyArtButton = event.target.closest('[data-apply-art-print-id][data-apply-art-card-id]');
    if (applyArtButton) {
      const cardId = applyArtButton.dataset.applyArtCardId || '';
      const printId = applyArtButton.dataset.applyArtPrintId || '';
      const selectedPrint = (deckBuilderArtPickerState.options || []).find((option) => String(option.id || '') === String(printId || ''));
      if (cardId && selectedPrint) applyDeckBuilderCardArt(cardId, selectedPrint);
      return;
    }

    const removeCommanderButton = event.target.closest('[data-remove-commander="true"]');
    if (removeCommanderButton) {
      const isSecond = removeCommanderButton.dataset.removeSecondCommander === 'true';
      removeDeckBuilderCard('', { isCommander: !isSecond, isSecondCommander: isSecond });
      return;
    }

    const setCommanderButton = event.target.closest('[data-set-commander-id]');
    if (setCommanderButton) {
      await setDeckBuilderCardAsCommander(setCommanderButton.dataset.setCommanderId || '');
      return;
    }

    const addFromMaybeboardButton = event.target.closest('[data-add-from-maybeboard-id]');
    if (addFromMaybeboardButton) {
      await addMaybeboardCardToDeck(addFromMaybeboardButton.dataset.addFromMaybeboardId || '');
      return;
    }

    const moveToMaybeboardButton = event.target.closest('[data-move-to-maybeboard-id]');
    if (moveToMaybeboardButton) {
      await moveDeckCardToMaybeboard(moveToMaybeboardButton.dataset.moveToMaybeboardId || '');
      return;
    }

    const removeTokenButton = event.target.closest('[data-remove-token-id]');
    if (removeTokenButton) {
      updateDeckBuilderTokenQuantity(removeTokenButton.dataset.removeTokenId || '', -1);
      return;
    }

    const addTokenButton = event.target.closest('[data-add-token-id]');
    if (addTokenButton) {
      updateDeckBuilderTokenQuantity(addTokenButton.dataset.addTokenId || '', 1);
      return;
    }

    const removeBasicButton = event.target.closest('[data-remove-basic]');
    if (removeBasicButton) {
      if (event.detail !== 0) return;
      removeBasicLandFromDeck(removeBasicButton.dataset.removeBasic || '');
      return;
    }

    const removeCardButton = event.target.closest('.deck-builder-remove-card[data-card-id]');
    if (removeCardButton) {
      removeDeckBuilderCard(removeCardButton.dataset.cardId || '');
      return;
    }

    const addBasicButton = event.target.closest('[data-add-basic]');
    if (addBasicButton) {
      if (event.detail !== 0) return;
      await addBasicLandToDeck(addBasicButton.dataset.addBasic || '');
      return;
    }

    const addUnlimitedButton = event.target.closest('[data-add-unlimited]');
    if (addUnlimitedButton) {
      await addUnlimitedCopyCardToDeck(addUnlimitedButton.dataset.addUnlimited || '');
      return;
    }

    const deckCardRow = event.target.closest('.deck-card-row[data-card-name]');
    if (deckCardRow && !event.target.closest('.deck-builder-remove-card')) {
      const cardId = deckCardRow.dataset.cardId || '';
      if (deckBuilderSelectedDeckCardId === cardId) {
        deckBuilderSelectedDeckCardId = null;
        if (deckBuilderArtPickerCardId === cardId) {
          deckBuilderArtPickerCardId = '';
          deckBuilderArtPickerState = { status: 'idle', cardId: '', options: [], message: '' };
        }
      } else {
        deckBuilderSelectedDeckCardId = cardId;
        deckBuilderSelectedFaceIndex = 0;
        void selectDeckCardByName(deckCardRow.dataset.cardName || '', cardId);
      }
      const deck = ensureActiveDeckBuilderRecord();
      if (deck) renderDeckBuilderCards(deck);
    }
  });

  ['pointerup', 'pointerleave', 'pointercancel'].forEach((eventName) => {
    cards?.addEventListener(eventName, () => stopDeckBuilderHoldRepeat());
  });
  ['pointerup', 'pointercancel'].forEach((eventName) => {
    document.addEventListener(eventName, () => stopDeckBuilderHoldRepeat());
  });

  exportButton?.addEventListener('click', () => {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck) {
      setDeckBuilderImportStatus('No active deck to export.', 'error');
      return;
    }
    if (textList) textList.value = exportDeckAsText(deck);
    setDeckBuilderImportStatus('Deck exported to text above.', 'success');
  });

  importButton?.addEventListener('click', async () => {
    if (!textList?.value?.trim()) {
      setDeckBuilderImportStatus('Paste a deck list above first.', 'error');
      return;
    }
    await importDeckFromText(textList.value);
  });

  deckBuilderPreconSelect?.addEventListener('focus', () => {
    void loadDeckBuilderPreconOptions();
  });
  deckBuilderPreconSelect?.closest('.combined-input-wrapper')?.querySelector('.dropdown-button')
    ?.addEventListener('click', () => deckBuilderPreconSelect.focus());
  deckBuilderPreconSelect?.addEventListener('input', () => {
    if (deckBuilderPreconOptions) {
      renderDeckBuilderProductMenu(deckBuilderPreconSelect, deckBuilderPreconMenu, deckBuilderPreconOptions);
      updateDeckBuilderProductLoadButtons();
    } else {
      void loadDeckBuilderPreconOptions();
    }
  });
  deckBuilderSecretLairInput?.addEventListener('focus', () => {
    void loadDeckBuilderSecretLairOptions();
  });
  deckBuilderSecretLairInput?.closest('.combined-input-wrapper')?.querySelector('.dropdown-button')
    ?.addEventListener('click', () => deckBuilderSecretLairInput.focus());
  deckBuilderSecretLairInput?.addEventListener('input', () => {
    if (deckBuilderSecretLairOptions) {
      renderDeckBuilderProductMenu(deckBuilderSecretLairInput, deckBuilderSecretLairMenu, deckBuilderSecretLairOptions);
      updateDeckBuilderProductLoadButtons();
    } else {
      void loadDeckBuilderSecretLairOptions();
    }
  });

  deckBuilderPreconLoadButton?.addEventListener('click', async () => {
    const option = deckBuilderPreconOptions?.find((entry) => entry.label === deckBuilderPreconSelect?.value);
    if (!option) return;
    preconLoadButton.disabled = true;
    setDeckBuilderImportStatus('Loading precon...', 'muted');
    try {
      const text = await loadPreconDeckText(option.value);
      if (textList) textList.value = text;
      await importDeckFromText(text);
    } catch (error) {
      setDeckBuilderImportStatus(error instanceof Error ? error.message : 'Failed to load precon.', 'error');
    } finally {
      updateDeckBuilderProductLoadButtons();
    }
  });

  deckBuilderSecretLairLoadButton?.addEventListener('click', async () => {
    const option = deckBuilderSecretLairOptions?.find((entry) => entry.label === deckBuilderSecretLairInput?.value);
    if (!option) return;
    deckBuilderSecretLairLoadButton.disabled = true;
    setDeckBuilderImportStatus('Loading Secret Lair product...', 'muted');
    try {
      const text = await loadSecretLairDeckText(option.value);
      if (deckBuilderTextList) deckBuilderTextList.value = text;
      await importDeckFromText(text);
    } catch (error) {
      setDeckBuilderImportStatus(error instanceof Error ? error.message : 'Failed to load Secret Lair product.', 'error');
    } finally {
      updateDeckBuilderProductLoadButtons();
    }
  });

  edhplButton?.addEventListener('click', () => {
    const deck = ensureActiveDeckBuilderRecord();
    if (!deck) {
      setDeckBuilderImportStatus('No active deck to analyze.', 'error');
      return;
    }
    const deckText = buildEdhPowerLevelDeckText(deck);
    if (!deckText.trim()) {
      setDeckBuilderImportStatus('Add cards before analyzing deck strength.', 'error');
      return;
    }
    window.open(`https://edhpowerlevel.com?d=${encodeEdhPowerLevelDeck(deckText)}`, '_blank', 'noopener,noreferrer');
    setDeckBuilderImportStatus('Opened EDHPowerLevel analysis in a new tab.', 'success');
  });

  discardButton?.addEventListener('click', async () => {
    const deck = activeDeckBuilderRecord;
    if (!deck?.id) return;
    if (!canCurrentUserEditDeck(deck)) {
      setDeckBuilderSaveStatus(getDeckReadOnlyMessage(deck), 'error');
      return;
    }
    const confirmed = await promptLiveConfirm(`Delete "${deck.name}"? It can be restored from Deck Lists for 90 days.`, {
      title: 'Delete deck',
      confirmLabel: 'Delete deck',
    });
    if (!confirmed) return;
    try {
      if (deckBuilderRevision) {
        await deckBuilderRequest('/api/decks/detail', {
          method: 'DELETE',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id: deck.id, revision: deckBuilderRevision }),
        });
      }
      deckBuilderHasUnsavedChanges = false;
      activeDeckBuilderId = '';
      activeDeckBuilderRecord = null;
      window.location.href = 'decklists.html';
    } catch (error) {
      setDeckBuilderSaveStatus(error instanceof Error ? error.message : 'Unable to delete deck.', 'error');
    }
  });

  saveButton?.addEventListener('click', async () => await saveActiveDeckBuilderDeck());

  undoButton?.addEventListener('click', async () => await undoDeckBuilderChange());

  manaCurve?.addEventListener('click', async (event) => {
    const bar = event.target.closest('.deck-builder-curve-bar[data-mana-value]');
    if (!(bar instanceof HTMLButtonElement) || bar.disabled) return;
    const manaValue = Number.parseInt(bar.dataset.manaValue || '', 10);
    if (Number.isFinite(manaValue)) await showDeckBuilderManaValueCards(manaValue);
  });

  deckBuilderHealth?.addEventListener('input', () => renderDeckBuilderRecommendations(activeDeckBuilderRecord));
  deckBuilderRecommendationFilters?.addEventListener('input', () => {
    deckBuilderRecommendationRequestId += 1;
    deckBuilderRecommendationState = null;
    renderDeckBuilderRecommendations(activeDeckBuilderRecord);
  });
  deckBuilderHealth?.addEventListener('click', (event) => {
    const button = event.target.closest('[data-recommendation-category]');
    if (button && !button.disabled) void loadDeckBuilderRecommendations(button.dataset.recommendationCategory);
  });
  deckBuilderRecommendationSearch?.addEventListener('click', () => void loadDeckBuilderRecommendations('custom'));
  deckBuilderCommanderSuggestions?.addEventListener('click', () => void loadDeckBuilderRecommendations('commander'));
  deckBuilderRecommendationResults?.addEventListener('click', async (event) => {
    const image = event.target.closest('.deck-card-row-image');
    if (image) {
      openCardImageModal(image.currentSrc || image.src, image.alt || 'Card image');
      return;
    }
    const button = event.target.closest('[data-recommendation-add]');
    const deck = activeDeckBuilderRecord;
    const state = deckBuilderRecommendationState;
    if (!button || button.disabled || !deck || !state || state.key !== getDeckRecommendationKey(deck)) return;
    const card = getAvailableDeckRecommendations(deck, state)[Number(button.dataset.recommendationAdd)];
    if (card) await addCardToMaybeboard(deck, card);
  });
  deckBuilderRecommendationMore?.addEventListener('click', () => {
    const deck = activeDeckBuilderRecord;
    const state = deckBuilderRecommendationState;
    if (!deck || !state || state.key !== getDeckRecommendationKey(deck)) return;
    if (getAvailableDeckRecommendations(deck, state).length > state.visible) {
      state.visible += 8;
      renderDeckBuilderRecommendations(deck);
    } else {
      state.visible += 8;
      void loadDeckBuilderRecommendations(state.category, true);
    }
  });

  window.addEventListener('beforeunload', (event) => {
    if (typeof hasUnsavedDeckBuilderChanges === 'function' && hasUnsavedDeckBuilderChanges()) {
      event.preventDefault();
      event.returnValue = '';
    }
  });

  window.addEventListener('commander:auth', async (event) => {
    if (!deckBuilderPage) return;
    const user = event.detail?.user || null;
    if (deckBuilderUser?.username === user?.username && deckBuilderUser) return;
    deckBuilderUser = user;
    const requestId = ++deckBuilderLoadId;
    deckBuilderPerformance = null;
    deckBuilderPerformanceError = '';
    deckBuilderOwners = null;
    deckBuilderOwnersError = '';
    deckBuilderOwnerChoice = null;
    deckBuilderBanList = null;
    deckBuilderBanListStatus = user ? 'Checking the Commander ban list...' : '';
    if (user) {
      deckBuilderCardRequest('/api/deck-cards?mode=banned').then((result) => {
        if (requestId !== deckBuilderLoadId) return;
        if (!Array.isArray(result.names) || !result.names.length
          || result.names.some((name) => typeof name !== 'string' || !name.trim())) throw new Error('Invalid ban list response.');
        deckBuilderBanList = new Set(result.names.map((name) => name.trim().toLowerCase()));
        deckBuilderBanListStatus = '';
        if (activeDeckBuilderRecord) {
          renderDeckBuilderValidation(activeDeckBuilderRecord);
          renderDeckBuilderSelection();
          renderDeckBuilderCards(activeDeckBuilderRecord);
        }
      }).catch((error) => {
        if (requestId !== deckBuilderLoadId) return;
        deckBuilderBanListStatus = `Unable to check the Commander ban list: ${error.message || 'service unavailable'}. Banned cards cannot be verified.`;
        if (activeDeckBuilderRecord) renderDeckBuilderValidation(activeDeckBuilderRecord);
      });
    }
    if (user?.isAdmin) {
      deckBuilderRequest('/api/decks/owners').then((result) => {
        if (requestId !== deckBuilderLoadId) return;
        if (!Array.isArray(result.players) || result.players.some((owner) => typeof owner.username !== 'string' || typeof owner.displayName !== 'string')) {
          throw new Error('Invalid owner list.');
        }
        deckBuilderOwners = result.players;
        renderDeckBuilderOwner(activeDeckBuilderRecord);
      }).catch((error) => {
        if (requestId !== deckBuilderLoadId) return;
        deckBuilderOwnersError = error instanceof Error ? error.message : 'Unable to load owners.';
        renderDeckBuilderOwner(activeDeckBuilderRecord);
      });
    }
    if (user) {
      deckBuilderRequest('/api/stats/rankings').then((result) => {
        if (requestId !== deckBuilderLoadId) return;
        if (!Array.isArray(result.commanders)) throw new Error('Invalid performance response.');
        deckBuilderPerformance = result.commanders;
        if (activeDeckBuilderRecord) renderDeckBuilderBreakdown(activeDeckBuilderRecord);
      }).catch((error) => {
        if (requestId !== deckBuilderLoadId) return;
        deckBuilderPerformanceError = error instanceof Error ? error.message : 'Performance is unavailable.';
        if (activeDeckBuilderRecord) renderDeckBuilderBreakdown(activeDeckBuilderRecord);
      });
    }
    if (deckBuilderHasUnsavedChanges && activeDeckBuilderRecord) {
      renderDeckBuilderPage();
      setDeckBuilderSaveStatus(user?.username === activeDeckBuilderRecord.ownerUserId || user?.isAdmin
        ? 'Unsaved changes retained.' : 'Unsaved changes retained. Log in as the deck owner to save.', 'error');
      return;
    }
    activeDeckBuilderRecord = null;
    activeDeckBuilderId = '';
    deckBuilderRevision = null;
    if (!user) {
      renderDeckBuilderPage();
      setDeckBuilderSaveStatus('Log in to view and edit decks.', 'muted');
      return;
    }
    const id = getQueryParam('deckId');
    if (!id) {
      renderDeckBuilderPage();
      return;
    }
    renderDeckBuilderPage();
    setDeckBuilderSaveStatus('Loading deck...', 'muted');
    try {
      const result = await deckBuilderRequest(`/api/decks/detail?id=${encodeURIComponent(id)}`);
      if (requestId !== deckBuilderLoadId) return;
      activeDeckBuilderRecord = normalizeDeckRecord(result.deck);
      activeDeckBuilderId = id;
      deckBuilderRevision = result.revision;
      deckBuilderOwnerChoice = result.deck.ownerUserId;
      renderDeckBuilderPage();
      if (canCurrentUserEditDeck(activeDeckBuilderRecord)) setDeckBuilderSaveStatus('Deck loaded.', 'muted');
    } catch (error) {
      if (requestId !== deckBuilderLoadId) return;
      setDeckBuilderSaveStatus(error instanceof Error ? error.message : 'Unable to load deck.', 'error');
    }
  });

})();