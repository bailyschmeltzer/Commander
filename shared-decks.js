// Shared deck normalization, matching and validation helpers.
// Classic script: loaded before app.js, which provides the lookups these call.
function getDeckCardPrimaryType(typeLine) {
  const normalizedTypeLine = String(typeLine || '').toLowerCase();
  const typePriority = ['creature', 'artifact', 'enchantment', 'planeswalker', 'battle', 'instant', 'sorcery', 'land'];
  const matchedType = typePriority.find((type) => normalizedTypeLine.includes(type));
  return matchedType ? matchedType.charAt(0).toUpperCase() + matchedType.slice(1) : 'Other';
}

function normalizeDeckCardFace(face) {
  if (!face || typeof face !== 'object') {
    return null;
  }

  const name = String(face.name || '').trim();
  const manaCost = String(face.manaCost || '').trim();
  const typeLine = String(face.typeLine || '').trim();
  const oracleText = String(face.oracleText || '').trim();
  const imageUri = String(face.imageUri || '').trim();
  const imageLargeUri = String(face.imageLargeUri || '').trim();
  const imagePngUri = String(face.imagePngUri || '').trim();
  const power = String(face.power || '').trim();
  const toughness = String(face.toughness || '').trim();
  const loyalty = String(face.loyalty || '').trim();
  const defense = String(face.defense || '').trim();

  if (!name && !manaCost && !typeLine && !oracleText && !imageUri && !imageLargeUri && !imagePngUri && !power && !toughness && !loyalty && !defense) {
    return null;
  }

  return {
    name,
    manaCost,
    typeLine,
    oracleText,
    imageUri,
    imageLargeUri,
    imagePngUri,
    power,
    toughness,
    loyalty,
    defense,
  };
}

function normalizeDeckCardEntry(card) {
  if (!card || typeof card !== 'object') {
    return null;
  }

  const name = String(card.name || '').trim();
  if (!name) {
    return null;
  }

  const typeLine = String(card.typeLine || '').trim();

  return {
    id: String(card.id || generateId()).trim(),
    oracleId: String(card.oracleId || '').trim(),
    name,
    manaCost: String(card.manaCost || '').trim(),
    typeLine,
    oracleText: String(card.oracleText || '').trim(),
    cardType: String(card.cardType || getDeckCardPrimaryType(typeLine)).trim() || 'Other',
    scryfallUri: String(card.scryfallUri || '').trim(),
    imageUri: String(card.imageUri || '').trim(),
    imageLargeUri: String(card.imageLargeUri || '').trim(),
    cardFaces: Array.isArray(card.cardFaces)
      ? card.cardFaces.map((face) => ({
        name: String(face?.name || '').trim(),
        manaCost: String(face?.manaCost || '').trim(),
        typeLine: String(face?.typeLine || '').trim(),
        oracleText: String(face?.oracleText || '').trim(),
        imageUri: String(face?.imageUri || '').trim(),
        imageLargeUri: String(face?.imageLargeUri || '').trim(),
        imagePngUri: String(face?.imagePngUri || '').trim(),
        power: String(face?.power || '').trim(),
        toughness: String(face?.toughness || '').trim(),
        loyalty: String(face?.loyalty || '').trim(),
        defense: String(face?.defense || '').trim(),
      })).filter((face) => face.name || face.oracleText || face.typeLine || face.manaCost || face.power || face.toughness || face.loyalty || face.defense)
      : [],
    colorIdentity: Array.isArray(card.colorIdentity) ? card.colorIdentity.map((value) => String(value || '').trim()).filter(Boolean) : [],
    power: String(card.power || '').trim(),
    toughness: String(card.toughness || '').trim(),
    loyalty: String(card.loyalty || '').trim(),
    defense: String(card.defense || '').trim(),
    count: Number.isFinite(Number(card.count)) ? Math.max(1, Number(card.count)) : 1,
    isBanned: Boolean(card.isBanned),
    isGameChanger: Boolean(card.isGameChanger),
    isCommanderLegal: typeof card.isCommanderLegal === 'boolean' ? card.isCommanderLegal : null,
    isToken: Boolean(card.isToken),
  };
}

function mergeDeckBuilderTokenCards(cards) {
  const tokensByKey = new Map();
  cards.forEach((card) => {
    if (!card || !card.name) {
      return;
    }
    const key = getIdentityKey(card.name);
    if (!key) {
      return;
    }
    const count = Number.isFinite(Number(card.count)) ? Math.max(1, Number(card.count)) : 1;
    if (!tokensByKey.has(key)) {
      tokensByKey.set(key, { ...card, count, id: String(card.id || generateId()).trim() });
      return;
    }
    const existing = tokensByKey.get(key);
    existing.count = (Number.isFinite(Number(existing.count)) ? Math.max(1, Number(existing.count)) : 1) + count;
  });
  return [...tokensByKey.values()];
}

function normalizeDeckPowerLevel(value) {
  if (value === '' || value === null || typeof value === 'undefined') {
    return null;
  }

  const parsed = Number(value);
  if (!Number.isFinite(parsed)) {
    return null;
  }

  return Math.min(10, Math.max(0, Math.round(parsed * 10) / 10));
}

function normalizeDeckRating(value, min, max, integer = false) {
  if (value === '' || value === null || typeof value === 'undefined') return null;
  const parsed = Number(value);
  return Number.isFinite(parsed) && parsed >= min && parsed <= max && (!integer || Number.isInteger(parsed))
    ? parsed : null;
}

function normalizeDeckRecord(entry) {
  if (!entry || typeof entry !== 'object') {
    return null;
  }

  const name = String(entry.name || '').trim() || 'Untitled Deck';
  const owner = normalizeIdentityLabel(entry.owner || '');
  const ownerUserId = String(entry.ownerUserId || '').trim().toLowerCase();
  const commander = normalizeDeckCardEntry(entry.commander);
  // A secondCommander without a primary commander is invalid — clear it.
  const secondCommander = commander ? normalizeDeckCardEntry(entry.secondCommander) : null;
  const cards = Array.isArray(entry.cards)
    ? entry.cards.map(normalizeDeckCardEntry).filter(Boolean)
    : [];
  const maybeboard = Array.isArray(entry.maybeboard)
    ? entry.maybeboard.map(normalizeDeckCardEntry).filter(Boolean)
    : [];
  const tokens = Array.isArray(entry.tokens)
    ? mergeDeckBuilderTokenCards(entry.tokens.map(normalizeDeckCardEntry).filter(Boolean))
    : [];

  return {
    id: String(entry.id || generateId()).trim(),
    name,
    owner,
    ownerUserId,
    commander,
    secondCommander,
    cards,
    maybeboard,
    tokens,
    inRotation: entry.inRotation !== false,
    powerLevel: normalizeDeckPowerLevel(entry.powerLevel),
    efficiency: normalizeDeckRating(entry.efficiency, 0, 10),
    bracket: normalizeDeckRating(entry.bracket, 1, 5, true),
    score: normalizeDeckRating(entry.score, 0, 1000, true),
    createdAt: String(entry.createdAt || new Date().toISOString()).trim(),
    updatedAt: String(entry.updatedAt || entry.createdAt || new Date().toISOString()).trim(),
  };
}

function getBestMatchingDeckForCommander(commanderName, decks, ownerKey = '') {
  if (!commanderName || !Array.isArray(decks) || !decks.length) {
    return null;
  }

  const inputKey = getIdentityKey(commanderName);
  if (!inputKey) {
    return null;
  }

  let best = { score: 0, deck: null };
  decks.forEach((deck) => {
    if (!deck?.commander?.name) {
      return;
    }

    if (ownerKey && getIdentityKey(deck.owner || '') !== ownerKey) {
      return;
    }

    const deckCommanderKey = getIdentityKey(deck.commander.name);
    if (!deckCommanderKey) {
      return;
    }

    const score = getStringSimilarity(inputKey, deckCommanderKey);
    if (score > best.score) {
      best = { score, deck };
    }
  });

  return best.score >= 0.9 ? best.deck : null;
}

function getCommanderEquivalenceKey({ name = '', oracleId = '' } = {}) {
  const normalizedOracleId = String(oracleId || '').trim().toLowerCase();
  if (normalizedOracleId) {
    return `oracle:${normalizedOracleId}`;
  }

  const normalizedNameKey = getIdentityKey(name);
  return normalizedNameKey ? `name:${normalizedNameKey}` : '';
}

function resolveLinkedDeckIdForDeckList(entry, decks = loadDecks()) {
  if (!entry) {
    return '';
  }

  const normalizedDeckId = String(entry.deckId || '').trim();
  if (normalizedDeckId && decks.some((deck) => deck.id === normalizedDeckId)) {
    return normalizedDeckId;
  }

  const commanderKey = getCommanderEquivalenceKey({
    name: entry.commander,
    oracleId: entry.commanderOracleId,
  });
  if (!commanderKey) {
    return '';
  }

  const ownerKey = getIdentityKey(entry.owner || '');
  const exactMatch = decks.find((deck) => {
    const deckCommanderKey = getCommanderEquivalenceKey({
      name: deck.commander?.name || '',
      oracleId: deck.commander?.oracleId || '',
    });
    if (deckCommanderKey !== commanderKey) {
      return false;
    }
    if (!ownerKey) {
      return true;
    }
    return getIdentityKey(deck.owner || '') === ownerKey;
  });

  if (exactMatch) {
    return exactMatch.id;
  }

  const fallbackDeck = getBestMatchingDeckForCommander(entry.commander, decks, ownerKey);
  return fallbackDeck?.id || '';
}

// --- Color identity helpers ---

const COLOR_LETTER_NAMES = { W: 'White', U: 'Blue', B: 'Black', R: 'Red', G: 'Green' };

function extractColorsFromManaSymbols(text) {
  const colors = new Set();
  const symbols = String(text || '').match(/\{[^}]+\}/g) || [];
  symbols.forEach((sym) => {
    const letters = sym.match(/[WUBRG]/gi) || [];
    letters.forEach((l) => colors.add(l.toUpperCase()));
  });
  return colors;
}

function withoutReminderText(value) {
  let result = '';
  let depth = 0;
  for (const character of String(value || '')) {
    if (character === '(') depth += 1;
    else if (character === ')' && depth) depth -= 1;
    else if (!depth) result += character;
  }
  return result;
}

function getCardEffectiveColorIdentity(card) {
  const colors = new Set(
    (Array.isArray(card?.colorIdentity) ? card.colorIdentity : [])
      .map((c) => String(c).toUpperCase())
      .filter((c) => 'WUBRG'.includes(c))
  );
  const textsToScan = [card?.manaCost, withoutReminderText(card?.oracleText)];
  if (Array.isArray(card?.cardFaces)) {
    card.cardFaces.forEach((face) => {
      textsToScan.push(face?.manaCost, withoutReminderText(face?.oracleText));
    });
  }
  textsToScan.forEach((t) => extractColorsFromManaSymbols(t).forEach((c) => colors.add(c)));
  return colors;
}

function getDeckValidationSummary(deck, isBanned = (card) => Boolean(card.isBanned)) {
  const normalizedDeck = deck?.cards && deck?.commander ? deck : normalizeDeckRecord(deck);
  const commander = normalizedDeck?.commander || null;
  const secondCommander = normalizedDeck?.secondCommander || null;

  // Build a flat list of all names across both commanders + main deck (for duplicate detection)
  const cardNames = [];
  if (commander?.name) cardNames.push(commander.name);
  if (secondCommander?.name) cardNames.push(secondCommander.name);
  normalizedDeck.cards.forEach((card) => {
    if (card?.name) cardNames.push(card.name);
  });

  // Cards whose oracle text says "a deck can have any number of cards named …" are exempt
  // from the singleton rule, as are basic lands (detected by name key).
  const BASIC_LAND_KEYS = new Set(['plains', 'island', 'swamp', 'mountain', 'forest', 'wastes',
    'snow-covered plains', 'snow-covered island', 'snow-covered swamp', 'snow-covered mountain', 'snow-covered forest']);
  // Build a set of unlimited-copy card name keys from actual card objects
  const unlimitedCopyKeys = new Set();
  [...normalizedDeck.cards, commander, secondCommander]
    .filter(Boolean)
    .forEach((c) => { if (window.CommanderDeckRules.isUnlimitedCopiesCard(c)) unlimitedCopyKeys.add(getIdentityKey(c.name)); });

  const duplicates = [];
  const seenCount = new Map();
  cardNames.forEach((name) => {
    const key = getIdentityKey(name);
    if (!key || BASIC_LAND_KEYS.has(key) || unlimitedCopyKeys.has(key)) return;
    const count = (seenCount.get(key) || 0) + 1;
    seenCount.set(key, count);
    if (count === 2) duplicates.push(name);
  });

  const bannedCards = [];
  if (commander && isBanned(commander)) bannedCards.push(commander.name);
  if (secondCommander && isBanned(secondCommander)) bannedCards.push(secondCommander.name);
  normalizedDeck.cards.forEach((card) => {
    if (isBanned(card)) bannedCards.push(card.name);
  });

  const commanderCount = (commander ? 1 : 0) + (secondCommander ? 1 : 0);
  const totalCards = normalizedDeck.cards.length + commanderCount;

  // Color identity — union of both commanders when a partner pair is present
  const colorViolations = [];
  if (commander) {
    const commanderIdentity = getCardEffectiveColorIdentity(commander);
    if (secondCommander) {
      getCardEffectiveColorIdentity(secondCommander).forEach((c) => commanderIdentity.add(c));
    }
    normalizedDeck.cards.forEach((card) => {
      const cardIdentity = getCardEffectiveColorIdentity(card);
      const illegal = [...cardIdentity].filter((c) => !commanderIdentity.has(c));
      if (illegal.length) {
        const illegalNames = illegal.map((c) => COLOR_LETTER_NAMES[c] || c).join('/');
        colorViolations.push(`${card.name} (${illegalNames})`);
      }
    });
  }

  // A valid deck has exactly 1 or 2 commanders (partner) and 100 total cards
  const validCommanderCount = commanderCount === 1 || commanderCount === 2;
  return {
    commanderCount,
    totalCards,
    duplicates,
    bannedCards,
    colorViolations,
    isValid: validCommanderCount && totalCards === 100 && !duplicates.length && !bannedCards.length && !colorViolations.length,
  };
}

function getExactKnownCommander(rawCommander, knownCommanders) {
  const commanderKey = getIdentityKey(rawCommander);
  if (!commanderKey) {
    return '';
  }

  return (Array.isArray(knownCommanders) ? knownCommanders : [])
    .find((commander) => getIdentityKey(commander) === commanderKey) || '';
}

function getBestCommanderSuggestion(rawCommander, knownCommanders) {
  const inputKey = getIdentityKey(rawCommander);
  if (!inputKey) {
    return '';
  }

  let best = { score: 0, commander: '' };
  (Array.isArray(knownCommanders) ? knownCommanders : []).forEach((commander) => {
    const candidateKey = getIdentityKey(commander);
    const score = getStringSimilarity(inputKey, candidateKey);
    if (score > best.score) {
      best = { score, commander };
    }
  });

  return best.score >= 0.75 ? best.commander : '';
}

async function fetchDeckCardByNameWithFallback(name) {
  if (!name || !name.trim()) {
    return null;
  }

  try {
    const card = await fetchDeckCardByName(name);
    if (card) {
      return card;
    }
  } catch (error) {
    // Fall through to search fallback when exact lookup fails.
  }

  try {
    const results = await fetchDeckSearchResultsList(name);
    if (!results.length) {
      return null;
    }

    for (let i = 0; i < Math.min(results.length, 5); i += 1) {
      const candidate = results[i];
      if (!candidate) {
        continue;
      }

      try {
        const card = await fetchDeckCardByName(candidate);
        if (card) {
          return card;
        }
      } catch (error) {
        // Ignore individual candidate lookup failures.
      }
    }
  } catch (error) {
    // Ignore search fallback failures.
  }

  return null;
}

async function resolveCommanderInput(rawCommander, knownCommanders) {
  if (!rawCommander || !rawCommander.trim()) {
    return '';
  }

  try {
    const card = await fetchDeckCardByNameWithFallback(rawCommander);
    if (card?.name) {
      return card.name;
    }
  } catch (error) {
    // Ignore lookup failures during validation.
  }

  const exactKnown = getExactKnownCommander(rawCommander, knownCommanders);
  if (exactKnown) {
    return exactKnown;
  }

  return '';
}

async function canonicalizeCommanderInputValue(rawCommander) {
  const knownCommandersList = getKnownCommanderOptions();
  const resolvedCardName = await resolveCommanderInput(rawCommander, knownCommandersList);
  if (resolvedCardName) {
    return resolvedCardName;
  }

  const suggestion = getBestCommanderSuggestion(rawCommander, knownCommandersList);
  if (suggestion) {
    return suggestion;
  }

  return '';
}

async function validateCommanderEntries(rows, { allowExactCardLookup = true } = {}) {
  const knownCommandersList = Array.from(new Set(buildCanonicalIdentityMapFromValues(knownCommanders).values())).filter(Boolean);

  for (const row of rows) {
    const rawCommander = String(row.commanderRaw || row.commander || '').trim();
    if (!rawCommander) {
      return `Enter a commander for ${row.player}.`;
    }

    if (allowExactCardLookup) {
      const resolved = await resolveCommanderInput(rawCommander, knownCommandersList);
      if (resolved) {
        row.commander = resolved;
        continue;
      }
    }

    const exactMatch = getExactKnownCommander(rawCommander, knownCommandersList);
    if (exactMatch) {
      row.commander = exactMatch;
      continue;
    }

    const suggestion = getBestCommanderSuggestion(rawCommander, knownCommandersList);
    if (suggestion) {
      const confirmed = await promptLiveConfirm(
        `Commander "${rawCommander}" does not exactly match a known commander. Did you mean "${suggestion}"?`,
        { title: 'Confirm commander', confirmLabel: 'Use suggestion' },
      );
      if (confirmed) {
        row.commander = suggestion;
        continue;
      }
      return `Please correct the commander for ${row.player}: ${rawCommander}.`;
    }

    return `Commander "${rawCommander}" is not recognized. Enter the exact card name or choose a known commander.`;
  }

  return '';
}
