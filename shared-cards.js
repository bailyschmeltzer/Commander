// Card and deck data normalization utilities

import { getIdentityKey, normalizeIdentityLabel, canonicalizeIdentityValue, recordIdentityVariant, buildCanonicalIdentityMap, normalizeIdentityList, normalizeIdentityValues, scanIdentityValues } from './shared-strings.js';

export function parseJsonSafe(value, fallback) {
  try {
    return JSON.parse(value);
  } catch (error) {
    return fallback;
  }
}

export function getDerivedCacheBucket(games, derivedGamesCache) {
  if (!Array.isArray(games)) {
    return {};
  }

  if (!derivedGamesCache.has(games)) {
    derivedGamesCache.set(games, {});
  }

  return derivedGamesCache.get(games);
}

export function getDeckCardPrimaryType(typeLine) {
  const normalizedTypeLine = String(typeLine || '').toLowerCase();
  const typePriority = ['creature', 'artifact', 'enchantment', 'planeswalker', 'battle', 'instant', 'sorcery', 'land'];
  const matchedType = typePriority.find((type) => normalizedTypeLine.includes(type));
  return matchedType ? matchedType.charAt(0).toUpperCase() + matchedType.slice(1) : 'Other';
}

export function normalizeDeckCardFace(face) {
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

export function normalizeDeckCardEntry(card, generateId) {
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
    isCommanderLegal: Boolean(card.isCommanderLegal),
    isToken: Boolean(card.isToken),
  };
}

export function mergeDeckBuilderTokenCards(cards, generateId) {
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

export function normalizeDeckPowerLevel(value) {
  if (value === '' || value === null || typeof value === 'undefined') {
    return null;
  }

  const parsed = Number(value);
  if (!Number.isFinite(parsed)) {
    return null;
  }

  return Math.min(10, Math.max(0, Math.round(parsed * 10) / 10));
}

export function normalizeDeckRecord(entry, generateId) {
  if (!entry || typeof entry !== 'object') {
    return null;
  }

  const name = String(entry.name || '').trim() || 'Untitled Deck';
  const owner = normalizeIdentityLabel(entry.owner || '');
  const ownerUserId = String(entry.ownerUserId || '').trim().toLowerCase();
  const commander = normalizeDeckCardEntry(entry.commander, generateId);
  const secondCommander = commander ? normalizeDeckCardEntry(entry.secondCommander, generateId) : null;
  const cards = Array.isArray(entry.cards)
    ? entry.cards.map((card) => normalizeDeckCardEntry(card, generateId)).filter(Boolean)
    : [];
  const maybeboard = Array.isArray(entry.maybeboard)
    ? entry.maybeboard.map((card) => normalizeDeckCardEntry(card, generateId)).filter(Boolean)
    : [];
  const tokens = Array.isArray(entry.tokens)
    ? mergeDeckBuilderTokenCards(entry.tokens.map((card) => normalizeDeckCardEntry(card, generateId)).filter(Boolean), generateId)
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
    createdAt: String(entry.createdAt || new Date().toISOString()).trim(),
    updatedAt: String(entry.updatedAt || entry.createdAt || new Date().toISOString()).trim(),
  };
}

export function normalizeDraftResultEntry(entry, index, identityMaps, generateId) {
  if (!entry || typeof entry !== 'object') {
    return null;
  }

  const parseCount = (value) => {
    const rawValue = String(value ?? '').trim();
    const parsedValue = Number(rawValue);
    return rawValue && Number.isSafeInteger(parsedValue) && parsedValue >= 0 ? parsedValue : null;
  };
  const player = canonicalizeIdentityValue(entry.player, identityMaps.playerMap);
  const setName = String(entry.setName || '').trim();
  const wins = parseCount(entry.wins);
  const losses = parseCount(entry.losses);
  const ties = parseCount(entry.ties);
  const placement = Number(entry.placement);
  if (!player || !setName || wins === null || losses === null || ties === null || !Number.isSafeInteger(placement) || placement < 1) {
    return null;
  }

  const validColors = new Set(['W', 'U', 'B', 'R', 'G']);
  const colors = [...new Set((Array.isArray(entry.colors) ? entry.colors : [])
    .map((color) => String(color || '').trim().toUpperCase())
    .filter((color) => validColors.has(color)))];

  return {
    id: String(entry.id || `draft-result-${index}`).trim() || generateId(),
    date: String(entry.date || '').trim(),
    player,
    setCode: String(entry.setCode || '').trim().toLowerCase(),
    setName,
    wins,
    losses,
    ties,
    placement,
    colors,
  };
}

export function buildAppStateIdentityMaps(state) {
  const playerBuckets = new Map();
  const commanderBuckets = new Map();
  const recordPlayer = (value) => recordIdentityVariant(playerBuckets, value);
  const recordCommander = (value) => recordIdentityVariant(commanderBuckets, value);

  scanIdentityValues(Array.isArray(state?.games) ? state.games : [], recordPlayer, recordCommander, 'games');
  scanIdentityValues(Array.isArray(state?.deckLists) ? state.deckLists : [], recordPlayer, recordCommander, 'deckLists');
  scanIdentityValues(Array.isArray(state?.records) ? state.records : [], recordPlayer, recordCommander, 'records');
  scanIdentityValues(Array.isArray(state?.draftResults) ? state.draftResults : [], recordPlayer, recordCommander, 'draftResults');
  Object.keys(state?.powerLevels && typeof state.powerLevels === 'object' ? state.powerLevels : {}).forEach(recordCommander);

  return {
    playerMap: buildCanonicalIdentityMap(playerBuckets),
    commanderMap: buildCanonicalIdentityMap(commanderBuckets),
  };
}

export function normalizeActiveGameStateData(state) {
  if (!state || typeof state !== 'object') {
    return null;
  }

  const playerBuckets = new Map();
  const commanderBuckets = new Map();
  (Array.isArray(state.players) ? state.players : []).forEach((player) => {
    recordIdentityVariant(playerBuckets, player?.name);
    recordIdentityVariant(commanderBuckets, player?.commander);
    (Array.isArray(player?.killedPlayers) ? player.killedPlayers : []).forEach((killedPlayer) => {
      recordIdentityVariant(playerBuckets, killedPlayer);
    });
  });

  const playerMap = buildCanonicalIdentityMap(playerBuckets);
  const commanderMap = buildCanonicalIdentityMap(commanderBuckets);

  return {
    ...state,
    players: (Array.isArray(state.players) ? state.players : []).map((player) => ({
      ...player,
      name: canonicalizeIdentityValue(player?.name, playerMap),
      commander: canonicalizeIdentityValue(player?.commander, commanderMap),
      killedPlayers: normalizeIdentityList(player?.killedPlayers || [], playerMap),
    })),
  };
}

export function normalizeAppStateData(state, normalizeSavedGameEntry, generateId) {
  const baseState = {
    games: Array.isArray(state?.games) ? state.games : [],
    powerLevels: state?.powerLevels && typeof state.powerLevels === 'object' ? state.powerLevels : {},
    deckLists: Array.isArray(state?.deckLists) ? state.deckLists : [],
    decks: Array.isArray(state?.decks) ? state.decks : [],
    records: Array.isArray(state?.records) ? state.records : [],
    draftResults: Array.isArray(state?.draftResults) ? state.draftResults : [],
    activeGame: state?.activeGame && typeof state.activeGame === 'object' ? state.activeGame : null,
    activeGameUndo: Array.isArray(state?.activeGameUndo) ? state.activeGameUndo : [],
  };

  const identityMaps = buildAppStateIdentityMaps(baseState);
  const normalizedPowerLevels = {};
  Object.entries(baseState.powerLevels).forEach(([commander, value]) => {
    const canonicalCommander = canonicalizeIdentityValue(commander, identityMaps.commanderMap);
    if (!canonicalCommander || typeof value !== 'number' || Number.isNaN(value)) {
      return;
    }

    normalizedPowerLevels[canonicalCommander] = value;
  });

  return {
    games: (Array.isArray(baseState.games) ? baseState.games : []).map((game) => normalizeSavedGameEntry(game, baseState.decks)),
    powerLevels: normalizedPowerLevels,
    deckLists: normalizeIdentityValues(baseState.deckLists, identityMaps, 'deckLists'),
    decks: baseState.decks.map((deck) => normalizeDeckRecord(deck, generateId)).filter(Boolean),
    records: normalizeIdentityValues(baseState.records, identityMaps, 'records'),
    draftResults: baseState.draftResults.map((entry, index) => normalizeDraftResultEntry(entry, index, identityMaps, generateId)).filter(Boolean),
    activeGame: normalizeActiveGameStateData(baseState.activeGame),
    activeGameUndo: baseState.activeGameUndo.map((entry) => normalizeActiveGameStateData(entry)).filter(Boolean),
  };
}
