// Identity renaming operations across app state
// Functions to rename players and commanders throughout the application state

import { isPlayerIdentityField, isCommanderIdentityField, isPlayerIdentityListParent, normalizeIdentityLabel } from './shared-strings.js';

export function renameIdentityValue(value, sourceKey, replacementValue) {
  const { getIdentityKey } = require('./shared-strings.js');
  const rawValue = String(value || '').trim();
  if (!rawValue) {
    return '';
  }

  return getIdentityKey(rawValue) === sourceKey ? replacementValue : rawValue;
}

export function renameIdentityList(value, sourceKey, replacementValue) {
  const values = Array.isArray(value) ? value : String(value || '').split(',');
  return values
    .map((entry) => renameIdentityValue(entry, sourceKey, replacementValue))
    .filter(Boolean);
}

export function renameIdentityValues(value, { sourceKey, replacementValue, type }, parentKey = '') {
  if (Array.isArray(value)) {
    if (type === 'player' && isPlayerIdentityListParent(parentKey)) {
      return renameIdentityList(value, sourceKey, replacementValue);
    }

    return value.map((entry) => renameIdentityValues(entry, { sourceKey, replacementValue, type }, parentKey));
  }

  if (!value || typeof value !== 'object') {
    return value;
  }

  const renamedValue = {};
  Object.entries(value).forEach(([key, nestedValue]) => {
    if (type === 'player' && isPlayerIdentityField(key)) {
      renamedValue[key] = renameIdentityValue(nestedValue, sourceKey, replacementValue);
      return;
    }

    if (type === 'commander' && isCommanderIdentityField(key)) {
      renamedValue[key] = renameIdentityValue(nestedValue, sourceKey, replacementValue);
      return;
    }

    renamedValue[key] = renameIdentityValues(nestedValue, { sourceKey, replacementValue, type }, key);
  });

  return renamedValue;
}

export function mergeDeckListsByCommander(deckLists, normalizeDeckListEntry) {
  const { getIdentityKey } = require('./shared-strings.js');
  const mergedDeckLists = new Map();

  (Array.isArray(deckLists) ? deckLists : [])
    .map(normalizeDeckListEntry)
    .filter(Boolean)
    .forEach((entry) => {
      const commanderKey = getIdentityKey(entry.commander);
      if (!commanderKey) {
        return;
      }

      if (!mergedDeckLists.has(commanderKey)) {
        mergedDeckLists.set(commanderKey, entry);
        return;
      }

      const existingEntry = mergedDeckLists.get(commanderKey);
      mergedDeckLists.set(commanderKey, {
        ...existingEntry,
        commander: existingEntry.commander || entry.commander,
        owner: existingEntry.owner || entry.owner,
        url: existingEntry.url || entry.url,
      });
    });

  return Array.from(mergedDeckLists.values());
}

export function renameCommanderPowerLevels(powerLevels, sourceKey, replacementValue) {
  const { getIdentityKey } = require('./shared-strings.js');
  const renamedPowerLevels = {};
  const replacementKey = getIdentityKey(replacementValue);
  let sourceValue = null;
  let replacementExistingValue = null;

  Object.entries(powerLevels && typeof powerLevels === 'object' ? powerLevels : {}).forEach(([commander, value]) => {
    if (typeof value !== 'number' || Number.isNaN(value)) {
      return;
    }

    const commanderKey = getIdentityKey(commander);
    if (!commanderKey) {
      return;
    }

    if (commanderKey === sourceKey) {
      sourceValue = value;
      return;
    }

    if (commanderKey === replacementKey) {
      replacementExistingValue = value;
      return;
    }

    renamedPowerLevels[normalizeIdentityLabel(commander)] = value;
  });

  if (replacementExistingValue !== null || sourceValue !== null) {
    renamedPowerLevels[replacementValue] = replacementExistingValue !== null ? replacementExistingValue : sourceValue;
  }

  return renamedPowerLevels;
}

export function renameAppStateIdentity(state, { type, sourceKey, replacementValue }, normalizeDeckListEntry) {
  const renamedDeckLists = renameIdentityValues(Array.isArray(state?.deckLists) ? state.deckLists : [], {
    sourceKey,
    replacementValue,
    type,
  }, 'deckLists');

  return {
    games: renameIdentityValues(Array.isArray(state?.games) ? state.games : [], {
      sourceKey,
      replacementValue,
      type,
    }, 'games'),
    powerLevels: type === 'commander'
      ? renameCommanderPowerLevels(state?.powerLevels, sourceKey, replacementValue)
      : { ...(state?.powerLevels && typeof state.powerLevels === 'object' ? state.powerLevels : {}) },
    deckLists: type === 'commander' ? mergeDeckListsByCommander(renamedDeckLists, normalizeDeckListEntry) : renamedDeckLists,
    records: renameIdentityValues(Array.isArray(state?.records) ? state.records : [], {
      sourceKey,
      replacementValue,
      type,
    }, 'records'),
    draftResults: renameIdentityValues(Array.isArray(state?.draftResults) ? state.draftResults : [], {
      sourceKey,
      replacementValue,
      type,
    }, 'draftResults'),
  };
}

export function renameActiveGameStateIdentity(state, { type, sourceKey, replacementValue }, normalizeActiveGameStateData) {
  if (!state || typeof state !== 'object') {
    return null;
  }

  return normalizeActiveGameStateData({
    ...state,
    players: (Array.isArray(state.players) ? state.players : []).map((player) => ({
      ...player,
      name: type === 'player' ? renameIdentityValue(player?.name, sourceKey, replacementValue) : player?.name,
      commander: type === 'commander' ? renameIdentityValue(player?.commander, sourceKey, replacementValue) : player?.commander,
      killedPlayers: type === 'player' ? renameIdentityList(player?.killedPlayers || [], sourceKey, replacementValue) : player?.killedPlayers || [],
    })),
  });
}
