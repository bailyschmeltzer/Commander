// Storage utilities for safe local storage operations across the app

import { SYNC_PENDING_CHANGES_STORAGE_KEY } from './shared-constants.js';

let storageErrorMessage = '';

export function readLocalStorageValue(key) {
  storageErrorMessage = '';

  try {
    if (typeof globalThis === 'undefined' || !globalThis.localStorage) {
      return null;
    }

    const value = globalThis.localStorage.getItem(key);
    return value === null ? null : value;
  } catch (error) {
    storageErrorMessage = `Storage is unavailable: ${error.message}`;
    return null;
  }
}

export function writeLocalStorageValue(key, value) {
  storageErrorMessage = '';

  try {
    if (typeof globalThis === 'undefined' || !globalThis.localStorage) {
      throw new Error('localStorage is unavailable');
    }

    globalThis.localStorage.setItem(key, String(value));
    return true;
  } catch (error) {
    storageErrorMessage = `Couldn't save to storage: ${error.message}`;
    return false;
  }
}

export function removeLocalStorageValue(key) {
  storageErrorMessage = '';

  try {
    if (typeof globalThis === 'undefined' || !globalThis.localStorage) {
      return true;
    }

    globalThis.localStorage.removeItem(key);
    return true;
  } catch (error) {
    storageErrorMessage = `Couldn't clear storage: ${error.message}`;
    return false;
  }
}

export function loadSyncPendingChangesState() {
  return readLocalStorageValue(SYNC_PENDING_CHANGES_STORAGE_KEY) === 'true';
}

export function setSyncPendingChanges(value) {
  if (Boolean(value)) {
    writeLocalStorageValue(SYNC_PENDING_CHANGES_STORAGE_KEY, 'true');
  } else {
    removeLocalStorageValue(SYNC_PENDING_CHANGES_STORAGE_KEY);
  }
}

export function getStorageWarningMessage() {
  return storageErrorMessage || '';
}
