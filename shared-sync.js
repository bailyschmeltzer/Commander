// Cloud synchronization system for state management
// Handles authentication, cloud sync, conflict resolution, and retry logic

import * as Constants from './shared-constants.js';
import * as Storage from './shared-storage.js';
import * as DOM from './shared-dom.js';

// Sync state variables
export let syncQueueTimer = null;
export let syncRetryTimer = null;
export let syncInFlight = false;
export let syncBootstrapInFlight = false;
export let syncRetryCount = 0;
export let syncPendingChanges = false;
export let syncLastSuccessAt = null;
export let syncConnectionState = 'local'; // 'local', 'configured', 'connecting', 'connected'
export let syncLastErrorMessage = '';
export let syncCloudRevision = 0;
export let syncCloudUpdatedAt = '';
export let syncCloudUpdatedBy = '';
export let syncHasLoadedCloudState = false;
export let syncLocalContentVerified = false;
export let syncQueuedGamesOnly = null;
export let syncAuthenticatedUserId = '';
export let syncAuthenticatedDisplayName = '';
export let syncAuthenticatedRole = '';
export let syncDebugLogs = [];
export let syncConflictInfo = null;
export let syncMetadataCheckInFlight = false;
export let syncLastFreshnessCheckAt = 0;
export let syncStateMutationVersion = 0;
export let syncDecksMutationVersion = 0;

/**
 * Get sync credentials from storage and inputs
 * @returns {Object} - { user, token }
 */
export function getSyncCredentials() {
  const storedUser = String(Storage.read(Constants.SYNC_USER_STORAGE_KEY) || '').trim();
  const storedToken = String(Storage.read(Constants.SYNC_TOKEN_STORAGE_KEY) || '').trim();
  const syncUserInput = DOM.syncUserInput;
  const syncTokenInput = DOM.syncTokenInput;
  
  return {
    user: String(syncAuthenticatedDisplayName || syncUserInput?.value || storedUser || '').trim(),
    token: String(syncTokenInput?.value || storedToken || '').trim(),
  };
}

/**
 * Check if sync credentials are available
 * @returns {boolean}
 */
export function hasSyncCredentials() {
  const credentials = getSyncCredentials();
  return Boolean(getCurrentSyncUserId() || (credentials.user && credentials.token));
}

/**
 * Persist sync credentials to storage
 * @param {string} user - Username
 * @param {string} token - Authentication token
 */
export function persistSyncCredentials(user, token) {
  const normalizedUser = String(user || '').trim();
  const normalizedToken = String(token || '').trim();

  if (!normalizedUser || !normalizedToken) {
    return;
  }

  Storage.write(Constants.SYNC_USER_STORAGE_KEY, normalizedUser);
  Storage.write(Constants.SYNC_TOKEN_STORAGE_KEY, normalizedToken);
  Storage.write(Constants.SYNC_CREDENTIAL_SET_AT_STORAGE_KEY, new Date().toISOString());
}

/**
 * Clear persisted sync credentials
 */
export function clearPersistedSyncCredentials() {
  Storage.delete(Constants.SYNC_USER_STORAGE_KEY);
  Storage.delete(Constants.SYNC_TOKEN_STORAGE_KEY);
  Storage.delete(Constants.SYNC_CREDENTIAL_SET_AT_STORAGE_KEY);
}

/**
 * Update sync metadata (revision, updatedAt, updatedBy)
 * @param {Object} options - { revision, updatedAt, updatedBy }
 */
export function updateSyncMetadata({ revision = 0, updatedAt = '', updatedBy = '' } = {}) {
  syncCloudRevision = Number.isFinite(Number(revision)) ? Number(revision) : 0;
  syncCloudUpdatedAt = String(updatedAt || '').trim();
  syncCloudUpdatedBy = String(updatedBy || '').trim();

  if (syncCloudRevision > 0) {
    Storage.write(Constants.SYNC_REVISION_STORAGE_KEY, JSON.stringify({
      revision: syncCloudRevision,
      recordedAt: Date.now(),
    }));
  } else {
    Storage.delete(Constants.SYNC_REVISION_STORAGE_KEY);
  }
}

/**
 * Read persisted sync revision entry
 * @internal
 * @returns {Object|null} - { revision, recordedAt }
 */
export function readPersistedSyncRevisionEntry() {
  const rawValue = String(Storage.read(Constants.SYNC_REVISION_STORAGE_KEY) || '').trim();
  if (!rawValue) {
    return null;
  }

  const plainNumber = Number.parseInt(rawValue, 10);
  if (Number.isFinite(plainNumber) && String(plainNumber) === rawValue) {
    return { revision: plainNumber, recordedAt: 0 };
  }

  try {
    const parsed = JSON.parse(rawValue);
    const revision = Number.parseInt(String(parsed?.revision ?? ''), 10);
    const recordedAt = Number(parsed?.recordedAt);
    if (Number.isFinite(revision) && revision > 0) {
      return { revision, recordedAt: Number.isFinite(recordedAt) ? recordedAt : 0 };
    }
  } catch (error) {
    // Fall through
  }
  return null;
}

/**
 * Restore persisted sync revision
 * @internal
 */
export function restorePersistedSyncRevision() {
  const entry = readPersistedSyncRevisionEntry();
  if (entry && entry.revision > syncCloudRevision) {
    syncCloudRevision = entry.revision;
  }
}

/**
 * Check if stale-read guard is still active
 * @internal
 * @returns {boolean}
 */
export function isStaleReadGuardActive() {
  const entry = readPersistedSyncRevisionEntry();
  if (!entry || entry.revision <= 0) {
    return false;
  }
  return Date.now() - entry.recordedAt < 5 * 60 * 1000;
}

/**
 * Update authenticated user information
 * @param {Object} auth - { userId, displayName, role }
 */
export function updateSyncAuthenticatedUser(auth = null) {
  const previousUserId = String(syncAuthenticatedUserId || '').trim().toLowerCase();
  const nextUserId = String(auth?.userId || '').trim().toLowerCase();

  syncAuthenticatedUserId = String(auth?.userId || '').trim().toLowerCase();
  syncAuthenticatedDisplayName = String(auth?.displayName || '').trim();
  syncAuthenticatedRole = String(auth?.role || '').trim().toLowerCase();

  if (previousUserId !== nextUserId) {
    window.CommanderDeckLibrary?.resetFilterForUserChange?.({ clearSelection: true });
    window.CommanderHistory?.resetPlayerFilterForUserChange?.();
  }

  document.dispatchEvent(new CustomEvent('commander:auth-changed'));
}

/**
 * Clear sync authenticated user
 */
export function clearSyncAuthenticatedUser() {
  updateSyncAuthenticatedUser(null);
  window.CommanderAdminLogs?.resetForUserChange?.();
  window.CommanderDeckLibrary?.resetFilterForUserChange?.();
  window.CommanderHistory?.resetPlayerFilterForUserChange?.();
}

/**
 * Get current sync user ID
 * @returns {string}
 */
export function getCurrentSyncUserId() {
  return String(syncAuthenticatedUserId || '').trim().toLowerCase();
}

/**
 * Get current sync display name
 * @returns {string}
 */
export function getCurrentSyncDisplayName() {
  const syncUserInput = DOM.syncUserInput;
  return String(syncAuthenticatedDisplayName || syncUserInput?.value || '').trim();
}

/**
 * Check if current sync user is admin
 * @returns {boolean}
 */
export function isCurrentSyncUserAdmin() {
  if (syncAuthenticatedRole === 'admin') {
    return true;
  }

  const candidates = [
    syncAuthenticatedUserId,
    syncAuthenticatedDisplayName,
  ];

  return candidates.some((value) => normalizeSyncUserKey(value) === Constants.BUILTIN_ADMIN_USER_KEY);
}

/**
 * Normalize sync user key (for comparison)
 * @internal
 * @param {string} value
 * @returns {string}
 */
function normalizeSyncUserKey(value) {
  return String(value || '').trim().toLowerCase();
}

/**
 * Clear sync conflict
 */
export function clearSyncConflict() {
  syncConflictInfo = null;
}

/**
 * Check if cloud has newer revision
 * @internal
 * @param {Object} metadata
 * @returns {boolean}
 */
export function hasNewerCloudRevision(metadata) {
  const revision = Number(metadata?.revision);
  return Number.isFinite(revision) && revision > syncCloudRevision;
}

/**
 * Check if cloud state is desynced from local
 * @internal
 * @param {Object} metadata
 * @returns {boolean}
 */
export function isCloudStateDesynced(metadata) {
  if (!metadata) {
    return false;
  }

  const revision = Number(metadata.revision);
  if (Number.isFinite(revision) && revision !== syncCloudRevision) {
    return true;
  }

  const updatedAtMs = Date.parse(String(metadata.updatedAt || ''));
  const entry = readPersistedSyncRevisionEntry();
  return Number.isFinite(updatedAtMs)
    && Boolean(entry?.recordedAt)
    && updatedAtMs > entry.recordedAt + 60000;
}

/**
 * Describe sync conflict
 * @internal
 * @param {Object} conflict
 * @returns {string}
 */
export function describeSyncConflict(conflict = syncConflictInfo) {
  if (!conflict) {
    return 'Cloud state changed on another device.';
  }

  const byText = conflict.updatedBy ? ` by ${conflict.updatedBy}` : '';
  const atText = conflict.updatedAt ? ` at ${formatSyncTimestamp(conflict.updatedAt)}` : '';
  return `Cloud state changed on another device${byText}${atText}.`;
}

/**
 * Format sync timestamp for display
 * @internal
 * @param {string|Date} value
 * @returns {string}
 */
export function formatSyncTimestamp(value) {
  if (!value) {
    return '';
  }

  const date = value instanceof Date ? value : new Date(value);
  if (Number.isNaN(date.getTime())) {
    return '';
  }

  return date.toLocaleTimeString([], {
    hour: 'numeric',
    minute: '2-digit',
  });
}

/**
 * Clear sync retry timer
 * @internal
 */
export function clearSyncRetryTimer() {
  if (syncRetryTimer) {
    clearTimeout(syncRetryTimer);
    syncRetryTimer = null;
  }
}

/**
 * Set sync pending changes flag
 * @internal
 * @param {boolean} isPending
 */
export function setSyncPendingChanges(isPending) {
  syncPendingChanges = Boolean(isPending);
  
  if (syncPendingChanges) {
    Storage.write(Constants.SYNC_PENDING_CHANGES_STORAGE_KEY, '1');
  } else {
    Storage.delete(Constants.SYNC_PENDING_CHANGES_STORAGE_KEY);
  }
}

/**
 * Set sync bootstrap in-flight status
 * @internal
 * @param {boolean} isInFlight
 */
export function setSyncBootstrapInFlight(isInFlight) {
  syncBootstrapInFlight = Boolean(isInFlight);
}

/**
 * Set sync status message in UI
 * @internal
 * @param {string} message
 * @param {string} tone - 'neutral', 'success', 'error', 'muted'
 */
export function setSyncStatus(message, tone = 'neutral') {
  const syncStatus = DOM.syncStatus;
  
  if (!syncStatus) {
    return;
  }

  syncStatus.textContent = message;
  syncStatus.classList.remove('status-neutral', 'status-success', 'status-error', 'status-muted');
  syncStatus.classList.add(`status-${tone}`);
}

/**
 * Set sync panel visibility
 * @internal
 * @param {boolean} isVisible
 */
export function setSyncPanelVisible(isVisible) {
  const syncPanel = DOM.syncPanel;
  
  if (!syncPanel) {
    return;
  }

  syncPanel.hidden = !isVisible;
}

/**
 * Set sync UI collapsed state
 * @internal
 * @param {boolean} isCollapsed
 */
export function setSyncUiCollapsed(isCollapsed) {
  setSyncPanelVisible(!isCollapsed);
}

/**
 * Update sync control button states
 * @internal
 */
export function updateSyncControls() {
  const syncUserInput = DOM.syncUserInput;
  const syncTokenInput = DOM.syncTokenInput;
  const syncConnectButton = DOM.syncConnectButton;
  const syncDisconnectButton = DOM.syncDisconnectButton;
  const syncNowButton = DOM.syncNowButton;

  if (!syncUserInput || !syncTokenInput) {
    return;
  }

  const hasCredentials = hasSyncCredentials();
  const canAttemptConnect = Boolean(syncUserInput.value.trim() && syncTokenInput.value.trim());
  const isBusy = syncInFlight || syncConnectionState === 'connecting';
  
  if (syncConnectButton) {
    syncConnectButton.disabled = isBusy || !canAttemptConnect;
  }
  if (syncDisconnectButton) {
    syncDisconnectButton.disabled = !hasCredentials || isBusy;
  }
  if (syncNowButton) {
    syncNowButton.disabled = !hasCredentials || isBusy;
  }
}

/**
 * Make a cloud request with authentication
 * @internal
 * @param {string} path - API endpoint path
 * @param {Object} options - fetch options (method, headers, body, timeoutMs, signal)
 * @returns {Promise<Object>} - Parsed JSON response
 * @throws {Error} - Request error with status code
 */
export async function cloudRequest(path, options = {}) {
  const headers = new Headers(options.headers || {});
  const credentials = getSyncCredentials();
  const timeoutMs = Number.isFinite(Number(options.timeoutMs)) ? Number(options.timeoutMs) : 0;
  const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const signal = options.signal || controller?.signal;
  const timeoutId = timeoutMs > 0 && controller
    ? window.setTimeout(() => {
      controller.abort();
    }, timeoutMs)
    : null;

  if (!headers.has('X-User-Name') && credentials.user) {
    headers.set('X-User-Name', credentials.user);
  }

  if (!headers.has('X-Pod-Token') && credentials.token) {
    headers.set('X-Pod-Token', credentials.token);
  }

  if (!headers.has('Content-Type') && options.method !== 'GET') {
    headers.set('Content-Type', 'application/json');
  }

  try {
    const response = await fetch(path, {
      ...options,
      headers,
      cache: 'no-store',
      credentials: 'same-origin',
      signal,
    });

    if (!response.ok) {
      let message = `Request failed (${response.status})`;
      let errorBody = null;
      try {
        errorBody = await response.json();
        if (errorBody && errorBody.error) {
          message = errorBody.error;
        }
      } catch (error) {
        // Keep default message
      }

      const requestError = new Error(message);
      requestError.status = response.status;
      requestError.body = errorBody;
      throw requestError;
    }

    return response.json();
  } catch (error) {
    if (error?.name === 'AbortError') {
      const timeoutError = new Error(`Request timed out after ${timeoutMs}ms.`);
      timeoutError.status = 504;
      throw timeoutError;
    }

    throw error;
  } finally {
    if (timeoutId) {
      window.clearTimeout(timeoutId);
    }
  }
}

/**
 * Queue a cloud sync operation
 * @internal
 * @param {number} delayMs - Delay before sync
 * @param {Object} options - { gamesOnly }
 */
export function queueCloudSync(delayMs = 2000, options = {}) {
  if (syncQueueTimer) {
    clearTimeout(syncQueueTimer);
  }

  if (options.gamesOnly) {
    syncQueuedGamesOnly = true;
  }

  syncQueueTimer = window.setTimeout(() => {
    syncQueueTimer = null;
    // Sync function will be called by app.js via event dispatch
    document.dispatchEvent(new CustomEvent('commander:queue-sync'));
  }, delayMs);
}

/**
 * Schedule sync retry with exponential backoff
 * @internal
 * @param {string} errorMessage - Error message to display
 */
export function scheduleSyncRetry(errorMessage = '') {
  clearSyncRetryTimer();
  syncLastErrorMessage = errorMessage || '';
  
  if (syncRetryCount < 10) {
    syncRetryCount += 1;
    const delayMs = Math.min(5000 * Math.pow(1.5, syncRetryCount - 1), 60000);
    
    syncRetryTimer = window.setTimeout(() => {
      queueCloudSync(0);
    }, delayMs);
  }
}

/**
 * Should auto-pull cloud state
 * @internal
 * @returns {boolean}
 */
export function shouldAutoPullCloudState() {
  return !syncConflictInfo && (!syncPendingChanges || !syncHasLoadedCloudState);
}
