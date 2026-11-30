// Cached DOM references for elements used across multiple pages

// Initialize all cached references at module load time
// These are references to elements that exist in commander.html

export const playerDatalist = document.getElementById('player-list');
export const commanderDatalist = document.getElementById('commander-list');

// Live modal elements
export const liveModalPrompt = document.getElementById('live-modal-prompt');
export const liveModalTitle = document.getElementById('live-modal-title');
export const liveModalCopy = document.getElementById('live-modal-copy');
export const liveModalField = document.getElementById('live-modal-field');
export const liveModalInput = document.getElementById('live-modal-input');
export const liveModalTextarea = document.getElementById('live-modal-textarea');
export const liveModalError = document.getElementById('live-modal-error');
export const liveModalCancelButton = document.getElementById('live-modal-cancel');
export const liveModalConfirmButton = document.getElementById('live-modal-confirm');

// Card image modal elements
export const cardImageModal = document.getElementById('card-image-modal');
export const cardImageModalImg = document.getElementById('card-image-modal-img');
export const cardImageModalCloseButton = document.querySelector('#card-image-modal .card-image-modal-close');
export const cardImageModalOverlay = document.querySelector('#card-image-modal .card-image-modal-overlay');

// Sync UI elements
export const syncUserInput = document.getElementById('sync-user');
export const syncTokenInput = document.getElementById('sync-token');
export const syncConnectButton = document.getElementById('sync-connect');
export const syncDisconnectButton = document.getElementById('sync-disconnect');
export const syncNowButton = document.getElementById('sync-now');
export const syncStatus = document.getElementById('sync-status');
export const syncPanel = document.querySelector('.sync-panel');

// Page switch elements
export const pageSwitch = document.querySelector('.page-switch');
export const pageSwitchToggleButton = document.querySelector('.page-switch-toggle');
export const pageSwitchPanel = document.querySelector('.page-switch-panel');

// Initialize syncStatus accessibility attributes
if (syncStatus) {
  syncStatus.setAttribute('role', 'status');
  syncStatus.setAttribute('aria-live', 'polite');
}

// Getter functions for lazy access with fallback
export function getPlayerDatalist() {
  return playerDatalist || document.getElementById('player-list');
}

export function getCommanderDatalist() {
  return commanderDatalist || document.getElementById('commander-list');
}

export function getLiveModal() {
  return {
    prompt: liveModalPrompt || document.getElementById('live-modal-prompt'),
    title: liveModalTitle || document.getElementById('live-modal-title'),
    copy: liveModalCopy || document.getElementById('live-modal-copy'),
    field: liveModalField || document.getElementById('live-modal-field'),
    input: liveModalInput || document.getElementById('live-modal-input'),
    textarea: liveModalTextarea || document.getElementById('live-modal-textarea'),
    error: liveModalError || document.getElementById('live-modal-error'),
    cancelButton: liveModalCancelButton || document.getElementById('live-modal-cancel'),
    confirmButton: liveModalConfirmButton || document.getElementById('live-modal-confirm'),
  };
}

export function getCardImageModal() {
  return {
    modal: cardImageModal || document.getElementById('card-image-modal'),
    img: cardImageModalImg || document.getElementById('card-image-modal-img'),
    closeButton: cardImageModalCloseButton || document.querySelector('#card-image-modal .card-image-modal-close'),
    overlay: cardImageModalOverlay || document.querySelector('#card-image-modal .card-image-modal-overlay'),
  };
}

export function getSyncPanel() {
  return {
    userInput: syncUserInput || document.getElementById('sync-user'),
    tokenInput: syncTokenInput || document.getElementById('sync-token'),
    connectButton: syncConnectButton || document.getElementById('sync-connect'),
    disconnectButton: syncDisconnectButton || document.getElementById('sync-disconnect'),
    nowButton: syncNowButton || document.getElementById('sync-now'),
    status: syncStatus || document.getElementById('sync-status'),
    panel: syncPanel || document.querySelector('.sync-panel'),
  };
}

export function getPageSwitcher() {
  return {
    switch: pageSwitch || document.querySelector('.page-switch'),
    toggleButton: pageSwitchToggleButton || document.querySelector('.page-switch-toggle'),
    panel: pageSwitchPanel || document.querySelector('.page-switch-panel'),
  };
}
