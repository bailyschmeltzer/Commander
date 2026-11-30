// Modal dialog system for user prompts across the application
// Provides prompt interfaces for confirmations, text input, and text areas

import * as DOM from './shared-dom.js';

let liveModalResolver = null;
let liveModalConfig = null;

/**
 * Display and handle the live modal dialog
 * @param {string} content - HTML or text content to display
 * @param {Object} config - Configuration options
 * @returns {Promise<boolean>} - Promise resolving to true if confirmed, false if cancelled
 */
export async function showLiveModal(content, config = {}) {
  const modal = DOM.getLiveModal();
  
  if (!modal.prompt) {
    console.error('Live modal element not found');
    return false;
  }

  liveModalConfig = {
    type: 'prompt', // 'prompt', 'input', 'textarea'
    confirmLabel: 'Confirm',
    cancelLabel: 'Cancel',
    ...config,
  };

  // Set title if provided
  if (modal.title && liveModalConfig.title) {
    modal.title.textContent = liveModalConfig.title;
  }

  // Set copy/content
  if (modal.copy) {
    if (typeof content === 'string') {
      modal.copy.textContent = content;
    } else {
      modal.copy.innerHTML = content;
    }
  }

  // Set button labels
  if (modal.confirmButton) {
    modal.confirmButton.textContent = liveModalConfig.confirmLabel || 'Confirm';
  }
  if (modal.cancelButton) {
    modal.cancelButton.textContent = liveModalConfig.cancelLabel || 'Cancel';
  }

  // Show the appropriate input field
  if (modal.field) {
    if (liveModalConfig.type === 'input') {
      modal.field.style.display = 'block';
      if (modal.input) {
        modal.input.style.display = 'block';
        modal.input.focus();
      }
      if (modal.textarea) {
        modal.textarea.style.display = 'none';
      }
    } else if (liveModalConfig.type === 'textarea') {
      modal.field.style.display = 'block';
      if (modal.input) {
        modal.input.style.display = 'none';
      }
      if (modal.textarea) {
        modal.textarea.style.display = 'block';
        modal.textarea.focus();
      }
    } else {
      modal.field.style.display = 'none';
    }
  }

  // Clear any previous error
  if (modal.error) {
    modal.error.textContent = '';
    modal.error.style.display = 'none';
  }

  // Show modal
  if (modal.prompt) {
    modal.prompt.style.display = 'flex';
  }

  // Create promise that resolves when user interacts
  return new Promise((resolve) => {
    liveModalResolver = resolve;
  });
}

/**
 * Close the modal dialog
 */
export function closeLiveModal() {
  const modal = DOM.getLiveModal();
  
  if (modal.prompt) {
    modal.prompt.style.display = 'none';
  }

  if (modal.input) {
    modal.input.value = '';
  }

  if (modal.textarea) {
    modal.textarea.value = '';
  }

  liveModalResolver = null;
  liveModalConfig = null;
}

/**
 * Handle confirm button click
 * @internal
 */
export function handleLiveModalConfirm() {
  if (typeof liveModalResolver === 'function') {
    const modal = DOM.getLiveModal();
    let returnValue = true;

    if (liveModalConfig.type === 'input' && modal.input) {
      returnValue = modal.input.value;
    } else if (liveModalConfig.type === 'textarea' && modal.textarea) {
      returnValue = modal.textarea.value;
    }

    liveModalResolver(returnValue);
    closeLiveModal();
  }
}

/**
 * Handle cancel button click
 * @internal
 */
export function handleLiveModalCancel() {
  if (typeof liveModalResolver === 'function') {
    liveModalResolver(false);
    closeLiveModal();
  }
}

/**
 * Set error message in modal
 * @internal
 */
export function setLiveModalError(message) {
  const modal = DOM.getLiveModal();
  
  if (modal.error) {
    if (message) {
      modal.error.textContent = message;
      modal.error.style.display = 'block';
    } else {
      modal.error.textContent = '';
      modal.error.style.display = 'none';
    }
  }
}

/**
 * Prompt user for confirmation
 * @param {string} message - Message to display
 * @param {Object} options - Configuration options
 * @returns {Promise<boolean>} - Promise resolving to true if confirmed
 */
export async function promptLiveConfirm(message, options = {}) {
  const confirmed = await showLiveModal(message, {
    type: 'prompt',
    confirmLabel: options.confirmLabel || 'Confirm',
    cancelLabel: options.cancelLabel || 'Cancel',
    title: options.title || 'Confirm',
  });

  return confirmed === true;
}

/**
 * Prompt user for text input
 * @param {string} message - Message to display
 * @param {Object} options - Configuration options
 * @returns {Promise<string|false>} - Promise resolving to input value or false if cancelled
 */
export async function promptLiveInput(message, options = {}) {
  const modal = DOM.getLiveModal();
  
  if (modal.input) {
    modal.input.value = options.defaultValue || '';
  }

  const result = await showLiveModal(message, {
    type: 'input',
    confirmLabel: options.confirmLabel || 'OK',
    cancelLabel: options.cancelLabel || 'Cancel',
    title: options.title || 'Enter value',
  });

  return result || false;
}

/**
 * Prompt user for text area input
 * @param {string} message - Message to display
 * @param {Object} options - Configuration options
 * @returns {Promise<string|false>} - Promise resolving to textarea value or false if cancelled
 */
export async function promptLiveTextarea(message, options = {}) {
  const modal = DOM.getLiveModal();
  
  if (modal.textarea) {
    modal.textarea.value = options.defaultValue || '';
  }

  const result = await showLiveModal(message, {
    type: 'textarea',
    confirmLabel: options.confirmLabel || 'OK',
    cancelLabel: options.cancelLabel || 'Cancel',
    title: options.title || 'Enter text',
  });

  return result || false;
}

/**
 * Initialize modal event listeners
 * @internal - Called during app initialization
 */
export function initializeLiveModal() {
  const modal = DOM.getLiveModal();

  if (modal.confirmButton) {
    modal.confirmButton.addEventListener('click', handleLiveModalConfirm);
  }

  if (modal.cancelButton) {
    modal.cancelButton.addEventListener('click', handleLiveModalCancel);
  }

  // Allow Enter to confirm in input/textarea
  if (modal.input) {
    modal.input.addEventListener('keypress', (event) => {
      if (event.key === 'Enter' && !event.shiftKey) {
        event.preventDefault();
        handleLiveModalConfirm();
      }
    });
  }

  // Allow Escape to cancel
  document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape' && liveModalResolver) {
      event.preventDefault();
      handleLiveModalCancel();
    }
  });
}
