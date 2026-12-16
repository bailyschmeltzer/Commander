// Shared prompt modal (alert/confirm/input) and card image modal.
// Classic script loaded before app.js.
const liveModalPrompt = document.getElementById('live-modal-prompt');
const liveModalTitle = document.getElementById('live-modal-title');
const liveModalCopy = document.getElementById('live-modal-copy');
const liveModalField = document.getElementById('live-modal-field');
const liveModalInput = document.getElementById('live-modal-input');
const liveModalTextarea = document.getElementById('live-modal-textarea');
const liveModalError = document.getElementById('live-modal-error');
const liveModalCancelButton = document.getElementById('live-modal-cancel');
const liveModalConfirmButton = document.getElementById('live-modal-confirm');
const cardImageModal = document.getElementById('card-image-modal');
const cardImageModalImg = document.getElementById('card-image-modal-img');
const cardImageModalCloseButton = document.querySelector('#card-image-modal .card-image-modal-close');
const cardImageModalOverlay = document.querySelector('#card-image-modal .card-image-modal-overlay');
let liveModalResolver = null;
let liveModalConfig = null;

function getActiveLiveModalControl() {
  if (!liveModalField || liveModalField.hidden) {
    return null;
  }
  return liveModalConfig?.multiline ? liveModalTextarea : liveModalInput;
}

function resetLiveModalState() {
  if (liveModalField) {
    liveModalField.hidden = true;
  }
  if (liveModalInput) {
    liveModalInput.hidden = true;
    liveModalInput.value = '';
    liveModalInput.placeholder = '';
    liveModalInput.type = 'text';
    liveModalInput.inputMode = '';
  }
  if (liveModalTextarea) {
    liveModalTextarea.hidden = true;
    liveModalTextarea.value = '';
    liveModalTextarea.placeholder = '';
  }
  if (liveModalError) {
    liveModalError.hidden = true;
    liveModalError.textContent = '';
  }
  if (liveModalCancelButton) {
    liveModalCancelButton.hidden = false;
    liveModalCancelButton.textContent = 'Cancel';
  }
  if (liveModalConfirmButton) {
    liveModalConfirmButton.textContent = 'Confirm';
  }
  liveModalConfig = null;
}

function hideLiveModal(result = null) {
  if (liveModalPrompt) {
    liveModalPrompt.hidden = true;
  }

  const resolver = liveModalResolver;
  liveModalResolver = null;
  resetLiveModalState();

  if (resolver) {
    resolver(result);
  }
}

function openCardImageModal(src, alt = 'Card image') {
  const imageSrc = String(src || '').trim();
  if (!cardImageModal || !cardImageModalImg || !imageSrc) {
    return;
  }

  cardImageModalImg.src = imageSrc;
  cardImageModalImg.alt = String(alt || 'Card image').trim() || 'Card image';
  cardImageModal.hidden = false;
}

function closeCardImageModal() {
  if (!cardImageModal || !cardImageModalImg) {
    return;
  }

  cardImageModal.hidden = true;
  cardImageModalImg.removeAttribute('src');
  cardImageModalImg.alt = 'Card image';
}

function setLiveModalError(message = '') {
  if (!liveModalError) {
    return;
  }
  liveModalError.textContent = message;
  liveModalError.hidden = !message;
}

function showLiveModal({
  title,
  description = '',
  confirmLabel = 'Confirm',
  cancelLabel = 'Cancel',
  showCancel = true,
  showInput = false,
  defaultValue = '',
  placeholder = '',
  inputType = 'text',
  inputMode = '',
  multiline = false,
  validate = null,
}) {
  if (!liveModalPrompt || !liveModalTitle || !liveModalCopy || !liveModalConfirmButton || !liveModalCancelButton) {
    return Promise.resolve(null);
  }

  resetLiveModalState();
  liveModalConfig = { validate, multiline };
  liveModalTitle.textContent = title;
  liveModalCopy.textContent = description;
  liveModalConfirmButton.textContent = confirmLabel;
  liveModalCancelButton.textContent = cancelLabel;
  liveModalCancelButton.hidden = !showCancel;

  const activeControl = showInput ? (multiline ? liveModalTextarea : liveModalInput) : null;
  if (activeControl) {
    if (liveModalField) {
      liveModalField.hidden = false;
    }
    activeControl.hidden = false;
    activeControl.value = defaultValue;
    activeControl.placeholder = placeholder;
    if (!multiline) {
      activeControl.type = inputType;
      activeControl.inputMode = inputMode;
    }
  }

  liveModalPrompt.hidden = false;
  setLiveModalError('');

  requestAnimationFrame(() => {
    const control = getActiveLiveModalControl();
    if (control) {
      control.focus();
      if (typeof control.select === 'function') {
        control.select();
      }
      return;
    }

    liveModalConfirmButton.focus();
  });

  return new Promise((resolve) => {
    liveModalResolver = resolve;
  });
}

async function promptLiveAlert(message, title = 'Notice', auditReason = '') {
  if (title !== 'Notice' && title !== 'Game saved') {
    const reasons = {
      'Unable to start game': 'live-validation',
      'Unable to add custom record': 'record-validation',
      'Unable to swap life': 'live-swap-players',
      'Unable to set up rematch': 'live-rematch-players',
      'Unable to restore game': 'live-restore-players',
      'Token card': 'card-token-section',
      'Duplicate card': 'card-duplicate',
      'Commander legality': 'card-commander-legality',
      'Incompatible pairing': 'card-commander-pairing',
    };
    const reason = auditReason || reasons[title] || '';
    window.CommanderAudit?.failure('validation', reason ? { reason } : undefined);
  }
  await showLiveModal({
    title,
    description: message,
    confirmLabel: 'OK',
    showInput: false,
    showCancel: false,
  });
}

async function promptLiveConfirm(message, {
  title = 'Confirm action',
  confirmLabel = 'Confirm',
  cancelLabel = 'Cancel',
} = {}) {
  const result = await showLiveModal({
    title,
    description: message,
    confirmLabel,
    cancelLabel,
    showInput: false,
    showCancel: true,
  });
  return result === true;
}

if (liveModalCancelButton) {
  liveModalCancelButton.addEventListener('click', () => {
    hideLiveModal(null);
  });
}

if (liveModalConfirmButton) {
  liveModalConfirmButton.addEventListener('click', () => {
    if (!liveModalConfig) {
      hideLiveModal(true);
      return;
    }

    const activeControl = getActiveLiveModalControl();
    if (!activeControl) {
      hideLiveModal(true);
      return;
    }

    const rawValue = activeControl.value;
    const validationResult = typeof liveModalConfig.validate === 'function'
      ? liveModalConfig.validate(rawValue)
      : { value: rawValue };

    if (validationResult && validationResult.error) {
      setLiveModalError(validationResult.error);
      activeControl.focus();
      return;
    }

    hideLiveModal(validationResult && Object.prototype.hasOwnProperty.call(validationResult, 'value') ? validationResult.value : rawValue);
  });
}

if (liveModalInput) {
  liveModalInput.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') {
      event.preventDefault();
      liveModalConfirmButton?.click();
    }
  });
}

if (cardImageModalCloseButton) {
  cardImageModalCloseButton.addEventListener('click', () => {
    closeCardImageModal();
  });
}

if (cardImageModalOverlay) {
  cardImageModalOverlay.addEventListener('click', () => {
    closeCardImageModal();
  });
}

document.addEventListener('keydown', (event) => {
  if (event.key === 'Escape' && cardImageModal && !cardImageModal.hidden) {
    closeCardImageModal();
  }
});
