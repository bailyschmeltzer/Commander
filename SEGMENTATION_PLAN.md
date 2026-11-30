# Commander Tracker - Code Segmentation Plan

## Phase 1: Extract Shared Utilities (Priority: HIGH)

### Module: shared-constants.js (placed in root, then moved to shared/)
Contains all application-wide constants:
- Storage keys (STORAGE_KEY, DECK_LIST_STORAGE_KEY, etc.)
- API endpoints (CLOUD_SYNC_ENDPOINT, COMMANDER_BUILDER_ENDPOINT, etc.)
- Timing constants (ACTIVE_GAME_PERSIST_DEBOUNCE_MS, etc.)
- Record definitions (DEFAULT_RECORD_DEFINITIONS)
- Identity key sets (PLAYER_IDENTITY_KEYS, COMMANDER_IDENTITY_KEYS, etc.)
- Color options (COMMANDER_BUILDER_COLOR_OPTIONS)

### Module: shared-storage.js
Contains localStorage operations:
- readLocalStorageValue()
- writeLocalStorageValue()
- removeLocalStorageValue()
- loadSyncPendingChangesState()
- setSyncPendingChanges()
- getStorageWarningMessage()

### Module: shared-dom.js
Cached DOM references:
- playerDatalist
- commanderDatalist
- Modal elements (liveModalPrompt, liveModalTitle, etc.)
- Sync UI elements (syncUserInput, syncTokenInput, etc.)
- Page switch elements

### Module: shared-strings.js
String utilities and identity normalization:
- normalizeIdentityLabel()
- getIdentityKey()
- normalizeSyncUserKey()
- getIdentityDisplayScore()
- getStringEditDistance()
- getStringSimilarity()
- recordIdentityVariant()
- buildCanonicalIdentityMap()
- buildCanonicalIdentityMapFromValues()
- canonicalizeIdentityValue()
- normalizeIdentityList()

### Module: shared-cards.js
Card and deck data utilities:
- getDeckCardPrimaryType()
- normalizeDeckCardFace()
- normalizeDeckCardEntry()
- mergeDeckBuilderTokenCards()
- normalizeDeckPowerLevel()
- normalizeDeckRecord()
- normalizeDraftResultEntry()

### Module: shared-modal.js
Modal dialog system:
- promptLiveConfirm()
- promptLiveInput()
- promptLiveTextarea()
- Other modal utilities

### Module: shared-sync.js
Cloud sync state management:
- Sync state variables
- hasLoadedCloudState()
- getCloudStateLoadStatus()
- Cloud sync functions

## Phase 2: Extract Page-Specific Code
- livegame.js → livegame-page.js
- deckbuilder.js → deckbuilder-page.js
- records.js → records-page.js
- etc.

## Migration Steps:

1. Create shared/ directory structure (may need manual creation)
2. Create shared-constants.js in root
3. Create shared-storage.js in root
4. Create shared-dom.js in root
5. Create shared-strings.js in root
6. Create shared-cards.js in root
7. Update app.js to import from these files
8. Update each page .js file to import needed utilities
9. Move files to shared/ folder once structure allows
10. Update all import paths in index.html and page .html files

## Notes:

- Storage error message is a global - will need to handle as exported function
- DOM elements need lazy initialization since not all pages use all elements
- Modal system is heavily used across pages - critical to extract properly
- Sync functions are complex and interdependent - extract carefully
