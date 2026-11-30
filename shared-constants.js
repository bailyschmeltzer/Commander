// Storage keys, API endpoints, and app-level timing constants.
export const STORAGE_KEY = 'commanderTrackerGames';
export const EXPECTED_POWER_STORAGE_KEY = 'commanderExpectedPowerLevels';
export const DECK_LIST_STORAGE_KEY = 'commanderDeckLists';
export const DECKS_STORAGE_KEY = 'commanderDeckRecords';
export const RECORDS_STORAGE_KEY = 'commanderTrackerRecords';
export const ACTIVE_GAME_STORAGE_KEY = 'commanderTrackerActiveGame';
export const ACTIVE_GAME_UNDO_STORAGE_KEY = 'commanderTrackerActiveGameUndo';
export const SYNC_USER_STORAGE_KEY = 'commanderTrackerSyncUser';
export const SYNC_TOKEN_STORAGE_KEY = 'commanderTrackerSyncToken';
export const SYNC_CREDENTIAL_SET_AT_STORAGE_KEY = 'commanderTrackerSyncCredentialSetAt';
export const SYNC_PENDING_CHANGES_STORAGE_KEY = 'commanderTrackerSyncPendingChanges';
export const SYNC_REVISION_STORAGE_KEY = 'commanderTrackerSyncRevision';
export const SYNC_CONFLICT_BACKUP_STORAGE_KEY = 'commanderTrackerSyncConflictBackup';

// API endpoints
export const CLOUD_SYNC_ENDPOINT = '/api/state';
export const CLOUD_SYNC_METADATA_ENDPOINT = '/api/state?meta=1';
export const COMMANDER_BUILDER_CACHE_STORAGE_KEY = 'commanderBuilderCacheV4';
export const KEYWORDS_ENDPOINT = '/api/keywords';
export const COMMANDER_BUILDER_ENDPOINT = '/api/commanders';
export const DECK_SEARCH_ENDPOINT = '/api/deck-search';
export const TOKEN_SEARCH_ENDPOINT = '/api/token-search';
export const DECK_CARD_ENDPOINT = '/api/deck-card?v=2';
export const DECK_CARDS_BULK_ENDPOINT = '/api/deck-cards-bulk';
export const AUTH_AUDIT_ENDPOINT = '/api/auth-logs';
export const REGISTERED_ACCOUNTS_ENDPOINT = '/api/accounts';

// Timing constants
export const DECK_CARDS_BULK_REQUEST_CHUNK_SIZE = 75;
export const DECK_CARDS_BULK_REQUEST_GAP_MS = 10;
export const ACTIVE_GAME_PERSIST_DEBOUNCE_MS = 250;
export const ACTIVE_GAME_UNDO_LIMIT = 50;
export const DECKS_PERSIST_DEBOUNCE_MS = 1000;
export const DECKS_RAPID_ACTION_PERSIST_DEBOUNCE_MS = 0;
export const AUTH_AUDIT_REFRESH_INTERVAL_MS = 60 * 1000;
export const COMMANDER_BUILDER_CACHE_TTL_MS = 1000 * 60 * 60 * 24 * 7;

// Admin/app constants
export const BUILTIN_ADMIN_USER_KEY = 'baily';

// Record definitions
export const DEFAULT_RECORD_DEFINITIONS = [
  { key: 'earliest-turn-win', title: 'Earliest Turn Win', unit: 'turns' },
  { key: 'highest-damage-dealt', title: 'Highest Damage Dealt (Single Hit)', unit: 'damage' },
  { key: 'highest-hit-to-life', title: 'Highest Hit to Life', unit: 'damage' },
  { key: 'most-kills-one-game', title: 'Most Kills in One Game', unit: 'kills' },
  { key: 'highest-life-total', title: 'Highest Life Total', unit: 'life' },
  { key: 'most-commander-damage', title: 'Most Commander Damage', unit: 'damage' },
  { key: 'longest-game', title: 'Longest Game', unit: 'minutes' },
  { key: 'fastest-elimination', title: 'Fastest Elimination', unit: 'turns' },
];

// Identity key sets
export const PLAYER_IDENTITY_KEYS = new Set(['player', 'holder', 'manualHolder', 'actorPlayer', 'targetPlayer', 'startingPlayer', 'owner']);
export const COMMANDER_IDENTITY_KEYS = new Set(['commander', 'manualCommander', 'actorCommander']);
export const PLAYER_IDENTITY_LIST_PARENTS = new Set(['players', 'finishOrder', 'killed']);
export const RECOGNIZED_DECK_HOSTS = new Set([
  'moxfield.com',
  'www.moxfield.com',
  'archidekt.com',
  'deckstats.net',
  'www.deckstats.net',
  'tappedout.net',
  'www.tappedout.net',
  'www.mtggoldfish.com',
  'mtggoldfish.com',
  'manabox.app',
  'www.manabox.app',
  'etherhub.io',
  'www.etherhub.io',
]);

export const COMMANDER_BUILDER_COLOR_OPTIONS = [
  { code: 'W', label: 'White' },
  { code: 'U', label: 'Blue' },
  { code: 'B', label: 'Black' },
  { code: 'R', label: 'Red' },
  { code: 'G', label: 'Green' },
];
