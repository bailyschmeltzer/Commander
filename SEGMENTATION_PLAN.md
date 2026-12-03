# Commander Tracker - Code Segmentation Plan

The Draft & Prerelease page now uses its own controller and server-backed draft
results in the local games database. Run `npm run auth:db` to add its table to an
existing local database. Saving requires login; deleting requires an administrator.
Official draft sets come from Scryfall. If older results exist in this browser,
the page offers an explicit import, leaving the original browser data intact.
To restore backup results to the local database, run
`npm run drafts:seed -- --git-ref origin/main` or provide a snapshot path.
Existing imported results are not overwritten. Re-running the command can
restore results deleted since the previous import.
Imports require valid dates, records, and placements; historical entries may
have no set code. Errors are shown
without deleting the old data. This does not migrate other devices or backups.

## Isolated login prototype

The login uses the first name of a player in a recorded game. For non-admin
players, the password is `commander-` followed by the lowercase username.
Duplicate first names receive numeric suffixes; the password uses the complete
suffixed username. These predictable passwords **do not protect accounts or
data** and must not be used as authorization for sensitive operations.

`baily` is the only administrator and requires a separately configured private
password. Admin page access is checked by the Worker, and sessions created
before the private password was configured cannot obtain admin access. The
admin log page lists local app changes and failures, not successful logins or
successful reads. It supports filters, pagination, and JSON/CSV export.

The local roster is seeded once from a backup. Newly recorded local games do not
add login accounts until game sync is rebuilt. The session is shared across
pages on the same origin and expires after one year; logging out removes it
from the current browser. Existing decks remain read-only and cloud sync stays
unavailable. The preserved playtester still requires its old backend APIs.

To run the isolated login locally:

1. Run `npm ci`.
2. Run `npm run auth:seed -- --git-ref origin/main` to use the latest fetched
   backup, or `npm run auth:seed -- path\to\snapshot.json` for another snapshot.
   This creates `.dev.vars.auth` and refuses to overwrite an existing file.
3. Run `npm run auth:admin-password` in an interactive terminal and enter a
   long, unique private password twice. The password is not echoed or saved;
   its salted verifier is stored in the ignored local configuration. Restart the
   server after setting or changing it.
4. Run `npm run auth:dev` and open the local HTTP URL shown by Wrangler. Startup
   initializes an isolated local D1 audit database without clearing its data.
   Opening HTML files directly with `file://` cannot use the login service.

The seed and generated public assets are ignored by Git. The separate
`wrangler.auth.jsonc` has no production storage bindings and is not deployed
by these steps. Deployment requires separate configuration and secrets; do not
use the old production storage. This prototype has no login rate limiting and
its PBKDF2 work factor may not be supported by all Cloudflare plans; these must
be addressed and tested before any public deployment. The pinned runtime
supports compatibility date 2026-08-27, which should be revisited when Wrangler
is upgraded.

Audit entries are retained for 90 days and deleted on the next database read or
write after expiry; cleanup cannot run while the local server is stopped. The
database is local to this test environment and is not synced between devices.
Browser-reported events are not independently verified. They are queued on the
device for retry if delivery fails, but cannot be guaranteed if browser storage
is unavailable or cleared, or if an error is never reported to the app. Queued
events are marked anonymous if the active account no longer matches. New audit
events include selected game, deck, draft, record, and live-game fields, with
before-and-after values for changed fields and card counts (up to 15 changes per
event; individual displayed values are capped at 120 characters). Notes and deck
URLs are identified as changed but their contents are not recorded. Failure
details use fixed explanations and service categories;
passwords, request bodies, query strings, and raw errors are not captured.
Older events cannot recover details that were never logged. Deck changes will
be logged when deck editing is rebuilt; sync debugging remains unavailable.

The game tracker caches player and commander options separately from the local
state. When the saved-state revision matches, it delays parsing the full state
until a game is accessed or saved; editing a game loads it immediately. Older
data or a missing or stale cache requires a full load before the cache can be
rebuilt. The app still reads the serialized local state to check its revision.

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

Cloud sync code has been removed pending the backend rebuild. The existing sync UI
remains visible but unavailable; locally stored data and pending sync metadata are
not deleted.

## Controller-first rule
Code used by a single page lives in that page's controller; `app.js` keeps only
shared helpers. Dead code is removed. Single-page helpers moved into `rankings.js`,
`commanderstats.js`, `decklists.js`, `records.js`, `livegame.js` and `deckbuilder.js`.
Shared helpers moved into classic scripts loaded before `app.js`: `shared-games.js`,
`shared-decks.js`, `shared-identity.js`, `shared-ui.js` (sortable tables) and `shared-lookups.js` (dropdowns). `app.js` went from 4,902 to 1,268 lines. Menu and commander identity display helpers live in `shared-page-ui.js`; commander input resolution lives in `shared-decks.js`. Saved-game normalizers, power levels and record helpers live in `shared-saved-games.js`. The prompt/card-image modal lives in `shared-live-modal.js`. Identity renaming moved into `commanderstats.js` (its only user).
Remaining: state persistence, identity renaming and sync UI.

History and Player Stats are server-backed (`/api/games*`, `/api/stats/players`,
`games-service.mjs`, `stats-service.mjs`). Seed games with
`npm run games:seed -- --git-ref origin/main`.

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
- Rebuild and test sync against isolated storage before reconnecting it to the UI.


## Status: server-backed rebuilds

Rebuilt on the auth worker with per-page controllers (app.js is now about 1,200 lines): History, Player Stats, Pod Rankings, Commander Stats, Deck Library, Deck Selector, Commander Builder (Scryfall lookups via commanders-service.mjs), and Pod Records (records-service.mjs, GET/PUT/POST /api/records, records table in migrations/games.sql).

Remaining local-state pages: Game Tracker, Live Tracker, Deck Builder. Remaining Scryfall stubs: card search, keywords, rulings, drafts.

Update: Game Tracker is now server-backed too (game-entry-service.mjs, POST/PUT /api/games, GET /api/games/detail). Remaining local-state pages: Live Tracker and Deck Builder.
