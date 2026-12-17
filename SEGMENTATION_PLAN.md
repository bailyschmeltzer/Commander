# Commander Tracker - Code Segmentation Plan

## Manual deck ratings

Deck owners can enter efficiency (0–10), bracket (1–5), and score (0–1000)
in the deck builder. The deck list displays these optional, manually maintained
values; they do not update automatically when cards change.

Apply the additive `migrations/deck-ratings.sql` to the target database before
deploying this Worker. Production changes require explicit authorization. Older
decks have blank ratings until saved with values; no backfill is required.
The existing local deck backfill also indexes ratings restored from a snapshot.

## Backup health reporting

The Admin Logs page shows the last backup upload reported by GitHub Actions and
warns after 48 hours without a report. A report confirms the upload step completed;
it does not verify that a backup can be restored. Existing backups predate reporting
and will not appear until the first successful report.

Before deploying the new Worker, apply `migrations/backup-status.sql` to the
intended D1 database. Production migration changes data and requires explicit
authorization. Configure a new random secret of at least 32 characters as the
Worker secret `BACKUP_STATUS_SECRET`, and add the same value as the GitHub Actions
secret `BACKUP_STATUS_SECRET`. Do not put the value in source control or chat.
Set the GitHub Actions variable `D1_BACKUP_REPORT_URL` to the HTTPS production
Worker URL ending in `/api/backup-status/report`. The workflow sends the report
only after artifact upload; if reporting fails the job reports a failure even
though the encrypted artifact may already exist. If the variable is absent,
backup uploads continue without reporting.

## Deck versions

The deck builder can compare and restore previous saved versions. The latest 25
previous versions are retained per deck, starting with edits made after this
feature is deployed; existing history cannot be reconstructed. Restoring keeps
the current owner and requires the owner or an administrator. The current saved
deck becomes another history entry; concurrent changes cause a conflict rather
than being overwritten. Compare shows name and commander/main-deck card counts.

Apply the additive `migrations/deck-history.sql` to the target database before
deploying. Applying it to production requires explicit authorization. A restore
from an older backup can remove tables added since that backup; reapply the
necessary additive migrations before serving the newer Worker.

## Deleted-item recovery

Decks deleted after this feature is deployed are recoverable by their owner or
an administrator; games are recoverable by an administrator. The Deck Lists
page lists eligible items for 90 days. Previously deleted items are not included.
The daily Worker cron normally purges expired snapshots within a day; a missed
cron run can delay physical deletion, but expired items cannot be restored.
Existing protections against deleting decks used in games still apply.

Apply `migrations/deleted-recovery.sql`, along with
`migrations/backup-status.sql` and `migrations/deck-history.sql`, before
deploying the new Worker. Production changes require explicit authorization.
After restoring an older database backup, reapply any missing additive migrations
before serving this Worker.

Deck Builder saves full deck records to the games database, with owner-only
editing and revision checks. Apply the local schema with `npm run auth:db`, then
restore backup games and full decks with `npm run games:seed -- --git-ref origin/main`
or provide a snapshot path. This seed is local only and leaves changed server
records untouched. A summary without a complete record cannot be edited until
the record is restored. The Deck Library also offers explicit browser-deck
import; it keeps browser copies and skips server IDs and conflicting local
copies. Administrators can assign a new deck to a configured player or transfer
an existing deck's ownership after saving pending edits. Other editing remains
owner-only; administrators can assign ownerless decks. Performance is commander-wide.
The local backup seed also restores manual Pod Records. The Deck Library no
longer displays legacy external deck links; existing stored links and backups
are not deleted.
The library reads a compact readiness status saved with each deck revision; it
does not load full deck records for the listing. The status checks card count,
duplicates, saved ban flags and color identity. Ban flags in the library reflect
saved card data and may be outdated. The Deck Builder checks Scryfall's
Commander ban list when opened, without changing saved decks. If the check
fails, it reports that banned cards cannot be verified. Missing or negative
saved legality metadata alone does not mark a card as banned.
Successful card searches and the ban list can be cached at each Cloudflare
data center for up to 24 hours. After a Scryfall 429, that data center pauses
uncached deck-card and autocomplete requests for 30 seconds; cached results
remain available. This reduces traffic but does not coordinate across data centers.

After applying the updated schema to an existing database, run
`npm run decks:backfill` locally to calculate statuses for existing decks.
For a preview using a custom persistence directory, add `-- --persist-to <path>`.
The local games seed runs this backfill after restoring full decks. The
backfill checks complete deck data and guards against concurrent changes;
missing or invalid records remain unavailable. For production, apply the
schema and run `npm run decks:backfill -- --remote --config wrangler.production.jsonc`
only after explicitly authorizing those remote changes. Until backfilled, decks
that otherwise look ready show validation unavailable.
Commander links open the Deck Library filtered across all owners, including
partner commanders. Existing databases must first apply the additive
`migrations/deck-partner-commanders.sql`, then run `npm run decks:backfill`
using the appropriate explicitly authorized target. Until backfilled, the
library warns that partner search results may be incomplete. The backfill also
recalculates readiness. These steps do not delete the old legacy-link table.
Apply the schema before deploying the Worker, then run the revision-guarded
backfill after the new Worker is serving all traffic:

```
npx wrangler d1 execute GAMES_DB --remote --config wrangler.production.jsonc --file migrations\deck-partner-commanders.sql
npm run decks:backfill -- --remote --config wrangler.production.jsonc
```

Check the reported updated, unavailable, and changed counts. Rerun if decks
changed during the operation; unavailable decks need investigation. These
commands change production data and require explicit authorization.
For local previews, card images use the existing Cloudflare image proxy; deployed
Workers fetch the same Scryfall images directly. The shared card image helper
handles direct, legacy proxy, and already-proxied Scryfall URLs across the deck
builder, commander builder, rulings, and playtest pages.
Deck Builder suggestion searches, including commander themes and deck health
categories, apply all selected filters together. A Dinosaur subtype and a 2.00
maximum price, for example, limit commander suggestions to Dinosaurs priced
at or below $2. Blink and flicker use Scryfall's flicker tag, ETB uses its
enters-the-battlefield search, and other ability text is an exact rules-text
search. Commander suggestions use recognized themes in verified commander
text, and explain the detected themes. EDHREC rank is overall card popularity,
not commander-specific community usage. If no themes are recognized, this is
reported instead of substituting unrelated popular cards.

Playtest Lab loads server deck summaries and full records using the current
authenticated deck APIs. Browser-local decks remain available, labeled
separately; the server record takes precedence when IDs match. Playtest sessions
remain on the current device and existing sessions are restored without
requiring a server deck. Saved card faces are retained, and missing face data
is requested from the current card API when logged in.
In touch-move mode, select a card and tap the battlefield, hand, or another
zone to move it. Use View selected to inspect an available card image.

Live Tracker saves one active game per logged-in user in the games database.
Completed games are saved to History. Run `npm run auth:db` to add its tables to
an existing local database. Saving requires login and a working connection.
Live games support two to six players in clockwise seat order. Starting life can
be changed during setup. Every commander name, including historical suggestions,
is checked against Scryfall and must match a real card before starting a game.
Unsaved changes are kept in a browser recovery copy when possible; conflicts do
not overwrite the server game. Download the recovery copy before choosing the
server version if it is needed. Older browser-local games can be restored
explicitly when there is no active server game; the original copy is retained.
If local storage is full, Live Tracker uses a recovery copy in tab-scoped session
storage when available. It survives a reload in that tab, but not closing the
tab; the page warns about this limitation. If neither storage area is available,
the game remains in memory and offers a recovery download and retry. Existing
browser data is not deleted to free space. A temporary session-check failure
does not reset the live game; if the signed-in account changes with pending
changes, download the recovery copy or return to the original account to retry.
Returning to Live Tracker refreshes the server game after any in-progress action
or save finishes; it never replaces pending local changes with a refresh response.
The undo history is shortened as needed to fit the request size limit. Browser
storage can be cleared or unavailable, so it is not a guaranteed backup.
Editing a completed History game requires its current revision. A conflicting
save is rejected without clearing the form; copy any unsaved changes before
reloading the game.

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

The login uses the first name of a player in a recorded game. On first login,
a non-admin player uses the existing temporary password and must choose a new
password before accessing authenticated services. The same rule applies after
an administrator resets the account to the initial password. Because the
temporary password is predictable, anyone who knows the username can claim the
account until it is changed. Coordinate each reset and change it immediately;
this is not suitable for protecting sensitive data in a public deployment.

Changed passwords must contain at least 12 characters and are stored as salted
HMAC-SHA-256 verifiers in the games database, not as plaintext. These fast
verifiers deliberately have no password stretching to minimize CPU usage;
anyone who obtains them can guess passwords much faster than with PBKDF2. Do not
reuse passwords or rely on these accounts to protect sensitive information.
Password changes
require the current password except during a mandatory initial reset. Players
who forget their password can use "Forgot password?" with their username to
notify an administrator. The Admin Logs page lists pending requests and allows
administrators to reset player passwords. Requests are unverified: confirm the
player's identity before resetting their password. An admin cannot reset the
administrator account to a predictable default.

`baily` is the only administrator and retains the separately configured private
password until voluntarily changed. The configuration command can restore
administrator access by setting a new private password. Admin page access is
checked by the Worker. The
admin log page lists local app changes and failures, not successful logins or
successful reads. Password changes and administrator resets are recorded by
the server with the actor and affected account. These events are queued with
the credential update and delivered to the audit database when logs are read;
if delivery fails, the log request reports an error and the events remain queued
for retry. The page supports filters, pagination, and JSON/CSV export.

The initial roster is seeded from a backup. Players subsequently recorded in
game history are registered when someone logs in, requests a password reset,
or an administrator resets a password or opens the deck owner roster. Their usernames are persisted
so later name collisions cannot rename existing accounts; colliding first names
receive numeric suffixes. The original configured roster must not be regenerated
without reconciling its usernames with the registered accounts.
The session is shared across
pages on the same origin and remains signed in until logout or a password reset.
Logging out revokes that session; changing or resetting a password revokes all
sessions for the account. Session checks renew the persistent cookie, but
browsers can independently limit its lifetime or clear site data. Legacy
whole-app cloud sync remains unavailable.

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
use the old production storage. Login and password-reset requests are limited
per client IP to 10 and 3 requests per 60 seconds respectively. All attempts
count, including successful ones; people on a shared network share an allowance.
Cloudflare's limits are approximate and apply separately at each location, not
globally. Rate-limited requests do not create audit records. Missing bindings,
client IPs, or rate-limiter errors cause authentication to fail closed. Local
preview uses a shared fallback key because Wrangler does not provide a client
IP; that fallback is not configured in production. Cloudflare has an open
report of deployed rate-limit bindings allowing requests beyond their threshold;
local tests and a dry-run do not establish that production enforcement works.
Verify enforcement on an isolated deployed Worker before relying on it.
The application must be tested before any public deployment. Older PBKDF2 player credentials
are converted to fast verifiers on successful login without changing their
passwords or sessions, but their 600,000-iteration verification does not work
on the tested Cloudflare runtime. Convert them locally before transferring them,
or reset the affected player accounts. An older administrator configuration
must be regenerated with `npm run auth:admin-password` using the same private
password before production use; this invalidates prior administrator sessions
and supersedes any administrator password changed since that configuration was
created. A synthetic Worker on the account successfully tested the fast HMAC
operation, but did not measure CPU time or validate the complete application
against free-tier limits.
The pinned runtime
supports compatibility date 2026-08-27, which should be revisited when Wrangler
is upgraded.

## Local Scryfall catalog foundation

`migrations/scryfall-catalog.sql` defines a separate catalog for card printings,
prices, tags, taggings and rulings. Card JSON retains image URLs; prices are
stored separately so later price changes need not rewrite card metadata.
The application does not yet read this catalog.

Download the four Scryfall JSONL gzip snapshots into a new local directory,
then import them into a new SQLite file:

```
node scripts\download-scryfall-catalog.cjs --directory <new-snapshot-directory>
node scripts\import-scryfall-catalog.cjs --database <new-catalog.sqlite> --snapshot-dir <new-snapshot-directory>
```

The downloader checks the published compressed sizes, gzip and JSONL contents,
and creates a manifest with hashes and record counts only after all files pass.
The importer verifies the manifest and files before and during the transaction.
Failed downloads leave an incomplete directory without a manifest; inspect the
error before removing it or choosing a new directory. These checks detect
incomplete transfers and later changes, but cannot independently prove the
upstream data is complete.

The `scryfall-snapshot-test` GitHub Actions workflow also downloads all four
snapshots and imports them into a temporary runner-local SQLite file. It runs on
pushes to `test/scryfall-catalog-snapshot-*` branches; manual dispatch is
available after the workflow exists on the default branch. It has no schedule,
production database credentials, or persistent catalog output. It requires at
least 7 GB of free runner storage.

The initial importer refuses to replace an existing file. It can also use four
manually supplied snapshots, without manifest verification:

```
node scripts\import-scryfall-catalog.cjs --database <new-catalog.sqlite> --cards <all-cards.jsonl.gz> --art-tags <art-tags.jsonl.gz> --oracle-tags <oracle-tags.jsonl.gz> --rulings <rulings.jsonl.gz>
```

An error rolls back the import and leaves an incomplete file at the requested
path. Check the error before removing it or choosing a new path.

To update card metadata and add new printings in a local catalog created from
verified snapshots, download a newer verified snapshot directory and run:

```
node scripts\update-scryfall-cards.cjs --database <existing-catalog.sqlite> --snapshot-dir <new-snapshot-directory>
```

Only changed card metadata is rewritten. New printings receive their initial
prices, but existing prices are left for the weekly refresh. The update records
its snapshot separately from price provenance, and rejects older snapshots.
If any existing printing is absent, the update rolls back pending removal
review. The updater adds its provenance columns to earlier verified local
catalogs as needed. Catalogs imported from manual paths cannot be updated this
way because their initial snapshot provenance is unknown.

To update tags, taggings and rulings locally, use the same verified snapshot:

```
node scripts\update-scryfall-auxiliary.cjs --database <existing-catalog.sqlite> --snapshot-dir <new-snapshot-directory>
```

Only changed records are rewritten; repeated rulings are preserved. Each
snapshot type has independent provenance and can remain unchanged. As with
cards, removals stop and roll back the entire update for review.

For either updater, pass `--review-file <new-report.jsonl>` to write the exact
proposed removals to a new file. The command still fails without applying them
and prints the report's SHA-256 digest. After reviewing the file, rerun against
the same database and snapshot with `--approve-removals <sha256>`. The update
proceeds only if the proposed removal list still matches that digest. The
report is created only when removals are proposed and never overwrites a file.
Removing a printing also removes its associated price record.

To refresh prices locally after at least seven days, download a newer verified
snapshot directory and run:

```
node scripts\update-scryfall-prices.cjs --database <existing-catalog.sqlite> --snapshot-dir <new-snapshot-directory>
```

For each printing, a changed price record is updated if any old or new USD,
USD foil or USD etched price is over $1, or if any price's availability
changes. The entire price record is updated, including other currencies.
Sub-$1 price changes may remain stale. The transaction rolls back if the new
snapshot contains different printings. Update card metadata first when new
printings are present; the price snapshot cannot predate the card snapshot.

For isolated import testing, export a completed local catalog to a new SQL file:

```
node scripts\export-scryfall-d1.cjs --database <existing-catalog.sqlite> --output <new-file.sql>
```

The export includes the schema, checks foreign keys, batches statements within
D1's SQL length limit, and splits oversized values across statements. It
refuses files larger than D1's 5 GiB import limit and removes a partial export
on failure. A representative export has been imported into the local D1
emulator; the full-size export and remote import have not been tested. Use
only a new, empty, disposable database: the export is not resumable, and a
failed or interrupted import must not be blindly retried against the same
database.

Downloading and refreshes are not yet scheduled. A SQLite file cannot be
uploaded directly to D1; remote import, incremental D1 updates, and search
compatibility require separate implementation and testing before launch.

## Production preparation

`wrangler.production.jsonc` binds both database interfaces to the populated
`commander-production` D1 database and lists the required secret names without
containing their values. It targets the existing `commander` Worker and keeps
its workers.dev address enabled. Deploying this configuration will replace
the live app; never use it for staging. Required-secret declarations alone do
not configure the secrets.

Build assets with `npm run auth:build`, then check the configuration without a
deployment:

```
npx wrangler deploy --config wrangler.production.jsonc --dry-run
```

This does not test production bindings or
the application runtime. Staging must use a separate Worker, separate D1
database, and separate secrets; never test writes against production D1.
The admin database-usage panel reads the application database's live D1 size
and compares it with `D1_DATABASE_LIMIT_BYTES` in `wrangler.production.jsonc`.
The limit is manually configured; update it and deploy when the Workers plan
changes. It is the per-database limit, not the account-wide storage allowance.
Before cutover, configure the production roster, session secret, and private
administrator verifier securely. The production roster should include all
players found in the game backup; do not copy preview credential records:
players will start with their existing temporary defaults and change them on
first login. Prepare a separate ignored local configuration without changing
the preview or uploading anything:

```
npm run auth:seed -- --production --git-ref origin/main
npm run auth:admin-password -- --production
```

The first command refuses to overwrite an existing `.dev.vars.production` file.
The second runs in an interactive terminal and accepts the current private
administrator password without echoing or storing it; do not paste it in chat.
Both commands only prepare local values and do not configure a deployed Worker.
Keep this file private, and do not regenerate its roster or session secret after
cutover without planning for existing accounts and sessions.

Apply `migrations/auth-players.sql` to the existing production
database as a separately authorized migration before deploying this version.
Reconcile changes made to the old live data
since the initial import, validate real application behavior and usage, and
agree on a backup and rollback plan.

### D1 recovery

#### Independent backups

The `Backup Cloudflare D1` GitHub Actions workflow exports the production
`GAMES_DB` binding daily at 06:17 UTC and can also be started manually on the
default branch. It checks that `GAMES_DB` and `AUDIT_DB` still point to the
same database. It encrypts the SQL export with AES-256-GCM and uploads only the
encrypted `commander-d1-backup` artifact, with a requested 30-day retention.
Workflow-run deletion, repository settings, or shorter retention policies can
remove it sooner. Check the Actions runs and expiration dates, and monitor
failures; a configured workflow is not evidence that a backup succeeded.

Before enabling it, configure these repository Actions secrets:

- `CLOUDFLARE_ACCOUNT_ID`: the production Cloudflare account ID.
- `CLOUDFLARE_D1_BACKUP_TOKEN`: a token scoped to that account for D1 export.
  Cloudflare's export API does not specify the minimum permission; try Account
  D1 Read first and confirm it with Cloudflare if it fails, rather than
  automatically granting write access.
- `CLOUDFLARE_D1_RESTORE_TOKEN`: a separate token with Account D1 Edit for
  inspecting, importing into a restore database, and production Time Travel
  restores. It has write capability; restrict repository access.
- `D1_BACKUP_KEY`: a randomly generated 32-byte key encoded as standard
  base64 (for example, generate it securely with `openssl rand -base64 32`).
  Save it in an independent password manager or secret vault before entering
  it as a GitHub secret; do not paste it into chat or commit it. Without the
  key the backups are unrecoverable. Keep old keys for the lifetime of their
  backups after rotation; the workflow can decrypt only with the current
  secret.

The SQL export contains sensitive data including account credential hashes and
audit records. Do not expose exports, signed download URLs, encryption keys,
or restore logs. Exports temporarily block database requests. D1 export does
not support virtual tables, large integer values may lose precision, and D1
imports have a 5 GiB SQL file limit and statement-size limits. Review
[Cloudflare's import/export limitations](https://developers.cloudflare.com/d1/best-practices/import-export-data/)
and perform periodic restore drills. Worker secrets and configuration, and
browser-local Playtester data, are not included.

#### Restore drills to an isolated database

1. Select a successful default-branch `Backup Cloudflare D1` run and record
   its run ID and timestamp. Confirm that its artifact has not expired and the
   corresponding encryption key is available. The restore workflow accepts
   only artifacts from successful runs of that workflow on the default branch.
2. Create a new, empty D1 database in the same account, unbound to any active
   application. Record its UUID. Do not point other writers at it during the
   drill or import; the empty check is not a lock.
3. Run `Restore Cloudflare D1 to empty database` on the default branch with the
   backup run ID, the new database UUID, and confirmation `RESTORE <UUID>`.
   It authenticates the backup before writing, rejects configured production
   D1 IDs, and refuses a target containing user schema. If a run fails or its
   result is ambiguous, inspect the target securely before retrying; use a new
   isolated database if needed. The workflow never overwrites production.
4. Validate the restored schema, representative records and counts, foreign
   keys, authentication, and application behavior in isolation.

#### Restore an encrypted backup directly to production

Run `Restore Cloudflare D1 backup to production` from the default branch and
provide a successful backup workflow run ID. Type the exact confirmation
`RESTORE PRODUCTION commander-production bc42d6a1-f258-4d8e-92b7-bfba2f44dd23`.
The workflow decrypts and preflights the selected artifact against a temporary
local D1 database, then
removes existing application tables and views and imports the selected
backup in place; both `GAMES_DB` and `AUDIT_DB` point to this same production
database, so this replaces games, decks, accounts, and audit records. The
application remains bound to the same database ID; no deployment is required.

This is destructive and loses production changes made after the selected
backup. The D1 import blocks database requests while it runs. The workflow
captures a current Time Travel bookmark first, verifies the restored schema
and foreign keys, and automatically attempts Time Travel rollback if
post-restore validation fails. The pre-restore bookmark and a manual undo
instruction are recorded in the workflow run summary. Treat a failed run as
requiring inspection before retrying.

#### Restore production with Time Travel

Run `Restore Cloudflare D1 production with Time Travel` from the default
branch to restore by a timestamp or a bookmark. Enter the same exact
production confirmation shown above. This directly rewinds the production
database without importing a SQL dump and is appropriate for recovering recent
accidental or corrupt writes, including schema changes. The workflow records the
pre-restore bookmark in its run summary so the restore can be undone. Time
Travel is limited to the account plan's retention window (7 days on Free, 30
days on Paid); confirm the current plan. A restore overwrites the database and
cancels in-flight queries.

GitHub artifacts are not independent of GitHub repository availability.
For wider disaster recovery, retain an encrypted copy and the decryption key
separately. A backup from an older key can be decrypted locally with
`scripts/d1-backup-crypto.cjs decrypt <artifact-file> <sql-file>` after setting
`D1_BACKUP_KEY` securely in the environment. Protect and remove the plaintext
SQL after use; never run it directly against a populated database.

#### D1 Time Travel

Cloudflare D1 Time Travel is automatic and costs no extra charge for database
history or restoration. The Workers Free plan retains up to seven days and
Paid up to 30 days; confirm the account's plan. It is not an independent
backup if the database or account is unavailable or deleted.

Check the current recovery bookmark without changing data:

```
npx wrangler d1 time-travel info GAMES_DB --config wrangler.production.jsonc
```

In an actual recovery, identify the desired time (including its timezone),
save the current bookmark, and verify the target database before running:

```
npx wrangler d1 time-travel restore GAMES_DB --config wrangler.production.jsonc --timestamp "<RFC3339 timestamp>"
```

Restoration overwrites the entire database in place, cancels in-flight queries,
and rolls back newer games, decks, accounts, and audit records. Record the
previous bookmark returned by the command so the restore can be undone within
the retention window. Never run it against production for a test.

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
details use fixed explanations and service categories, including specific
live-game setup, draft, card, and browser form validation reasons where known;
browser errors identify resource failures or exception types and, for selected
app scripts, a source line when available. Passwords, request bodies, query
strings, raw errors, and stack traces are not captured.
Storage failures include a fixed reason, operation, storage category, safe error
type, and attempted character count for writes. Raw keys and values are not
recorded. A quota error can also prevent audit events from being queued on disk;
keep the page open while they are sent. The Deck Builder keeps its selected-card
preview in memory rather than repeatedly writing it to browser storage; saved
decks and browser-only recovery data are unchanged. Page exit does not rewrite
unchanged browser state, but pending edits are still flushed.
Unexpected login responses show the HTTP status and a Cloudflare reference when
available, without recording response bodies or credentials. Server failure logs
identify authentication, deck storage, and card-search services separately.
Older events cannot recover details that were never logged.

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

The obsolete whole-app sync controls have been removed. Server-backed records
are saved through their page APIs and require a connection; they become visible
on other devices after loading the relevant page. Playtest sessions and live
game recovery copies remain on the device. Existing browser data and pending
legacy sync metadata are not deleted or automatically uploaded.

## Controller-first rule
Code used by a single page lives in that page's controller; `app.js` keeps only
shared helpers. Dead code is removed. Single-page helpers moved into `rankings.js`,
`commanderstats.js`, `decklists.js`, `records.js`, `livegame.js` and `deckbuilder.js`.
Shared helpers moved into classic scripts loaded before `app.js`: `shared-games.js`,
`shared-decks.js`, `shared-identity.js`, `shared-ui.js` (sortable tables) and `shared-lookups.js` (dropdowns). `app.js` went from 4,902 to 1,268 lines. Menu and commander identity display helpers live in `shared-page-ui.js`; commander input resolution lives in `shared-decks.js`. Saved-game normalizers, power levels and record helpers live in `shared-saved-games.js`. The prompt/card-image modal lives in `shared-live-modal.js`. Identity renaming moved into `commanderstats.js` (its only user).
Remaining shared code includes local recovery and legacy import support.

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
- Test server-backed saves against isolated storage before a production cutover.


## Status: server-backed rebuilds

Rebuilt on the auth worker with per-page controllers (app.js is now about 1,200 lines): History, Player Stats, Pod Rankings, Commander Stats, Deck Library, Deck Selector, Commander Builder (Scryfall lookups via commanders-service.mjs), and Pod Records (records-service.mjs, GET/PUT/POST /api/records, records table in migrations/games.sql).

At this stage, remaining local-state pages were Game Tracker, Live Tracker, and Deck Builder.

Update: Game Tracker, Live Tracker, and Deck Builder are server-backed.
