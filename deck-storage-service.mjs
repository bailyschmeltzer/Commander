import { buildDeckRecord, deckReadiness } from './decks-service.mjs';
import { decodeDeckDetail, validDeck } from './deck-detail-codec.mjs';

const ID = /^[a-zA-Z0-9_-]{1,100}$/;
const REVISION = /^[a-f0-9-]{36}$/i;
const CHUNK_SIZE = 12000;

export function splitDeckData(value) {
  const chunks = [];
  let chunk = '';
  for (const character of value) {
    if (chunk.length + character.length > CHUNK_SIZE) {
      chunks.push(chunk);
      chunk = '';
    }
    chunk += character;
  }
  if (chunk) chunks.push(chunk);
  return chunks;
}

export async function readDeck(db, id) {
  if (!ID.test(id || '')) return { error: 'Invalid deck ID.', status: 400 };
  const rows = await db.prepare(`SELECT d.revision, d.owner_user_id, d.chunk_count, c.position, c.data
    FROM deck_details d LEFT JOIN deck_detail_chunks c ON c.deck_id = d.id
    WHERE d.id = ? ORDER BY c.position`).bind(id).all();
  if (!rows.results.length) {
    const summary = await db.prepare('SELECT id FROM decks WHERE id = ?').bind(id).first();
    return summary
      ? { error: 'This deck has only a summary. Restore its full record from the backup before editing.', status: 409 }
      : { error: 'Deck not found.', status: 404 };
  }
  return decodeDeckDetail(rows.results, id);
}

async function writeDeck(db, deck, previousRevision, previousOwner, recovery = null) {
  const summary = buildDeckRecord(deck);
  const chunks = splitDeckData(JSON.stringify(deck));
  const revision = crypto.randomUUID();
  const guard = 'EXISTS (SELECT 1 FROM deck_details WHERE id = ? AND revision = ? AND owner_user_id = ?)';
  const initial = previousRevision === null
    ? db.prepare(`INSERT OR IGNORE INTO deck_details (id, owner_user_id, revision, chunk_count)
      SELECT ?, ?, ?, ? WHERE NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)
      AND ${recovery ? 'EXISTS (SELECT 1 FROM deleted_decks WHERE id = ? AND deletion_id = ? AND restore_token = ?)' : 'NOT EXISTS (SELECT 1 FROM deleted_decks WHERE id = ?)'}`)
      .bind(deck.id, deck.ownerUserId, revision, chunks.length, deck.id,
        ...(recovery ? [deck.id, recovery.deletionId, recovery.token] : [deck.id]))
    : db.prepare(`UPDATE deck_details SET owner_user_id = ?, revision = ?, chunk_count = ?
      WHERE id = ? AND owner_user_id = ? AND revision = ?`)
      .bind(deck.ownerUserId, revision, chunks.length, deck.id, previousOwner, previousRevision);
  const statements = [
    ...(recovery ? [db.prepare(`UPDATE deleted_decks SET restore_token = ? WHERE id = ? AND deletion_id = ? AND expires_at > ?
      AND NOT EXISTS (SELECT 1 FROM decks WHERE id = ?) AND NOT EXISTS (SELECT 1 FROM deck_details WHERE id = ?)`)
      .bind(recovery.token, deck.id, recovery.deletionId, new Date().toISOString(), deck.id, deck.id)] : []),
    initial,
    ...(previousRevision === null ? [] : [
      db.prepare(`INSERT INTO deck_history (deck_id, revision, saved_at, name, owner_user_id, chunk_count)
        SELECT ?, ?, ?, name, ?, (SELECT COUNT(*) FROM deck_detail_chunks WHERE deck_id = ?)
        FROM decks WHERE id = ? AND ${guard}`)
        .bind(deck.id, previousRevision, new Date().toISOString(), previousOwner, deck.id, deck.id, deck.id, revision, deck.ownerUserId),
      db.prepare(`INSERT INTO deck_history_chunks (deck_id, revision, position, data)
        SELECT deck_id, ?, position, data FROM deck_detail_chunks WHERE deck_id = ? AND ${guard}`)
        .bind(previousRevision, deck.id, deck.id, revision, deck.ownerUserId),
      db.prepare(`DELETE FROM deck_history_chunks WHERE deck_id = ? AND revision IN
        (SELECT revision FROM deck_history WHERE deck_id = ? ORDER BY rowid DESC LIMIT -1 OFFSET 25)
        AND ${guard}`).bind(deck.id, deck.id, deck.id, revision, deck.ownerUserId),
      db.prepare(`DELETE FROM deck_history WHERE deck_id = ? AND rowid IN
        (SELECT rowid FROM deck_history WHERE deck_id = ? ORDER BY rowid DESC LIMIT -1 OFFSET 25)
        AND ${guard}`).bind(deck.id, deck.id, deck.id, revision, deck.ownerUserId),
    ]),
    db.prepare(`INSERT INTO decks (id, name, owner, commander_name, commander_oracle_id, color_identity, power_level,
      in_rotation, updated_at, commander_count, total_cards, duplicate_count, banned_count)
      SELECT ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ? WHERE ${guard}
      ON CONFLICT(id) DO UPDATE SET name=excluded.name, owner=excluded.owner, commander_name=excluded.commander_name,
      commander_oracle_id=excluded.commander_oracle_id, color_identity=excluded.color_identity, power_level=excluded.power_level,
      in_rotation=excluded.in_rotation, updated_at=excluded.updated_at, commander_count=excluded.commander_count,
      total_cards=excluded.total_cards, duplicate_count=excluded.duplicate_count, banned_count=excluded.banned_count`)
      .bind(summary.id, summary.name, summary.owner, summary.commanderName, summary.commanderOracleId,
        JSON.stringify(summary.colorIdentity), summary.powerLevel, summary.inRotation ? 1 : 0, summary.updatedAt,
        summary.commanderCount, summary.totalCards, summary.duplicateCount, summary.bannedCount, deck.id, revision, deck.ownerUserId),
    db.prepare(`DELETE FROM deck_detail_chunks WHERE deck_id = ? AND ${guard}`)
      .bind(deck.id, deck.id, revision, deck.ownerUserId),
    ...chunks.map((chunk, position) => db.prepare(`INSERT INTO deck_detail_chunks (deck_id, position, data)
      SELECT ?, ?, ? WHERE ${guard}`).bind(deck.id, position, chunk, deck.id, revision, deck.ownerUserId)),
    db.prepare(`INSERT INTO deck_readiness (deck_id, revision, status)
      SELECT ?, ?, ? WHERE ${guard}
      ON CONFLICT(deck_id) DO UPDATE SET revision=excluded.revision, status=excluded.status`)
      .bind(deck.id, revision, deckReadiness(deck, summary), deck.id, revision, deck.ownerUserId),
    db.prepare(`INSERT INTO deck_partner_commanders (deck_id, revision, commander_name)
      SELECT ?, ?, ? WHERE ${guard}
      ON CONFLICT(deck_id) DO UPDATE SET revision=excluded.revision, commander_name=excluded.commander_name`)
      .bind(deck.id, revision, summary.secondCommanderName, deck.id, revision, deck.ownerUserId),
    db.prepare(`INSERT INTO deck_ratings (deck_id, revision, efficiency, bracket, score)
      SELECT ?, ?, ?, ?, ? WHERE ${guard}
      ON CONFLICT(deck_id) DO UPDATE SET revision=excluded.revision, efficiency=excluded.efficiency,
      bracket=excluded.bracket, score=excluded.score`)
      .bind(deck.id, revision, deck.efficiency ?? null, deck.bracket ?? null, deck.score ?? null,
        deck.id, revision, deck.ownerUserId),
    ...(recovery ? [
      db.prepare(`DELETE FROM deleted_deck_chunks WHERE deletion_id = ? AND ${guard}`)
        .bind(recovery.deletionId, deck.id, revision, deck.ownerUserId),
      db.prepare(`DELETE FROM deleted_decks WHERE id = ? AND deletion_id = ? AND restore_token = ? AND ${guard}`)
        .bind(deck.id, recovery.deletionId, recovery.token, deck.id, revision, deck.ownerUserId),
    ] : []),
  ];
  const results = await db.batch(statements);
  const writeResult = results[recovery ? 1 : 0];
  if ((writeResult.meta?.changes ?? writeResult.changes ?? 0) !== 1) {
    return { error: 'Deck is read-only, missing, or changed in another session. Reload before saving.', status: 409 };
  }
  return { deck, revision };
}

export async function listDeckHistory(db, id) {
  if (!ID.test(id || '')) return { error: 'Invalid deck ID.', status: 400 };
  const current = await readDeck(db, id);
  if (current.error) return current;
  const { results } = await db.prepare(`SELECT revision, saved_at, name FROM deck_history
    WHERE deck_id = ? ORDER BY rowid DESC`).bind(id).all();
  return { versions: results };
}

export async function readDeckHistory(db, id, revision) {
  if (!ID.test(id || '') || !REVISION.test(revision || '')) return { error: 'Invalid deck history ID.', status: 400 };
  const { results } = await db.prepare(`SELECT h.revision, h.owner_user_id, h.chunk_count, c.position, c.data
    FROM deck_history h LEFT JOIN deck_history_chunks c ON c.deck_id = h.deck_id AND c.revision = h.revision
    WHERE h.deck_id = ? AND h.revision = ? ORDER BY c.position`).bind(id, revision).all();
  if (!results.length) return { error: 'Deck version not found.', status: 404 };
  return decodeDeckDetail(results, id);
}

export async function restoreDeckHistory(db, player, input) {
  if (!input || !ID.test(input.id || '') || !REVISION.test(input.revision || '') || !REVISION.test(input.version || '')) {
    return { error: 'Invalid deck version.', status: 400 };
  }
  const current = await readDeck(db, input.id);
  if (current.error) return current;
  if (!player.isAdmin && current.deck.ownerUserId !== player.username) return { error: 'Only the deck owner or an administrator can restore this deck.', status: 403 };
  if (current.revision !== input.revision) return { error: 'Deck changed in another session. Reload before restoring.', status: 409 };
  const old = await readDeckHistory(db, input.id, input.version);
  if (old.error) return old;
  const deck = { ...old.deck, ownerUserId: current.deck.ownerUserId, owner: current.deck.owner, updatedAt: new Date().toISOString() };
  return writeDeck(db, deck, current.revision, current.deck.ownerUserId);
}

async function preserveMissingRatings(db, deck, revision) {
  const missing = ['efficiency', 'bracket', 'score'].filter((key) => !Object.hasOwn(deck, key));
  if (revision === null || !missing.length) return { deck };
  const current = await readDeck(db, deck.id);
  if (current.error) return current;
  if (current.revision !== revision || current.deck.ownerUserId !== deck.ownerUserId) {
    return { error: 'Deck is read-only, missing, or changed in another session. Reload before saving.', status: 409 };
  }
  const ratings = Object.fromEntries(missing.map((key) => [key, current.deck[key] ?? null]));
  return { deck: { ...deck, ...ratings } };
}

export async function saveDeck(db, player, input, players = []) {
  if (!input || !validDeck(input.deck)
    || (input.revision !== null && (typeof input.revision !== 'string' || !REVISION.test(input.revision)))) {
    return { error: 'Invalid deck.', status: 400 };
  }
  if (input.revision !== null && player.isAdmin) {
    const current = await db.prepare('SELECT owner_user_id FROM deck_details WHERE id = ?').bind(input.deck.id).first();
    if (!current) return { error: 'Deck is read-only, missing, or changed in another session. Reload before saving.', status: 409 };
    const owner = players.find((entry) => entry.username === current.owner_user_id);
    if (!owner) return { error: 'Deck owner is no longer a registered player. Choose a new owner before editing.', status: 409 };
    const deck = { ...input.deck, ownerUserId: owner.username, owner: owner.displayName, updatedAt: new Date().toISOString() };
    const preserved = await preserveMissingRatings(db, deck, input.revision);
    if (preserved.error) return preserved;
    return writeDeck(db, preserved.deck, input.revision, owner.username);
  }
  const owner = input.revision === null && player.isAdmin
    ? players.find((entry) => entry.username === input.deck.ownerUserId)
    : input.deck.ownerUserId === player.username ? player : null;
  if (!owner) return { error: 'Only the deck owner can save this deck.', status: 403 };
  const deck = { ...input.deck, ownerUserId: owner.username, owner: owner.displayName, updatedAt: new Date().toISOString() };
  const preserved = await preserveMissingRatings(db, deck, input.revision);
  if (preserved.error) return preserved;
  return writeDeck(db, preserved.deck, input.revision, player.username);
}

export async function transferDeck(db, player, input, players) {
  if (!player.isAdmin) return { error: 'Administrator login required.', status: 403 };
  if (!input || !ID.test(input.id || '') || !REVISION.test(input.revision || '')) {
    return { error: 'Invalid deck.', status: 400 };
  }
  const owner = players.find((entry) => entry.username === input.ownerUserId);
  if (!owner) return { error: 'Choose a valid deck owner.', status: 400 };
  const current = await readDeck(db, input.id);
  if (current.error) return current;
  if (current.revision !== input.revision) {
    return { error: 'Deck changed in another session. Reload before changing its owner.', status: 409 };
  }
  const deck = { ...current.deck, ownerUserId: owner.username, owner: owner.displayName, updatedAt: new Date().toISOString() };
  return writeDeck(db, deck, current.revision, current.deck.ownerUserId);
}

export async function deleteDeck(db, playerOrUsername, id, revision) {
  if (!ID.test(id || '') || !REVISION.test(revision || '')) return { error: 'Invalid deck.', status: 400 };
  let username = typeof playerOrUsername === 'string' ? playerOrUsername : playerOrUsername.username;
  if (playerOrUsername?.isAdmin) {
    const current = await db.prepare('SELECT owner_user_id FROM deck_details WHERE id = ?').bind(id).first();
    if (current) username = current.owner_user_id;
  }
  const guard = 'EXISTS (SELECT 1 FROM deck_details WHERE id = ? AND owner_user_id = ? AND revision = ?)';
  const deletionId = crypto.randomUUID();
  const deletedAt = new Date();
  const archived = 'EXISTS (SELECT 1 FROM deleted_decks WHERE id = ? AND deletion_id = ?)';
  const results = await db.batch([
    db.prepare(`INSERT OR IGNORE INTO deleted_decks (id, deletion_id, deleted_at, expires_at, name, owner_user_id, revision, chunk_count)
      SELECT d.id, ?, ?, ?, s.name, d.owner_user_id, d.revision, d.chunk_count
      FROM deck_details d JOIN decks s ON s.id = d.id WHERE d.id = ? AND d.owner_user_id = ? AND d.revision = ?
      AND NOT EXISTS (SELECT 1 FROM game_participants p WHERE lower(p.player) = lower(s.owner)
        AND lower(p.commander) = lower(s.commander_name) AND s.commander_name <> '')`)
      .bind(deletionId, deletedAt.toISOString(), new Date(deletedAt.getTime() + 90 * 86400000).toISOString(), id, username, revision),
    db.prepare(`INSERT INTO deleted_deck_chunks (deletion_id, position, data)
      SELECT ?, position, data FROM deck_detail_chunks WHERE deck_id = ? AND ${archived}`)
      .bind(deletionId, id, id, deletionId),
    db.prepare(`DELETE FROM decks WHERE id = ? AND ${guard}
      AND ${archived}
      AND NOT EXISTS (SELECT 1 FROM game_participants p WHERE lower(p.player) = lower(decks.owner)
        AND lower(p.commander) = lower(decks.commander_name) AND decks.commander_name <> '')`)
      .bind(id, id, username, revision, id, deletionId),
    db.prepare(`DELETE FROM deck_detail_chunks WHERE deck_id = ? AND ${guard}
      AND NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)`).bind(id, id, username, revision, id),
    db.prepare(`DELETE FROM deck_readiness WHERE deck_id = ? AND ${guard}
      AND NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)`).bind(id, id, username, revision, id),
    db.prepare(`DELETE FROM deck_partner_commanders WHERE deck_id = ? AND ${guard}
      AND NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)`).bind(id, id, username, revision, id),
    db.prepare(`DELETE FROM deck_ratings WHERE deck_id = ? AND ${guard}
      AND NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)`).bind(id, id, username, revision, id),
    db.prepare(`DELETE FROM deck_details WHERE id = ? AND owner_user_id = ? AND revision = ?
      AND NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)`).bind(id, username, revision, id),
  ]);
  if ((results[2].meta?.changes ?? results[2].changes ?? 0) !== 1) {
    return { error: 'Deck is read-only, used in a game, missing, or changed in another session.', status: 409 };
  }
  return { ok: true };
}

export async function listDeletedDecks(db, player) {
  const { results } = await db.prepare(`SELECT id, name, owner_user_id, deleted_at, expires_at FROM deleted_decks
    WHERE expires_at > ? AND (? = 1 OR owner_user_id = ?) ORDER BY deleted_at DESC`)
    .bind(new Date().toISOString(), player.isAdmin ? 1 : 0, player.username).all();
  return { decks: results };
}

export async function restoreDeletedDeck(db, player, id) {
  if (!ID.test(id || '')) return { error: 'Invalid deck ID.', status: 400 };
  const rows = await db.prepare(`SELECT d.deletion_id, d.revision, d.owner_user_id, d.chunk_count, c.position, c.data
    FROM deleted_decks d LEFT JOIN deleted_deck_chunks c ON c.deletion_id = d.deletion_id
    WHERE d.id = ? AND d.expires_at > ? ORDER BY c.position`).bind(id, new Date().toISOString()).all();
  if (!rows.results.length) return { error: 'Deleted deck not found or recovery period expired.', status: 404 };
  if (!player.isAdmin && rows.results[0].owner_user_id !== player.username) {
    return { error: 'Only the deck owner or an administrator can restore this deck.', status: 403 };
  }
  const decoded = decodeDeckDetail(rows.results, id);
  if (decoded.error) return decoded;
  const deck = { ...decoded.deck, updatedAt: new Date().toISOString() };
  return writeDeck(db, deck, null, null, { deletionId: rows.results[0].deletion_id, token: crypto.randomUUID() });
}
