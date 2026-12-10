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

async function writeDeck(db, deck, previousRevision, previousOwner) {
  const summary = buildDeckRecord(deck);
  const chunks = splitDeckData(JSON.stringify(deck));
  const revision = crypto.randomUUID();
  const guard = 'EXISTS (SELECT 1 FROM deck_details WHERE id = ? AND revision = ? AND owner_user_id = ?)';
  const initial = previousRevision === null
    ? db.prepare(`INSERT OR IGNORE INTO deck_details (id, owner_user_id, revision, chunk_count)
      SELECT ?, ?, ?, ? WHERE NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)`)
      .bind(deck.id, deck.ownerUserId, revision, chunks.length, deck.id)
    : db.prepare(`UPDATE deck_details SET owner_user_id = ?, revision = ?, chunk_count = ?
      WHERE id = ? AND owner_user_id = ? AND revision = ?`)
      .bind(deck.ownerUserId, revision, chunks.length, deck.id, previousOwner, previousRevision);
  const statements = [
    initial,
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
  ];
  const results = await db.batch(statements);
  if ((results[0].meta?.changes ?? results[0].changes ?? 0) !== 1) {
    return { error: 'Deck is read-only, missing, or changed in another session. Reload before saving.', status: 409 };
  }
  return { deck, revision };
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
    return writeDeck(db, deck, input.revision, owner.username);
  }
  const owner = input.revision === null && player.isAdmin
    ? players.find((entry) => entry.username === input.deck.ownerUserId)
    : input.deck.ownerUserId === player.username ? player : null;
  if (!owner) return { error: 'Only the deck owner can save this deck.', status: 403 };
  const deck = { ...input.deck, ownerUserId: owner.username, owner: owner.displayName, updatedAt: new Date().toISOString() };
  return writeDeck(db, deck, input.revision, player.username);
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
  const results = await db.batch([
    db.prepare(`DELETE FROM decks WHERE id = ? AND ${guard}
      AND NOT EXISTS (SELECT 1 FROM game_participants p WHERE lower(p.player) = lower(decks.owner)
        AND lower(p.commander) = lower(decks.commander_name) AND decks.commander_name <> '')`)
      .bind(id, id, username, revision),
    db.prepare(`DELETE FROM deck_detail_chunks WHERE deck_id = ? AND ${guard}
      AND NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)`).bind(id, id, username, revision, id),
    db.prepare(`DELETE FROM deck_readiness WHERE deck_id = ? AND ${guard}
      AND NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)`).bind(id, id, username, revision, id),
    db.prepare(`DELETE FROM deck_partner_commanders WHERE deck_id = ? AND ${guard}
      AND NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)`).bind(id, id, username, revision, id),
    db.prepare(`DELETE FROM deck_details WHERE id = ? AND owner_user_id = ? AND revision = ?
      AND NOT EXISTS (SELECT 1 FROM decks WHERE id = ?)`).bind(id, username, revision, id),
  ]);
  if ((results[0].meta?.changes ?? results[0].changes ?? 0) !== 1) {
    return { error: 'Deck is read-only, used in a game, missing, or changed in another session.', status: 409 };
  }
  return { ok: true };
}
