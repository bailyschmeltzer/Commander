import { decodeDeckDetail } from './deck-detail-codec.mjs';
import { buildDeckRecord, deckReadiness } from './decks-service.mjs';

const PAGE_SIZE = 16;

export async function backfillDeckReadiness(db) {
  const counts = { updated: 0, unavailable: 0, changed: 0 };
  let cursorId = '';
  let cursorPosition = -1;
  let current = [];
  let pending = [];

  async function flush() {
    if (!pending.length) return;
    const statements = [];
    const operations = [];
    for (const rows of pending) {
      const first = rows[0];
      if (!first.revision) {
        counts.unavailable += 1;
        continue;
      }
      if (rows.some((row) => row.revision !== first.revision || row.owner_user_id !== first.owner_user_id
        || row.chunk_count !== first.chunk_count)) {
        counts.changed += 1;
        continue;
      }
      const decoded = decodeDeckDetail(rows, first.id);
      const summary = decoded.error ? null : buildDeckRecord(decoded.deck);
      const status = summary ? deckReadiness(decoded.deck, summary) : 'Validation unavailable';
      const guard = 'EXISTS (SELECT 1 FROM deck_details WHERE id = ? AND revision = ? AND owner_user_id = ? AND chunk_count = ?)';
      if (summary) {
        statements.push(db.prepare(`UPDATE decks SET color_identity = ?, commander_count = ?, total_cards = ?,
          duplicate_count = ?, banned_count = ? WHERE id = ? AND ${guard}`)
          .bind(JSON.stringify(summary.colorIdentity), summary.commanderCount, summary.totalCards,
            summary.duplicateCount, summary.bannedCount, first.id, first.id, first.revision, first.owner_user_id, first.chunk_count));
      }
      statements.push(db.prepare(`INSERT INTO deck_readiness (deck_id, revision, status)
        SELECT ?, ?, ? WHERE ${guard} AND EXISTS (SELECT 1 FROM decks WHERE id = ?)
        ON CONFLICT(deck_id) DO UPDATE SET revision=excluded.revision, status=excluded.status`)
        .bind(first.id, first.revision, status, first.id, first.revision, first.owner_user_id, first.chunk_count, first.id));
      const operation = { index: statements.length - 1, unavailable: Boolean(decoded.error), partnerIndex: null, ratingsIndex: null };
      operations.push(operation);
      if (summary) {
        statements.push(db.prepare(`INSERT INTO deck_partner_commanders (deck_id, revision, commander_name)
          SELECT ?, ?, ? WHERE ${guard} AND EXISTS (SELECT 1 FROM decks WHERE id = ?)
          ON CONFLICT(deck_id) DO UPDATE SET revision=excluded.revision, commander_name=excluded.commander_name`)
          .bind(first.id, first.revision, summary.secondCommanderName, first.id, first.revision,
            first.owner_user_id, first.chunk_count, first.id));
        operation.partnerIndex = statements.length - 1;
        statements.push(db.prepare(`INSERT INTO deck_ratings (deck_id, revision, efficiency, bracket, score)
          SELECT ?, ?, ?, ?, ? WHERE ${guard} AND EXISTS (SELECT 1 FROM decks WHERE id = ?)
          ON CONFLICT(deck_id) DO UPDATE SET revision=excluded.revision, efficiency=excluded.efficiency,
          bracket=excluded.bracket, score=excluded.score`)
          .bind(first.id, first.revision, decoded.deck.efficiency ?? null, decoded.deck.bracket ?? null,
            decoded.deck.score ?? null, first.id, first.revision, first.owner_user_id, first.chunk_count, first.id));
        operation.ratingsIndex = statements.length - 1;
      }
    }
    if (statements.length) {
      const results = await db.batch(statements);
      operations.forEach(({ index, unavailable, partnerIndex, ratingsIndex }) => {
        const changes = (result) => result.meta?.changes ?? result.changes ?? 0;
        if (changes(results[index]) !== 1 || (partnerIndex !== null && changes(results[partnerIndex]) !== 1)
          || (ratingsIndex !== null && changes(results[ratingsIndex]) !== 1)) counts.changed += 1;
        else if (unavailable) counts.unavailable += 1;
        else counts.updated += 1;
      });
    }
    pending = [];
  }

  for (;;) {
    const page = await db.prepare(`SELECT s.id, d.revision, d.owner_user_id, d.chunk_count, c.position, c.data
      FROM decks s LEFT JOIN deck_details d ON d.id = s.id LEFT JOIN deck_detail_chunks c ON c.deck_id = d.id
      WHERE s.id > ? OR (s.id = ? AND COALESCE(c.position, -1) > ?)
      ORDER BY s.id, c.position LIMIT ${PAGE_SIZE}`).bind(cursorId, cursorId, cursorPosition).all();
    if (!page.results.length) break;
    for (const row of page.results) {
      if (current.length && current[0].id !== row.id) {
        pending.push(current);
        current = [];
      }
      current.push(row);
      cursorId = row.id;
      cursorPosition = row.position ?? -1;
    }
    await flush();
  }
  if (current.length) pending.push(current);
  await flush();
  return counts;
}
