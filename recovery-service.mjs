export async function purgeExpiredRecovery(db, now = new Date().toISOString()) {
  await db.batch([
    db.prepare(`DELETE FROM deleted_deck_chunks WHERE deletion_id IN
      (SELECT deletion_id FROM deleted_decks WHERE expires_at <= ?)`).bind(now),
    db.prepare(`DELETE FROM deck_history_chunks WHERE deck_id IN
      (SELECT id FROM deleted_decks WHERE expires_at <= ? AND NOT EXISTS (SELECT 1 FROM decks WHERE decks.id = deleted_decks.id))`).bind(now),
    db.prepare(`DELETE FROM deck_history WHERE deck_id IN
      (SELECT id FROM deleted_decks WHERE expires_at <= ? AND NOT EXISTS (SELECT 1 FROM decks WHERE decks.id = deleted_decks.id))`).bind(now),
    db.prepare('DELETE FROM deleted_decks WHERE expires_at <= ?').bind(now),
    db.prepare('DELETE FROM deleted_games WHERE expires_at <= ?').bind(now),
  ]);
}
