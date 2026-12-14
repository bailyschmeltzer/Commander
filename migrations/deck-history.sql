CREATE TABLE IF NOT EXISTS deck_history (
  deck_id TEXT NOT NULL,
  revision TEXT NOT NULL,
  saved_at TEXT NOT NULL,
  name TEXT NOT NULL,
  owner_user_id TEXT NOT NULL,
  chunk_count INTEGER NOT NULL,
  PRIMARY KEY (deck_id, revision)
);

CREATE TABLE IF NOT EXISTS deck_history_chunks (
  deck_id TEXT NOT NULL,
  revision TEXT NOT NULL,
  position INTEGER NOT NULL,
  data TEXT NOT NULL,
  PRIMARY KEY (deck_id, revision, position)
);
