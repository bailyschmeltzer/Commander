CREATE TABLE IF NOT EXISTS deleted_games (
  id TEXT PRIMARY KEY,
  deletion_id TEXT NOT NULL UNIQUE,
  deleted_at TEXT NOT NULL,
  expires_at TEXT NOT NULL,
  date TEXT NOT NULL,
  winner TEXT NOT NULL,
  player_count INTEGER NOT NULL,
  total_kills INTEGER NOT NULL,
  view TEXT NOT NULL,
  raw TEXT NOT NULL,
  restore_token TEXT
);

CREATE TABLE IF NOT EXISTS deleted_decks (
  id TEXT PRIMARY KEY,
  deletion_id TEXT NOT NULL UNIQUE,
  deleted_at TEXT NOT NULL,
  expires_at TEXT NOT NULL,
  name TEXT NOT NULL,
  owner_user_id TEXT NOT NULL,
  revision TEXT NOT NULL,
  chunk_count INTEGER NOT NULL,
  restore_token TEXT
);

CREATE TABLE IF NOT EXISTS deleted_deck_chunks (
  deletion_id TEXT NOT NULL,
  position INTEGER NOT NULL,
  data TEXT NOT NULL,
  PRIMARY KEY (deletion_id, position)
);
