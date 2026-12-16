CREATE TABLE IF NOT EXISTS deck_ratings (
  deck_id TEXT PRIMARY KEY,
  revision TEXT NOT NULL,
  efficiency REAL,
  bracket INTEGER,
  score INTEGER
);
