CREATE TABLE IF NOT EXISTS backup_status (
  id INTEGER PRIMARY KEY CHECK (id = 1),
  completed_at TEXT NOT NULL,
  run_id TEXT NOT NULL
);
