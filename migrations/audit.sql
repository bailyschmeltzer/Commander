CREATE TABLE IF NOT EXISTS audit_events (
  id TEXT PRIMARY KEY,
  occurred_at TEXT NOT NULL,
  result TEXT NOT NULL CHECK (result IN ('success', 'failed')),
  action TEXT NOT NULL,
  actor TEXT NOT NULL,
  source TEXT NOT NULL,
  entity_id TEXT NOT NULL DEFAULT '',
  detail TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS audit_events_occurred_at ON audit_events (occurred_at DESC, id DESC);

CREATE TABLE IF NOT EXISTS audit_event_details (
  event_id TEXT PRIMARY KEY REFERENCES audit_events(id) ON DELETE CASCADE,
  context TEXT NOT NULL
);
