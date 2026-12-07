CREATE TABLE IF NOT EXISTS deck_partner_commanders (
  deck_id TEXT PRIMARY KEY,
  revision TEXT NOT NULL,
  commander_name TEXT NOT NULL
);
