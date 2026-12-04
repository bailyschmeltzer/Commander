CREATE TABLE IF NOT EXISTS auth_players (
  name_key TEXT PRIMARY KEY,
  username TEXT NOT NULL UNIQUE,
  display_name TEXT NOT NULL
);
