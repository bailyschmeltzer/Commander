CREATE TABLE IF NOT EXISTS games (
  id TEXT PRIMARY KEY,
  date TEXT NOT NULL,
  winner TEXT NOT NULL,
  player_count INTEGER NOT NULL,
  total_kills INTEGER NOT NULL,
  view TEXT NOT NULL,
  raw TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS games_date ON games (date DESC, id);

CREATE TABLE IF NOT EXISTS game_participants (
  game_id TEXT NOT NULL REFERENCES games(id) ON DELETE CASCADE,
  position INTEGER NOT NULL,
  player TEXT NOT NULL,
  commander TEXT NOT NULL,
  PRIMARY KEY (game_id, position)
);

CREATE INDEX IF NOT EXISTS game_participants_player ON game_participants (player);
CREATE INDEX IF NOT EXISTS game_participants_commander ON game_participants (commander);

CREATE TABLE IF NOT EXISTS commander_power (
  commander_key TEXT PRIMARY KEY,
  commander TEXT NOT NULL,
  power REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS decks (
  id TEXT PRIMARY KEY,
  name TEXT NOT NULL,
  owner TEXT NOT NULL,
  commander_name TEXT NOT NULL,
  commander_oracle_id TEXT NOT NULL,
  color_identity TEXT NOT NULL,
  power_level REAL,
  in_rotation INTEGER NOT NULL,
  updated_at TEXT NOT NULL,
  commander_count INTEGER NOT NULL,
  total_cards INTEGER NOT NULL,
  duplicate_count INTEGER NOT NULL,
  banned_count INTEGER NOT NULL
);

CREATE TABLE IF NOT EXISTS records (
  id TEXT PRIMARY KEY,
  title TEXT NOT NULL,
  unit TEXT NOT NULL,
  value TEXT NOT NULL,
  holder TEXT NOT NULL,
  commander TEXT NOT NULL,
  date TEXT NOT NULL,
  notes TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS draft_results (
  id TEXT PRIMARY KEY,
  date TEXT NOT NULL,
  player TEXT NOT NULL,
  set_code TEXT NOT NULL,
  set_name TEXT NOT NULL,
  wins INTEGER NOT NULL,
  losses INTEGER NOT NULL,
  ties INTEGER NOT NULL,
  placement INTEGER NOT NULL,
  colors TEXT NOT NULL
);
