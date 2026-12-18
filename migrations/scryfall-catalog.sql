CREATE TABLE IF NOT EXISTS scryfall_cards (
  id TEXT PRIMARY KEY NOT NULL,
  oracle_id TEXT,
  illustration_id TEXT,
  name TEXT NOT NULL,
  lang TEXT,
  set_code TEXT,
  collector_number TEXT,
  data TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS scryfall_cards_name ON scryfall_cards(name COLLATE NOCASE);
CREATE INDEX IF NOT EXISTS scryfall_cards_oracle ON scryfall_cards(oracle_id);
CREATE INDEX IF NOT EXISTS scryfall_cards_illustration ON scryfall_cards(illustration_id);
CREATE INDEX IF NOT EXISTS scryfall_cards_printing ON scryfall_cards(set_code, collector_number, lang);
CREATE INDEX IF NOT EXISTS scryfall_cards_banned ON scryfall_cards(name COLLATE NOCASE)
  WHERE json_extract(data, '$.legalities.commander') = 'banned';

CREATE TABLE IF NOT EXISTS scryfall_prices (
  card_id TEXT PRIMARY KEY NOT NULL REFERENCES scryfall_cards(id) ON DELETE CASCADE,
  data TEXT
);

CREATE TABLE IF NOT EXISTS scryfall_tags (
  id TEXT PRIMARY KEY NOT NULL,
  type TEXT NOT NULL,
  slug TEXT NOT NULL,
  data TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS scryfall_tags_slug ON scryfall_tags(type, slug);

CREATE TABLE IF NOT EXISTS scryfall_taggings (
  tag_id TEXT NOT NULL REFERENCES scryfall_tags(id) ON DELETE CASCADE,
  target_id TEXT,
  data TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS scryfall_taggings_tag ON scryfall_taggings(tag_id);
CREATE INDEX IF NOT EXISTS scryfall_taggings_target ON scryfall_taggings(target_id);

CREATE TABLE IF NOT EXISTS scryfall_rulings (
  oracle_id TEXT NOT NULL,
  data TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS scryfall_rulings_oracle ON scryfall_rulings(oracle_id);

CREATE TABLE IF NOT EXISTS scryfall_lists (
  name TEXT PRIMARY KEY NOT NULL,
  data TEXT NOT NULL,
  refreshed_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS scryfall_import (
  id INTEGER PRIMARY KEY CHECK (id = 1),
  completed_at TEXT NOT NULL,
  counts TEXT NOT NULL,
  snapshots TEXT,
  prices_refreshed_at TEXT NOT NULL,
  prices_snapshot TEXT,
  cards_refreshed_at TEXT,
  cards_snapshot TEXT,
  auxiliary_refreshed_at TEXT,
  auxiliary_snapshots TEXT
);
