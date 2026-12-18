import { mapCommanderCard, normalizeKeywordCatalog } from './commanders-service.mjs';
import { mapDeckCard, mapRecommendationCard } from './deck-cards-service.mjs';
import { mapDraftSets } from './drafts-service.mjs';

const LIST_TTL_MS = 24 * 60 * 60 * 1000;
const SUPPLEMENTAL_LISTS = ['sets', 'keyword-abilities', 'keyword-actions', 'ability-words'];

async function rows(db, sql, ...values) {
  const result = await db.prepare(sql).bind(...values).all();
  if (!result || result.success === false || !Array.isArray(result.results)) {
    throw new Error('Scryfall catalog query returned an invalid result.');
  }
  return result.results;
}

function cardFromRow(row) {
  return JSON.parse(row.data);
}

export async function catalogListStatus(db) {
  const table = await rows(db, `SELECT name FROM sqlite_master
    WHERE type = 'table' AND name = 'scryfall_lists'`);
  if (!table.length) return null;
  const found = await rows(db, `SELECT name, refreshed_at FROM scryfall_lists
    WHERE name IN (?, ?, ?, ?)`, ...SUPPLEMENTAL_LISTS);
  if (found.length !== SUPPLEMENTAL_LISTS.length) return null;
  if (found.some((entry) => !Number.isFinite(Date.parse(entry.refreshed_at)))) {
    throw new Error('Catalog list has an invalid refresh time.');
  }
  return found.reduce((oldest, entry) =>
    Date.parse(entry.refreshed_at) < Date.parse(oldest) ? entry.refreshed_at : oldest, found[0].refreshed_at);
}

async function catalogLists(db, names, now) {
  const table = await rows(db, `SELECT name FROM sqlite_master
    WHERE type = 'table' AND name = 'scryfall_lists'`);
  if (!table.length) return null;
  const placeholders = names.map(() => '?').join(', ');
  const found = await rows(db, `SELECT name, data, refreshed_at FROM scryfall_lists
    WHERE name IN (${placeholders})`, ...names);
  if (found.length !== names.length) return null;
  const lists = new Map();
  for (const entry of found) {
    const refreshed = Date.parse(entry.refreshed_at);
    if (!Number.isFinite(refreshed)) throw new Error('Catalog list has an invalid refresh time.');
    if (refreshed > now || now - refreshed >= LIST_TTL_MS) return null;
    const data = JSON.parse(entry.data);
    if (!Array.isArray(data) || !data.length) throw new Error('Catalog list contains invalid data.');
    lists.set(entry.name, data);
  }
  return lists;
}

export async function catalogKeywordCatalog(db, now = Date.now()) {
  const names = ['keyword-abilities', 'keyword-actions', 'ability-words'];
  const lists = await catalogLists(db, names, now);
  if (!lists) return null;
  if (names.some((name) => lists.get(name).some((item) => typeof item !== 'string' || !item.trim()))) {
    throw new Error('Catalog keyword list contains invalid entries.');
  }
  return {
    keywordAbilities: normalizeKeywordCatalog(lists.get(names[0])),
    keywordActions: normalizeKeywordCatalog(lists.get(names[1])),
    abilityWords: normalizeKeywordCatalog(lists.get(names[2])),
  };
}

export async function catalogDraftSets(db, now = Date.now()) {
  const lists = await catalogLists(db, ['sets'], now);
  return lists ? mapDraftSets(lists.get('sets'), now) : null;
}

async function cardsByName(db, names) {
  const found = [];
  for (let offset = 0; offset < names.length; offset += 20) {
    const chunk = names.slice(offset, offset + 20);
    const placeholders = chunk.map(() => '?').join(', ');
    found.push(...await rows(db, `SELECT name, data FROM (
      SELECT c.name, c.data,
        ROW_NUMBER() OVER (PARTITION BY c.name COLLATE NOCASE
          ORDER BY c.lang = 'en' DESC, json_extract(c.data, '$.released_at') DESC, c.id) AS position
      FROM scryfall_cards c WHERE c.name COLLATE NOCASE IN (${placeholders})
    ) WHERE position = 1`, ...chunk));
  }
  const byName = new Map();
  found.forEach((row) => {
    const key = row.name.toLocaleLowerCase();
    if (!byName.has(key)) byName.set(key, cardFromRow(row));
  });
  return byName;
}

export async function catalogDeckCard(db, name) {
  const query = String(name || '').trim().slice(0, 200);
  if (!query) return null;
  const found = await cardsByName(db, [query]);
  const card = found.get(query.toLocaleLowerCase());
  return card ? { card: mapDeckCard(card) } : null;
}

export async function catalogCardName(db, name) {
  const query = String(name || '').trim().slice(0, 200);
  if (!query) return null;
  const found = await cardsByName(db, [query]);
  const card = found.get(query.toLocaleLowerCase());
  return card ? { name: card.name, suggestion: '' } : null;
}

export async function catalogTokenCard(db, name) {
  const query = String(name || '').trim().slice(0, 200);
  if (!query) return null;
  const found = await rows(db, `SELECT data FROM scryfall_cards
    WHERE name = ? COLLATE NOCASE
      AND instr(lower(coalesce(json_extract(data, '$.type_line'), '')), 'token') > 0
    ORDER BY lang = 'en' DESC, json_extract(data, '$.released_at') DESC, id LIMIT 1`, query);
  return found.length ? { card: mapDeckCard(cardFromRow(found[0])) } : null;
}

export async function catalogCommanderBanList(db) {
  const found = await rows(db, `SELECT c.data FROM scryfall_cards c
    JOIN scryfall_import i ON i.id = 1
    WHERE json_extract(c.data, '$.legalities.commander') = 'banned'
    ORDER BY c.name COLLATE NOCASE`);
  if (!found.length) return null;
  const names = new Set();
  for (const entry of found) {
    const card = cardFromRow(entry);
    if (typeof card.name !== 'string' || !card.name.trim()) {
      throw new Error('Catalog contains a banned card without a name.');
    }
    names.add(card.name.trim());
    for (const face of Array.isArray(card.card_faces) ? card.card_faces : []) {
      if (typeof face.name === 'string' && face.name.trim()) names.add(face.name.trim());
    }
  }
  return { names: [...names] };
}

export async function catalogFlickerRecommendations(db, { category, identity, page, filters }) {
  const { maxPrice, cardType, minManaValue, maxManaValue, rarity, excludeGameChangers,
    sort, subtype, ability, commanderThemes } = filters;
  if (category !== 'custom' || !/^(blink|flicker)$/i.test(ability?.trim() || '') ||
      [maxPrice, cardType, subtype, commanderThemes]
        .some((value) => value !== null) || (sort !== null && sort !== 'edhrec')) return null;

  const available = await rows(db, `SELECT t.id FROM scryfall_tags t
    JOIN scryfall_import i ON i.id = 1
    WHERE t.type = 'oracle' AND t.slug = ? LIMIT 1`, 'flicker');
  if (!available.length) return null;
  const matches = await rows(db, `WITH RECURSIVE descendants(id) AS (
      SELECT id FROM scryfall_tags WHERE type = 'oracle' AND slug = ?
      UNION
      SELECT child.value FROM descendants d
        JOIN scryfall_tags t ON t.id = d.id, json_each(t.data, '$.child_ids') child
    ), tagged AS (
      SELECT DISTINCT target_id FROM scryfall_taggings WHERE tag_id IN (SELECT id FROM descendants)
    ), tagged_cards AS (
      SELECT c.id FROM tagged JOIN scryfall_cards c ON c.oracle_id = tagged.target_id
      UNION
      SELECT c.id FROM scryfall_cards c
      WHERE c.oracle_id IS NULL AND EXISTS (
        SELECT 1 FROM json_each(c.data, '$.card_faces') face
        WHERE json_extract(face.value, '$.oracle_id') IN (SELECT target_id FROM tagged)
      )
    ), eligible AS (
      SELECT c.name, c.data, p.card_id AS price_id, p.data AS prices,
        json_extract(c.data, '$.edhrec_rank') AS rank,
        ROW_NUMBER() OVER (PARTITION BY coalesce(c.oracle_id, json_extract(c.data, '$.card_faces[0].oracle_id'), 'name:' || c.name)
          ORDER BY c.oracle_id IS NOT NULL DESC, json_extract(c.data, '$.released_at') DESC, c.id) AS position
      FROM tagged_cards JOIN scryfall_cards c ON c.id = tagged_cards.id
      LEFT JOIN scryfall_prices p ON p.card_id = c.id
      WHERE c.lang = 'en' AND json_extract(c.data, '$.legalities.commander') = 'legal'
        AND EXISTS (SELECT 1 FROM json_each(c.data, '$.games') WHERE value = 'paper')
        AND NOT EXISTS (SELECT 1 FROM json_each(c.data, '$.color_identity')
          WHERE instr(?, value) = 0)
        AND (? IS NULL OR coalesce(json_extract(c.data, '$.cmc'), json_extract(c.data, '$.card_faces[0].cmc')) >= CAST(? AS REAL))
        AND (? IS NULL OR coalesce(json_extract(c.data, '$.cmc'), json_extract(c.data, '$.card_faces[0].cmc')) <= CAST(? AS REAL))
        AND (? IS NULL OR json_extract(c.data, '$.rarity') = ?)
        AND (? = 0 OR coalesce(json_extract(c.data, '$.game_changer'), 0) <> 1)
    )
    SELECT data, price_id, prices FROM eligible WHERE position = 1
    ORDER BY rank IS NULL, rank, name COLLATE NOCASE LIMIT ? OFFSET ?`,
  'flicker', identity === 'c' ? '' : identity.toUpperCase(),
  minManaValue, minManaValue, maxManaValue, maxManaValue, rarity, rarity, excludeGameChangers ? 1 : 0,
  176, (page - 1) * 175);
  const cards = matches.slice(0, 175).map((entry) => {
    if (!entry.price_id) throw new Error('Catalog printing is missing its price record.');
    const raw = cardFromRow(entry);
    return mapRecommendationCard({ ...raw, prices: entry.prices === null ? null : JSON.parse(entry.prices) });
  }).filter((card) => !card.isToken);
  return { cards, hasMore: matches.length > 175 && page < 20 };
}

export async function catalogDeckCollection(db, names) {
  if (!Array.isArray(names) || names.length > 500 ||
      names.some((name) => typeof name !== 'string' || !name.trim() || name.length > 200)) return null;
  const uniqueNames = [...new Set(names.map((name) => name.trim()))];
  if (!uniqueNames.length) return { cards: [], missing: [] };
  const found = await cardsByName(db, uniqueNames);
  const cards = [];
  const missing = [];
  uniqueNames.forEach((name) => {
    const card = found.get(name.toLocaleLowerCase());
    if (card) cards.push(mapDeckCard(card));
    else missing.push(name);
  });
  return { cards, missing };
}

export async function catalogDeckArts(db, name, oracleId) {
  const id = String(oracleId || '').trim();
  const query = String(name || '').trim().slice(0, 200);
  if (!query && !/^[a-f0-9-]{36}$/i.test(id)) return null;
  const found = /^[a-f0-9-]{36}$/i.test(id)
    ? await rows(db, `SELECT c.name, c.data, c.lang, c.id
        FROM scryfall_cards c
        WHERE c.oracle_id = ?
        ORDER BY json_extract(c.data, '$.released_at') DESC, c.id`, id)
    : await rows(db, `SELECT c.name, c.data, c.lang, c.id
        FROM scryfall_cards c
        WHERE c.name = ? COLLATE NOCASE
        ORDER BY c.lang = 'en' DESC, json_extract(c.data, '$.released_at') DESC, c.id`, query);
  return { prints: found.map((row) => mapDeckCard(cardFromRow(row))) };
}

export async function catalogCardRulings(db, name) {
  const query = String(name || '').trim().slice(0, 200);
  if (!query) return null;
  const found = await cardsByName(db, [query]);
  const card = found.get(query.toLocaleLowerCase());
  if (!card) return null;
  const oracleId = typeof card.oracle_id === 'string' ? card.oracle_id : '';
  const rulings = oracleId ? await rows(db, `SELECT data FROM scryfall_rulings
    WHERE oracle_id = ? ORDER BY json_extract(data, '$.published_at'), rowid`, oracleId) : [];
  return {
    card: mapCommanderCard(card),
    rulings: rulings.map((entry) => {
      const ruling = JSON.parse(entry.data);
      return { publishedAt: String(ruling.published_at || ''), comment: String(ruling.comment || '') };
    }),
  };
}
