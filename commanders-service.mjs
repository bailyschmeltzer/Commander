const SCRYFALL = 'https://api.scryfall.com';
const PAGE_SIZE = 175;
const KEYWORD_CATALOGS = ['keyword-abilities', 'keyword-actions', 'ability-words'];
const KEYWORD_TTL_MS = 24 * 60 * 60 * 1000;
const COLOR_ORDER = ['w', 'u', 'b', 'r', 'g'];

let keywordCache = null;

const text = (value) => String(value ?? '').trim();

export class ScryfallError extends Error {
  constructor(message, upstreamStatus = null) {
    super(message);
    this.upstreamStatus = upstreamStatus;
  }
}

export function normalizeIdentity(identity) {
  const value = text(identity).toLowerCase();
  if (value === 'c') return 'c';
  const ordered = COLOR_ORDER.filter((symbol) => value.includes(symbol));
  return ordered.length && ordered.length === value.length ? ordered.join('') : '';
}

export function normalizeKeywords(keywords) {
  const values = Array.isArray(keywords) ? keywords : text(keywords).split(',');
  return [...new Set(values.map((value) => text(value).replace(/\s+/g, ' ')).filter(Boolean))];
}

export function buildSearchQuery({ identity = '', keywords = [] } = {}) {
  const colors = normalizeIdentity(identity);
  const terms = normalizeKeywords(keywords).map((keyword) => `fo:"${keyword.replace(/"/g, '\\"')}"`);
  return ['game:paper', 'is:commander', colors && `id=${colors}`, ...terms].filter(Boolean).join(' ');
}

function image(card, size) {
  const face = card?.image_uris?.[size] ? card : (card?.card_faces || []).find((entry) => entry?.image_uris?.[size]);
  return text(face?.image_uris?.[size]);
}

function mapFace(face) {
  return {
    name: text(face?.name),
    manaCost: text(face?.mana_cost),
    typeLine: text(face?.type_line),
    oracleText: text(face?.oracle_text),
    imageUri: text(face?.image_uris?.normal),
    imageLargeUri: text(face?.image_uris?.large),
    imagePngUri: text(face?.image_uris?.png),
    power: text(face?.power),
    toughness: text(face?.toughness),
    loyalty: text(face?.loyalty),
    defense: text(face?.defense),
  };
}

export function mapCommanderCard(card) {
  return {
    name: text(card?.name),
    manaCost: text(card?.mana_cost),
    typeLine: text(card?.type_line),
    colorIdentity: Array.isArray(card?.color_identity) ? card.color_identity : [],
    oracleText: text(card?.oracle_text),
    power: text(card?.power),
    toughness: text(card?.toughness),
    loyalty: text(card?.loyalty),
    defense: text(card?.defense),
    cardFaces: (Array.isArray(card?.card_faces) ? card.card_faces : []).map(mapFace)
      .filter((face) => face.name || face.oracleText || face.typeLine),
    scryfallUri: text(card?.scryfall_uri),
    setName: text(card?.set_name),
    releasedAt: text(card?.released_at),
    imageUri: image(card, 'normal'),
    imageLargeUri: image(card, 'large'),
    imagePngUri: image(card, 'png'),
  };
}

export async function scryfallJson(fetchImpl, url, options = {}) {
  let response;
  try {
    response = await fetchImpl(url, {
      ...options,
      headers: {
        Accept: 'application/json;q=0.9,*/*;q=0.8',
        'User-Agent': 'CommanderTracker/1.0 (+https://github.com/bailyschmeltzer/Commander)',
        ...options.headers,
      },
    });
  } catch {
    throw new ScryfallError('Unable to reach Scryfall.');
  }
  if (response.status === 404) return null;
  if (!response.ok) {
    const message = response.status === 429
      ? 'Scryfall is rate-limiting requests. Wait 30 seconds before trying again.'
      : `Scryfall request failed (${response.status}).`;
    throw new ScryfallError(message, response.status);
  }
  return response.json();
}

function searchUrl(query, page) {
  const url = new URL(`${SCRYFALL}/cards/search`);
  url.searchParams.set('q', query);
  url.searchParams.set('order', 'edhrec');
  url.searchParams.set('unique', 'cards');
  url.searchParams.set('page', String(page));
  return url.toString();
}

export async function autocompleteCardNames(query, fetchImpl = fetch) {
  const q = text(query).slice(0, 100);
  if (q.length < 2) return { names: [] };
  const body = await scryfallJson(fetchImpl, `${SCRYFALL}/cards/autocomplete?${new URLSearchParams({ q })}`);
  return { names: (Array.isArray(body?.data) ? body.data : []).map(text).filter(Boolean).slice(0, 20) };
}

export async function fetchCardRulings(name, fetchImpl = fetch) {
  const query = text(name).slice(0, 200);
  if (!query) return { card: null, rulings: [] };
  const named = (mode) => scryfallJson(fetchImpl, `${SCRYFALL}/cards/named?${new URLSearchParams({ [mode]: query })}`);
  const raw = (await named('exact')) || (await named('fuzzy'));
  if (!raw?.id) return { card: null, rulings: [] };
  const rulings = await scryfallJson(fetchImpl, `${SCRYFALL}/cards/${encodeURIComponent(raw.id)}/rulings`);
  return {
    card: mapCommanderCard(raw),
    rulings: (Array.isArray(rulings?.data) ? rulings.data : []).map((entry) => ({ publishedAt: text(entry.published_at), comment: text(entry.comment) })),
  };
}

export async function lookupCardName(name, fetchImpl = fetch) {
  const query = text(name).slice(0, 200);
  if (!query) return { name: '', suggestion: '' };
  for (const mode of ['exact', 'fuzzy']) {
    const url = new URL(`${SCRYFALL}/cards/named`);
    url.searchParams.set(mode, query);
    const card = await scryfallJson(fetchImpl, url.toString());
    if (card?.object === 'card' && text(card.name)) {
      return mode === 'exact' ? { name: text(card.name), suggestion: '' } : { name: '', suggestion: text(card.name) };
    }
  }
  return { name: '', suggestion: '' };
}

export async function fetchCommanderSelection({ mode, identity, keywords }, fetchImpl = fetch, random = Math.random) {
  const useKeywords = mode === 'keywords' || mode === 'both';
  const query = buildSearchQuery({ identity, keywords: useKeywords ? keywords : [] });
  if (useKeywords && !normalizeKeywords(keywords).length) throw new ScryfallError('At least one keyword is required.');
  if (!useKeywords && !normalizeIdentity(identity)) throw new ScryfallError('Choose a color identity.');

  const first = await scryfallJson(fetchImpl, searchUrl(query, 1));
  const totalCards = Number(first?.total_cards) || 0;
  let candidates = Array.isArray(first?.data) ? first.data : [];
  if (!candidates.length) return { totalCards, card: null };

  const totalPages = Math.ceil(totalCards / PAGE_SIZE);
  if (totalPages > 1 && random() > 0.5) {
    const page = 2 + Math.floor(random() * (totalPages - 1));
    try {
      const extra = await scryfallJson(fetchImpl, searchUrl(query, page));
      if (Array.isArray(extra?.data) && extra.data.length) candidates = extra.data;
    } catch {
      // Fall back to the first page of results.
    }
  }
  const raw = candidates[Math.floor(random() * candidates.length)];
  return { totalCards, card: mapCommanderCard(raw), source: 'network' };
}

export async function fetchKeywordCatalog(fetchImpl = fetch, now = Date.now()) {
  if (keywordCache && now - keywordCache.storedAt < KEYWORD_TTL_MS) return keywordCache.value;
  const load = async (catalog) => {
    const body = await scryfallJson(fetchImpl, `${SCRYFALL}/catalog/${catalog}`);
    return normalizeKeywordCatalog(body?.data);
  };
  const [keywordAbilities, keywordActions, abilityWords] = await Promise.all(KEYWORD_CATALOGS.map(load));
  const value = { keywordAbilities, keywordActions, abilityWords };
  keywordCache = { storedAt: now, value };
  return value;
}

export function normalizeKeywordCatalog(data) {
  return [...new Set((Array.isArray(data) ? data : []).map(text).filter(Boolean))].sort((a, b) => a.localeCompare(b));
}

export function extractKeywordReminders(oracleText, keywordName) {
  const source = String(oracleText || '');
  const lower = source.toLowerCase();
  const name = String(keywordName || '').replace(/\s+/g, ' ').trim().toLowerCase();
  const reminders = [];
  let from = 0;
  while (name) {
    const index = lower.indexOf(name, from);
    if (index < 0) break;
    from = index + name.length;
    if (/[a-z0-9]/i.test(lower[index - 1] || ' ') || /[a-z0-9]/i.test(lower[from] || ' ')) continue;
    const open = source.indexOf('(', from);
    if (open < 0 || open - from > 120) continue;
    const qualifier = source.slice(from, open);
    if (/\n|[()]/.test(qualifier) || !/^[\s\w{}+,'’.:—–-]*$/.test(qualifier)) continue;
    const period = qualifier.indexOf('.');
    if (period >= 0 && qualifier.slice(period + 1).trim()) continue;
    let depth = 1;
    let end = open + 1;
    while (end < source.length && depth > 0) {
      if (source[end] === '(') depth += 1;
      if (source[end] === ')') depth -= 1;
      end += 1;
    }
    if (depth === 0) {
      const reminder = source.slice(open + 1, end - 1).replace(/\s+/g, ' ').trim();
      if (reminder) reminders.push(reminder);
    }
  }
  return reminders;
}

const reminderCache = new Map();

export async function fetchKeywordReminder(name, fetchImpl = fetch, now = Date.now()) {
  const keyword = text(name).replace(/\s+/g, ' ');
  if (!keyword || keyword.length > 60) return { reminder: '' };
  const key = keyword.toLowerCase();
  const cached = reminderCache.get(key);
  if (cached && now - cached.storedAt < KEYWORD_TTL_MS) return cached.value;
  const query = new URLSearchParams({ q: `oracle:"${keyword.replace(/\\/g, '\\\\').replace(/"/g, '\\"')}"`, order: 'edhrec', unique: 'cards' });
  const body = await scryfallJson(fetchImpl, `${SCRYFALL}/cards/search?${query}`);
  const counts = new Map();
  for (const card of Array.isArray(body?.data) ? body.data : []) {
    const texts = [card.oracle_text, ...(Array.isArray(card.card_faces) ? card.card_faces.map((face) => face.oracle_text) : [])];
    texts.flatMap((entry) => extractKeywordReminders(entry, keyword)).forEach((reminder) => counts.set(reminder, (counts.get(reminder) || 0) + 1));
  }
  const reminder = [...counts.entries()].sort((a, b) => b[1] - a[1] || b[0].length - a[0].length)[0]?.[0] || '';
  const value = { reminder };
  reminderCache.set(key, { storedAt: now, value });
  return value;
}

export function resetKeywordCache() {
  keywordCache = null;
}
