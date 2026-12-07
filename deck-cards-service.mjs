import { mapCommanderCard, ScryfallError, scryfallJson } from './commanders-service.mjs';

const SCRYFALL = 'https://api.scryfall.com';
const text = (value) => String(value || '').trim();

export function mapDeckCard(card) {
  if (!Array.isArray(card?.color_identity) || card.color_identity.some((color) => !['W', 'U', 'B', 'R', 'G'].includes(color))) {
    throw new ScryfallError('Scryfall did not provide a valid card color identity.');
  }
  return {
    ...mapCommanderCard(card),
    id: text(card.id),
    oracleId: text(card.oracle_id),
    isBanned: card.legalities?.commander === 'banned',
    isCommanderLegal: card.legalities?.commander === 'legal',
    isGameChanger: Boolean(card.game_changer),
    isToken: /\btoken\b/i.test(text(card.type_line)) || ['token', 'double_faced_token'].includes(card.layout),
    set: text(card.set),
    collectorNumber: text(card.collector_number),
    lang: text(card.lang),
  };
}

function search(query, options = {}) {
  return `${SCRYFALL}/cards/search?${new URLSearchParams({ q: query, ...options })}`;
}

function quoted(value) {
  return text(value).slice(0, 200).replace(/\\/g, '\\\\').replace(/"/g, '\\"');
}

export async function fetchDeckCard(name, { token = false } = {}, fetchImpl = fetch) {
  const query = text(name).slice(0, 200);
  if (!query) return { card: null };
  const url = token
    ? search(`t:token !"${quoted(query)}"`)
    : `${SCRYFALL}/cards/named?${new URLSearchParams({ exact: query })}`;
  const result = await scryfallJson(fetchImpl, url);
  const card = token ? result?.data?.[0] : result;
  return { card: card ? mapDeckCard(card) : null };
}

export async function searchDeckTokens(query, fetchImpl = fetch) {
  if (text(query).length < 3) return { names: [] };
  const result = await scryfallJson(fetchImpl, search(`t:token "${quoted(query)}"`, { unique: 'cards' }));
  return { names: [...new Set((result?.data || []).map((card) => text(card.name)).filter(Boolean))] };
}

const RECOMMENDATION_QUERIES = Object.freeze({
  lands: 't:land -t:basic',
  ramp: '-t:land (o:"add {" or (o:"search your library" o:"land" o:"battlefield"))',
  draw: '(o:"draw a card" or o:"draw two cards" or o:"draw cards")',
  removal: '(o:"destroy target" or o:"exile target")',
  curve: '-t:land mv<=2',
});

export async function searchDeckRecommendations(category, identity, page, filters = {}, fetchImpl = fetch) {
  if (!Object.hasOwn(RECOMMENDATION_QUERIES, category) || !/^(?:c|w?u?b?r?g?)$/.test(identity || '') || !identity) {
    return { error: 'Invalid recommendation category or color identity.' };
  }
  const pageNumber = Number(page);
  if (!Number.isInteger(pageNumber) || pageNumber < 1 || pageNumber > 20) {
    return { error: 'Invalid recommendation page.' };
  }
  const { maxPrice = null, cardType = null, minManaValue = null, maxManaValue = null,
    rarity = null, excludeGameChangers = null, sort = null } = filters;
  if (maxPrice !== null && (typeof maxPrice !== 'string' || !/^\d{1,6}(?:\.\d{1,2})?$/.test(maxPrice))) {
    return { error: 'Enter a valid maximum USD price from 0 to 999999.99, with at most two decimal places.' };
  }
  const manaPattern = /^\d{1,3}(?:\.\d{1,2})?$/;
  if ([minManaValue, maxManaValue].some((value) => value !== null && (typeof value !== 'string' || !manaPattern.test(value)))
    || (minManaValue !== null && maxManaValue !== null && Number(minManaValue) > Number(maxManaValue))) {
    return { error: 'Enter valid mana values from 0 to 999.99; the minimum cannot exceed the maximum.' };
  }
  if ((cardType !== null && !['artifact', 'battle', 'creature', 'enchantment', 'instant', 'land', 'planeswalker', 'sorcery'].includes(cardType))
    || (rarity !== null && !['common', 'uncommon', 'rare', 'mythic', 'special', 'bonus'].includes(rarity))
    || (excludeGameChangers !== null && excludeGameChangers !== '1')
    || (sort !== null && !['edhrec', 'usd'].includes(sort))) {
    return { error: 'Invalid recommendation filter or sort order.' };
  }
  const query = [
    `game:paper f:commander id<=${identity} ${RECOMMENDATION_QUERIES[category]}`,
    cardType && `t:${cardType}`,
    minManaValue !== null && `mv>=${minManaValue}`,
    maxManaValue !== null && `mv<=${maxManaValue}`,
    rarity && `r:${rarity}`,
    excludeGameChangers && '-is:gamechanger',
    (maxPrice !== null || sort === 'usd') && 'is:nonfoil',
    maxPrice !== null && `usd<=${maxPrice}`,
    (maxPrice !== null || sort === 'usd') && 'prefer:usd-low',
  ].filter(Boolean).join(' ');
  const options = { unique: 'cards', order: sort || 'edhrec', page: String(pageNumber) };
  if (sort === 'usd') options.dir = 'asc';
  const result = await scryfallJson(fetchImpl, search(query, options));
  if (!result) return { cards: [], hasMore: false };
  if (!Array.isArray(result.data) || typeof result.has_more !== 'boolean') {
    throw new ScryfallError('Invalid Scryfall recommendation response.');
  }
  const colors = new Set(identity.toUpperCase().replace('C', ''));
  const cards = result.data.map((raw) => ({
    ...mapDeckCard(raw),
    priceUsd: typeof raw.prices?.usd === 'string' && /^\d+(?:\.\d{1,2})?$/.test(raw.prices.usd) && Number.isFinite(Number(raw.prices.usd))
      ? raw.prices.usd : null,
  })).filter((card) =>
    card.isCommanderLegal && !card.isBanned && !card.isToken && card.colorIdentity.every((color) => colors.has(color))
    && (!excludeGameChangers || !card.isGameChanger)
    && (sort !== 'usd' || card.priceUsd !== null)
    && (maxPrice === null || (card.priceUsd !== null && Number(card.priceUsd) <= Number(maxPrice))));
  return { cards, hasMore: result.has_more && pageNumber < 20 };
}

export async function fetchDeckArts(name, oracleId, fetchImpl = fetch) {
  const id = text(oracleId);
  const query = /^[a-f0-9-]{36}$/i.test(id) ? `oracleid:${id}` : `!"${quoted(name)}"`;
  if (!text(name) && !id) return { prints: [] };
  const prints = [];
  let page = 1;
  for (;;) {
    if (page > 1) await new Promise((resolve) => setTimeout(resolve, 500));
    const result = await scryfallJson(fetchImpl, search(query, { unique: 'prints', page: String(page) }));
    prints.push(...(result?.data || []).map(mapDeckCard));
    if (!result?.has_more) break;
    page += 1;
    if (page > 20) return { error: 'Too many printings to load.' };
  }
  return { prints };
}

export async function fetchDeckCollection(names, fetchImpl = fetch) {
  if (!Array.isArray(names) || names.length > 500 || names.some((name) => typeof name !== 'string' || !name.trim() || name.length > 200)) {
    return { error: 'Invalid card names.' };
  }
  const cards = [];
  for (let offset = 0; offset < names.length; offset += 75) {
    if (offset) await new Promise((resolve) => setTimeout(resolve, 500));
    const body = await scryfallJson(fetchImpl, `${SCRYFALL}/cards/collection`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ identifiers: names.slice(offset, offset + 75).map((name) => ({ name })) }),
    });
    cards.push(...(body?.data || []).map(mapDeckCard));
  }
  return { cards };
}
