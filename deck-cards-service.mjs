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
    manaValue: typeof card.cmc === 'number' && Number.isFinite(card.cmc) && card.cmc >= 0 ? card.cmc : null,
    isBanned: card.legalities?.commander === 'banned',
    isCommanderLegal: card.legalities?.commander === 'legal',
    isGameChanger: Boolean(card.game_changer),
    isToken: /\btoken\b/i.test(text(card.type_line)) || ['token', 'double_faced_token'].includes(card.layout),
    set: text(card.set),
    collectorNumber: text(card.collector_number),
    lang: text(card.lang),
  };
}

export function mapRecommendationCard(card) {
  const usd = card.prices?.usd;
  return {
    ...mapDeckCard(card),
    priceUsd: typeof usd === 'string' && /^\d+(?:\.\d{1,2})?$/.test(usd) && Number.isFinite(Number(usd))
      ? usd : null,
  };
}

function search(query, options = {}) {
  return `${SCRYFALL}/cards/search?${new URLSearchParams({ q: query, ...options })}`;
}

function quoted(value) {
  return text(value).slice(0, 200).replace(/\\/g, '\\\\').replace(/"/g, '\\"');
}

export async function fetchCommanderBanList(fetchImpl = fetch) {
  const names = new Set();
  for (let page = 1; page <= 20; page += 1) {
    if (page > 1) await new Promise((resolve) => setTimeout(resolve, 500));
    const result = await scryfallJson(fetchImpl, search('banned:commander', { unique: 'cards', page: String(page) }));
    if (!Array.isArray(result?.data) || !result.data.length || typeof result.has_more !== 'boolean'
      || result.data.some((card) => !text(card.name) || card.legalities?.commander !== 'banned')) {
      throw new ScryfallError('Scryfall returned an invalid Commander ban list.');
    }
    for (const card of result.data) {
      names.add(text(card.name));
      for (const face of Array.isArray(card.card_faces) ? card.card_faces : []) {
        if (text(face.name)) names.add(text(face.name));
      }
    }
    if (!result.has_more) return { names: [...names] };
  }
  throw new ScryfallError('Scryfall Commander ban list exceeds the page limit.');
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
  custom: '',
  commander: '',
});

function commanderThemeQuery(value) {
  const fixed = {
    counters: '(o:"+1/+1 counter" or o:"loyalty counter" or o:"poison counter" or o:proliferate)',
    blink: '(is:etb or otag:flicker)',
    tokens: 'o:token',
    graveyard: 'o:graveyard',
    artifacts: 't:artifact',
    enchantments: 't:enchantment',
    spells: '(t:instant or t:sorcery)',
    landfall: '(t:land or o:landfall)',
  };
  if (Object.hasOwn(fixed, value)) return fixed[value];
  const highColorless = /^colorless-(\d{1,2})$/.exec(value);
  if (highColorless && Number(highColorless[1]) >= 1 && Number(highColorless[1]) <= 20) {
    return `(c:c -t:land mv>=${Number(highColorless[1])})`;
  }
  const tribe = /^tribal-([a-z]{2,30})$/i.exec(value);
  if (tribe) return `t:"${tribe[1]}"`;
  return '';
}

export async function searchDeckRecommendations(category, identity, page, filters = {}, fetchImpl = fetch,
  { catalogSearch = null, upstream = (load) => load() } = {}) {
  if (!Object.hasOwn(RECOMMENDATION_QUERIES, category) || !/^(?:c|w?u?b?r?g?)$/.test(identity || '') || !identity) {
    return { error: 'Invalid recommendation category or color identity.' };
  }
  const pageNumber = Number(page);
  if (!Number.isInteger(pageNumber) || pageNumber < 1 || pageNumber > 20) {
    return { error: 'Invalid recommendation page.' };
  }
  const { maxPrice = null, cardType = null, minManaValue = null, maxManaValue = null,
    rarity = null, excludeGameChangers = null, sort = null, subtype = null, ability = null, commanderThemes = null } = filters;
  let themes = [];
  if (category === 'commander') {
    if (typeof commanderThemes !== 'string' || commanderThemes.length > 1000) return { error: 'Invalid commander themes.' };
    themes = commanderThemes.split(',').map(commanderThemeQuery);
    if (!themes.length || themes.length > 24 || themes.some((theme) => !theme)) return { error: 'Invalid commander themes.' };
  } else if (commanderThemes !== null) {
    return { error: 'Commander themes require a commander search.' };
  }
  if ((subtype !== null && (typeof subtype !== 'string' || !/^[a-z][a-z -]{0,49}$/i.test(subtype)))
    || (ability !== null && (typeof ability !== 'string' || !ability.trim() || ability.length > 100 || /[\x00-\x1f\x7f"\\]/.test(ability)))
    || (category === 'custom' && subtype === null && ability === null)) {
    return { error: 'Enter a subtype (letters, spaces, and hyphens) or ability (up to 100 characters, without quotes or backslashes).' };
  }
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
  const subtypeAliases = new Map([['cats', 'cat'], ['dinosaurs', 'dinosaur']]);
  const searchSubtype = subtype && (subtypeAliases.get(subtype.toLowerCase()) || subtype);
  const query = [
    `game:paper f:commander id<=${identity} ${RECOMMENDATION_QUERIES[category]}`,
    themes.length && `(${themes.join(' or ')})`,
    cardType && `t:${cardType}`,
    searchSubtype && `t:"${quoted(searchSubtype)}"`,
    ability && (/^(blink|flicker)$/i.test(ability.trim()) ? 'otag:flicker'
      : /^(etb|enters the battlefield)$/i.test(ability.trim()) ? 'is:etb' : `o:"${quoted(ability)}"`),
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
  if (catalogSearch) {
    const local = await catalogSearch({
      category, identity, page: pageNumber,
      filters: { maxPrice, cardType, minManaValue, maxManaValue, rarity, excludeGameChangers, sort, subtype, ability, commanderThemes },
    });
    if (local !== null) return local;
  }
  const result = await upstream(() => scryfallJson(fetchImpl, search(query, options)));
  if (!result) return { cards: [], hasMore: false };
  if (!Array.isArray(result.data) || typeof result.has_more !== 'boolean') {
    throw new ScryfallError('Invalid Scryfall recommendation response.');
  }
  const colors = new Set(identity.toUpperCase().replace('C', ''));
  const cards = result.data.map(mapRecommendationCard).filter((card) =>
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
