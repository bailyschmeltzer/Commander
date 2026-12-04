import { mapCommanderCard, scryfallJson } from './commanders-service.mjs';

const SCRYFALL = 'https://api.scryfall.com';
const text = (value) => String(value || '').trim();

export function mapDeckCard(card) {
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
