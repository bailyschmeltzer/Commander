import { ScryfallError } from './commanders-service.mjs';

const TYPES = new Set(['core', 'draft_innovation', 'expansion', 'masters']);
const FUNNY = new Set(['ugl', 'unh', 'ust', 'unf']);
const COLORS = new Set(['W', 'U', 'B', 'R', 'G']);
let setsCache;

export function mapDraftSets(data, now = Date.now()) {
  if (!Array.isArray(data)) throw new ScryfallError('Scryfall returned an invalid set catalog.');
  const year = new Date(now).getUTCFullYear();
  const sets = data.filter((set) => {
    const code = String(set.code || '').toLowerCase();
    const releaseYear = Number.parseInt(String(set.released_at || '').slice(0, 4), 10);
    return !set.digital && /^[a-z0-9]{3}$/.test(code)
      && (TYPES.has(set.set_type) || FUNNY.has(code))
      && Number.isFinite(releaseYear) && releaseYear <= year && typeof set.name === 'string' && set.name.trim();
  }).map((set) => ({ code: set.code.toLowerCase(), name: set.name.trim(), releasedAt: set.released_at }))
    .sort((a, b) => b.releasedAt.localeCompare(a.releasedAt) || a.name.localeCompare(b.name));
  if (!sets.length) throw new ScryfallError('The official set list is empty.');
  return sets;
}

export async function fetchDraftSets(fetchImpl = fetch, now = Date.now()) {
  if (setsCache && now - setsCache.time < 86400000) return setsCache.sets;
  let response;
  try {
    response = await fetchImpl('https://api.scryfall.com/sets', {
      headers: { Accept: 'application/json', 'User-Agent': 'CommanderTracker/1.0 (+https://github.com/bailyschmeltzer/Commander)' },
    });
  } catch {
    throw new ScryfallError('Unable to reach Scryfall.');
  }
  if (!response.ok) throw new ScryfallError(`Scryfall set lookup failed (${response.status}).`);
  const body = await response.json();
  const sets = mapDraftSets(body.data, now);
  setsCache = { time: now, sets };
  return sets;
}

function validResult(value, { allowMissingSetCode = false } = {}) {
  const player = typeof value?.player === 'string' ? value.player.trim() : '';
  const setName = typeof value?.setName === 'string' ? value.setName.trim() : '';
  const setCode = typeof value?.setCode === 'string' ? value.setCode.trim().toLowerCase() : '';
  const date = value?.date;
  if (!player || player.length > 100 || !setName || setName.length > 200
    || (!/^[a-z0-9]{3}$/.test(setCode) && !(allowMissingSetCode && !setCode))
    || typeof date !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(date)
    || !Number.isFinite(Date.parse(date)) || new Date(date).toISOString().slice(0, 10) !== date
    || !['wins', 'losses', 'ties'].every((key) => Number.isSafeInteger(value[key]) && value[key] >= 0 && value[key] <= 1000)
    || !Number.isSafeInteger(value.placement) || value.placement < 1 || value.placement > 1000
    || !Array.isArray(value.colors) || value.colors.some((color) => !COLORS.has(color))) return null;
  return { player, setName, setCode, date, wins: value.wins, losses: value.losses, ties: value.ties, placement: value.placement, colors: [...new Set(value.colors)] };
}

export async function listDraftResults(db) {
  const { results } = await db.prepare('SELECT * FROM draft_results ORDER BY date DESC, id').all();
  return { results: results.map((row) => ({
    id: row.id, date: row.date, player: row.player, setCode: row.set_code, setName: row.set_name,
    wins: row.wins, losses: row.losses, ties: row.ties, placement: row.placement, colors: JSON.parse(row.colors),
  })) };
}

export async function saveDraftResult(db, input, { importId } = {}) {
  const result = validResult(input, { allowMissingSetCode: Boolean(importId) });
  if (!result) return null;
  let id = crypto.randomUUID();
  if (importId) {
    const hash = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(`${importId}\n${JSON.stringify(result)}`));
    id = `legacy-${Array.from(new Uint8Array(hash), (byte) => byte.toString(16).padStart(2, '0')).join('')}`;
  }
  await db.prepare('INSERT OR IGNORE INTO draft_results (id, date, player, set_code, set_name, wins, losses, ties, placement, colors) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)')
    .bind(id, result.date, result.player, result.setCode, result.setName, result.wins, result.losses, result.ties, result.placement, JSON.stringify(result.colors)).run();
  return id;
}

export async function deleteDraftResult(db, id) {
  if (!/^[a-z0-9-]{1,100}$/i.test(id)) return false;
  const result = await db.prepare('DELETE FROM draft_results WHERE id = ?').bind(id).run();
  return (result.meta?.changes ?? result.changes ?? 0) > 0;
}
