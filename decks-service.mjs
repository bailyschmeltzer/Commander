import { computeRankings, identityKey } from './rankings-service.mjs';

const BASIC_LAND_KEYS = new Set(['plains', 'island', 'swamp', 'mountain', 'forest', 'wastes',
  'snow-covered plains', 'snow-covered island', 'snow-covered swamp', 'snow-covered mountain', 'snow-covered forest']);
const COLOR_ORDER = ['W', 'U', 'B', 'R', 'G'];

function text(value) {
  return String(value ?? '').trim();
}

function isUnlimitedCopies(card) {
  const texts = [text(card?.oracleText), ...(Array.isArray(card?.cardFaces) ? card.cardFaces.map((face) => text(face?.oracleText)) : [])];
  return texts.some((entry) => /a deck can have any number of cards named/i.test(entry));
}

function withoutReminderText(value) {
  let result = '';
  let depth = 0;
  for (const character of String(value || '')) {
    if (character === '(') depth += 1;
    else if (character === ')' && depth) depth -= 1;
    else if (!depth) result += character;
  }
  return result;
}

function effectiveColors(card) {
  const colors = new Set((Array.isArray(card?.colorIdentity) ? card.colorIdentity : [])
    .map((color) => String(color).toUpperCase()).filter((color) => COLOR_ORDER.includes(color)));
  const texts = [card?.manaCost, withoutReminderText(card?.oracleText)];
  (Array.isArray(card?.cardFaces) ? card.cardFaces : []).forEach((face) => texts.push(face?.manaCost, withoutReminderText(face?.oracleText)));
  texts.forEach((entry) => (String(entry || '').match(/\{[^}]+\}/g) || []).forEach((symbol) => {
    (symbol.match(/[WUBRG]/gi) || []).forEach((letter) => colors.add(letter.toUpperCase()));
  }));
  return colors;
}

function cardEntry(card) {
  return card && typeof card === 'object' && text(card.name) ? card : null;
}

// Validation facts shown in the deck library, derived once when a deck is stored.
function summarize(commander, secondCommander, cards) {
  const names = [commander, secondCommander, ...cards].filter(Boolean);
  const exempt = new Set(names.filter(isUnlimitedCopies).map((card) => identityKey(card.name)));
  const counts = new Map();
  let duplicateCount = 0;
  names.forEach((card) => {
    const key = identityKey(card.name);
    if (!key || BASIC_LAND_KEYS.has(key) || exempt.has(key)) return;
    const next = (counts.get(key) || 0) + 1;
    counts.set(key, next);
    if (next === 2) duplicateCount += 1;
  });
  const commanderCount = (commander ? 1 : 0) + (secondCommander ? 1 : 0);
  return {
    commanderCount,
    totalCards: cards.length + commanderCount,
    duplicateCount,
    bannedCount: names.filter((card) => card.isBanned).length,
  };
}

export function buildDeckRecord(raw) {
  if (!raw || typeof raw !== 'object') return null;
  const id = text(raw.id);
  if (!id) return null;
  const commander = cardEntry(raw.commander);
  const secondCommander = commander ? cardEntry(raw.secondCommander) : null;
  const cards = (Array.isArray(raw.cards) ? raw.cards : []).map(cardEntry).filter(Boolean);
  const identity = new Set();
  [commander, secondCommander].filter(Boolean).forEach((card) => effectiveColors(card).forEach((color) => identity.add(color)));
  const power = Number(raw.powerLevel);
  const updatedAt = text(raw.updatedAt || raw.createdAt);
  return {
    id,
    name: text(raw.name) || 'Untitled Deck',
    owner: text(raw.owner),
    commanderName: commander ? text(commander.name) : '',
    secondCommanderName: secondCommander ? text(secondCommander.name) : '',
    commanderOracleId: commander ? text(commander.oracleId).toLowerCase() : '',
    colorIdentity: COLOR_ORDER.filter((color) => identity.has(color)),
    powerLevel: Number.isFinite(power) && raw.powerLevel !== null && raw.powerLevel !== '' ? Math.min(10, Math.max(0, Math.round(power * 10) / 10)) : null,
    inRotation: raw.inRotation !== false,
    updatedAt,
    ...summarize(commander, secondCommander, cards),
  };
}

function summaryStatus(row) {
  if (!row.commander_count) return 'Commander missing';
  if (row.total_cards !== 100) return `${row.total_cards}/100 cards`;
  if (row.duplicate_count) return 'Duplicate cards found';
  if (row.banned_count) return 'Banned cards found';
  return '';
}

export function deckReadiness(deck, summary = buildDeckRecord(deck)) {
  const status = summaryStatus({
    commander_count: summary.commanderCount, total_cards: summary.totalCards,
    duplicate_count: summary.duplicateCount, banned_count: summary.bannedCount,
  });
  if (status) return status;
  const colors = new Set(summary.colorIdentity);
  if (deck.cards.some((card) => [...effectiveColors(card)].some((color) => !colors.has(color)))) {
    return 'Color identity violations';
  }
  return 'Ready';
}

export async function listDecks(db) {
  const [deckRows, gameRows] = await Promise.all([
    db.prepare(`SELECT s.id, s.name, s.owner, s.commander_name, s.color_identity, s.power_level, s.in_rotation, s.updated_at,
      s.commander_count, s.total_cards, s.duplicate_count, s.banned_count, r.status, p.commander_name AS second_commander_name,
      ratings.efficiency, ratings.bracket, ratings.score
      FROM decks s LEFT JOIN deck_details d ON d.id = s.id
      LEFT JOIN deck_readiness r ON r.deck_id = s.id AND r.revision = d.revision
      LEFT JOIN deck_partner_commanders p ON p.deck_id = s.id AND p.revision = d.revision
      LEFT JOIN deck_ratings ratings ON ratings.deck_id = s.id AND ratings.revision = d.revision ORDER BY s.id`).all(),
    db.prepare('SELECT raw FROM games ORDER BY date, id').all(),
  ]);
  const pointsByCommander = new Map(computeRankings(gameRows.results.map((row) => JSON.parse(row.raw)).filter(Boolean))
    .commanders.map((entry) => [identityKey(entry.name), entry.pointsPerGame]));
  const ownerNames = new Map();
  deckRows.results.forEach((row) => {
    const owner = String(row.owner || '').trim();
    const key = owner.toLowerCase();
    if (owner && (!ownerNames.has(key) || (owner[0] !== owner[0].toLowerCase() && ownerNames.get(key)[0] === ownerNames.get(key)[0].toLowerCase()))) ownerNames.set(key, owner);
  });
  const displayOwner = (owner) => {
    const name = ownerNames.get(String(owner || '').trim().toLowerCase()) || owner;
    return name ? name[0].toUpperCase() + name.slice(1) : name;
  };
  return {
    decks: deckRows.results.map((row) => ({
        id: row.id,
        name: row.name,
        owner: displayOwner(row.owner),
        commander: row.commander_name ? { name: row.commander_name, colorIdentity: JSON.parse(row.color_identity) } : null,
        secondCommanderName: row.second_commander_name,
        partnerMetadataMissing: row.commander_count > 1 && row.second_commander_name === null,
        powerLevel: row.power_level,
        efficiency: row.efficiency,
        bracket: row.bracket,
        score: row.score,
        inRotation: Boolean(row.in_rotation),
        updatedAt: row.updated_at,
        status: row.status === 'Legality needs review' ? 'Ready' : row.status || summaryStatus(row) || 'Validation unavailable',
        bannedCount: row.banned_count,
        pointsPerGame: row.commander_name ? pointsByCommander.get(identityKey(row.commander_name)) ?? 0 : null,
    })),
  };
}
