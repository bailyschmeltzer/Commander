import { buildGameRecord } from './games-service.mjs';

export const RECORD_DEFINITIONS = [
  { key: 'earliest-turn-win', title: 'Earliest Turn Win', unit: 'turns', lowerIsBetter: true },
  { key: 'highest-damage-dealt', title: 'Highest Damage Dealt (Single Hit)', unit: 'damage' },
  { key: 'highest-hit-to-life', title: 'Highest Hit to Life', unit: 'damage' },
  { key: 'most-kills-one-game', title: 'Most Kills in One Game', unit: 'kills' },
  { key: 'highest-life-total', title: 'Highest Life Total', unit: 'life' },
  { key: 'most-commander-damage', title: 'Most Commander Damage', unit: 'damage' },
  { key: 'longest-game', title: 'Longest Game', unit: 'minutes' },
  { key: 'longest-win-streak', title: 'Longest Win Streak', unit: 'games' },
  { key: 'fastest-elimination', title: 'Fastest Elimination', unit: 'turns', lowerIsBetter: true },
];

const LIMITS = { title: 100, unit: 30, holder: 100, commander: 150, notes: 1000 };
const MAX_CUSTOM_RECORDS = 200;

function text(value, max) {
  return typeof value === 'string' ? value.trim().replace(/[ \t]+/g, ' ').slice(0, max) : '';
}

function numeric(value) {
  const text = String(value ?? '').trim();
  if (!/^[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(text)) return null;
  const parsed = Number(text.replace(/,/g, ''));
  return Number.isFinite(parsed) ? parsed : null;
}

function formatNumber(value) {
  return Number.isInteger(value) ? String(value) : String(Math.round(value * 100) / 100);
}

function candidate({ value, holder = '', commander = '', date = '', notes = '', source = 'game' }) {
  const number = numeric(value);
  if (number === null) return null;
  return {
    number, value: formatNumber(number), holder: text(holder, LIMITS.holder), commander: text(commander, LIMITS.commander),
    date: text(date, 10), notes: text(notes, LIMITS.notes), source,
  };
}

function better(current, next, definition) {
  if (!next) return current;
  if (!current) return next;
  if (next.number === current.number) {
    return next.source === 'manual' && current.source !== 'manual' ? next : current;
  }
  return (definition.lowerIsBetter ? next.number < current.number : next.number > current.number) ? next : current;
}

function gameCandidates(raw) {
  const game = buildGameRecord(raw);
  const found = new Map();
  if (!game) return found;
  const summary = raw.liveSummary && typeof raw.liveSummary === 'object' ? raw.liveSummary : {};
  const stats = summary.recordStats && typeof summary.recordStats === 'object' ? summary.recordStats : {};
  const winningRow = game.view.result === 'draw' ? null : game.rows.find((row) => row.place === 1) || game.rows[0] || null;
  const add = (key, entry) => {
    if (entry) found.set(key, better(found.get(key) || null, entry, RECORD_DEFINITIONS.find((item) => item.key === key)));
  };

  if (winningRow && Number.isFinite(summary.turnNumber)) {
    add('earliest-turn-win', candidate({
      value: summary.turnNumber, holder: winningRow.player, commander: winningRow.commander, date: game.date,
      notes: summary.alternateWinCondition ? `Alternate win: ${text(summary.alternateWinCondition, 200)}` : '',
    }));
  }
  game.rows.forEach((row) => {
    if (row.kills > 0) {
      add('most-kills-one-game', candidate({
        value: row.kills, holder: row.player, commander: row.commander, date: game.date,
        notes: row.killed.length ? `Killed: ${row.killed.join(', ')}` : '',
      }));
    }
  });
  if (Number.isFinite(summary.durationMinutes)) {
    add('longest-game', candidate({
      value: summary.durationMinutes, holder: winningRow?.player, commander: winningRow?.commander, date: game.date,
      notes: `${summary.durationMinutes} minute${summary.durationMinutes === 1 ? '' : 's'}`,
    }));
  }
  [['highestSingleHit', 'highest-damage-dealt'], ['highestLifeLossHit', 'highest-hit-to-life'],
    ['highestLifeTotal', 'highest-life-total'], ['mostCommanderDamage', 'most-commander-damage'],
    ['fastestElimination', 'fastest-elimination']].forEach(([field, key]) => {
    if (stats[field]) add(key, candidate(stats[field]));
  });
  return found;
}

function longestWinStreak(rawGames) {
  const games = rawGames.map((raw, index) => ({ game: buildGameRecord(raw), index }))
    .filter((entry) => entry.game)
    .sort((a, b) => a.game.date.localeCompare(b.game.date) || a.index - b.index);
  const streaks = new Map();
  let best = null;
  games.forEach(({ game }) => {
    game.rows.forEach((row) => {
      if (!row.player) return;
      const current = streaks.get(row.player) || 0;
      const next = row.place === 1 && game.view.result !== 'draw' ? current + 1 : 0;
      streaks.set(row.player, next);
      if (next > (best?.number || 0)) {
        best = candidate({
          value: next, holder: row.player, commander: row.commander, date: game.date,
          notes: `${next} consecutive wins`,
        });
      }
    });
  });
  return best;
}

function present(row, source) {
  return {
    id: row.id, key: row.key, title: row.title, unit: row.unit, value: row.value, holder: row.holder,
    commander: row.commander, date: row.date, notes: row.notes, isCustom: row.isCustom, source,
  };
}

export function computeRecords(rawGames, storedRows) {
  const stored = new Map(storedRows.map((row) => [row.id, row]));
  const perGame = rawGames.map(gameCandidates);
  const bestWinStreak = longestWinStreak(rawGames);
  const core = RECORD_DEFINITIONS.map((definition) => {
    const saved = stored.get(definition.key);
    let best = saved ? candidate({ ...saved, source: 'manual' }) : null;
    if (definition.key === 'longest-win-streak') best = better(best, bestWinStreak, definition);
    perGame.forEach((found) => { best = better(best, found.get(definition.key) || null, definition); });
    return present({
      id: definition.key, key: definition.key, title: definition.title, unit: definition.unit,
      value: best?.value || '', holder: best?.holder || '', commander: best?.commander || '',
      date: best?.date || '', notes: best?.notes || '', isCustom: false,
    }, best?.source || '');
  });
  const custom = storedRows
    .filter((row) => !RECORD_DEFINITIONS.some((definition) => definition.key === row.id))
    .sort((a, b) => a.title.localeCompare(b.title))
    .map((row) => present({ ...row, key: '', isCustom: true }, 'manual'));
  return [...core, ...custom];
}

async function readStored(db) {
  const rows = await db.prepare('SELECT id, title, unit, value, holder, commander, date, notes FROM records').all();
  return rows.results;
}

export async function listRecords(db) {
  const [games, stored] = await Promise.all([db.prepare('SELECT raw FROM games').all(), readStored(db)]);
  return { records: computeRecords(games.results.map((row) => JSON.parse(row.raw)), stored) };
}

function readFields(input) {
  const value = String(input?.value ?? '').trim();
  const date = String(input?.date ?? '').trim();
  if (value && (numeric(value) === null || Math.abs(numeric(value)) > 1e9)) return null;
  if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) return null;
  return {
    value: value ? formatNumber(numeric(value)) : '',
    holder: text(input?.holder, LIMITS.holder),
    commander: text(input?.commander, LIMITS.commander),
    date,
    notes: text(input?.notes, LIMITS.notes),
  };
}

async function upsert(db, row) {
  await db.prepare(`INSERT INTO records (id, title, unit, value, holder, commander, date, notes)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(id) DO UPDATE SET title = excluded.title, unit = excluded.unit, value = excluded.value,
      holder = excluded.holder, commander = excluded.commander, date = excluded.date, notes = excluded.notes`)
    .bind(row.id, row.title, row.unit, row.value, row.holder, row.commander, row.date, row.notes).run();
}

// Saves manual values for a core record, or edits an existing custom record.
export async function saveRecord(db, input) {
  const id = typeof input?.id === 'string' ? input.id : '';
  const fields = readFields(input);
  if (!id || !fields) return false;
  const definition = RECORD_DEFINITIONS.find((item) => item.key === id);
  if (definition) {
    await upsert(db, { id, title: definition.title, unit: definition.unit, ...fields });
    return true;
  }
  const existing = await db.prepare('SELECT title, unit FROM records WHERE id = ?').bind(id).first();
  if (!existing) return false;
  await upsert(db, { id, title: existing.title, unit: existing.unit, ...fields });
  return true;
}

export async function createCustomRecord(db, input) {
  const title = text(input?.title, LIMITS.title);
  const fields = readFields(input);
  if (!title || !fields) return null;
  const count = await db.prepare('SELECT COUNT(*) AS total FROM records').first();
  if ((count?.total || 0) >= MAX_CUSTOM_RECORDS + RECORD_DEFINITIONS.length) return null;
  const id = `custom-${crypto.randomUUID()}`;
  await upsert(db, { id, title, unit: text(input?.unit, LIMITS.unit), ...fields });
  return id;
}
