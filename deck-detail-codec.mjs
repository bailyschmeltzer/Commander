export function validDeck(deck) {
  if (!deck || typeof deck !== 'object' || Array.isArray(deck) || !/^[a-zA-Z0-9_-]{1,100}$/.test(deck.id || '')
    || typeof deck.name !== 'string' || deck.name.length > 120
    || !Array.isArray(deck.cards) || !Array.isArray(deck.maybeboard) || !Array.isArray(deck.tokens)) return false;
  const validRating = (value, min, max, integer = false) => value == null
    || (typeof value === 'number' && Number.isFinite(value) && value >= min && value <= max
      && (!integer || Number.isInteger(value)));
  if (!validRating(deck.efficiency, 0, 10) || !validRating(deck.bracket, 1, 5, true)
    || !validRating(deck.score, 0, 1000, true)) return false;
  const cards = [...deck.cards, ...deck.maybeboard, ...deck.tokens];
  const validCard = (card) => card && typeof card === 'object' && !Array.isArray(card)
    && typeof card.name === 'string' && Boolean(card.name.trim());
  if (cards.length > 1000 || cards.some((card) => !validCard(card))
    || (deck.commander !== null && !validCard(deck.commander))
    || (deck.secondCommander !== null && !validCard(deck.secondCommander))) return false;
  return !deck.secondCommander || Boolean(deck.commander);
}

export function decodeDeckDetail(rows, id) {
  const first = rows[0];
  if (!first || rows.length !== first.chunk_count
    || rows.some((row, index) => row.position !== index || typeof row.data !== 'string')) {
    return { error: 'Deck data is incomplete. Restore the full record before editing.', status: 409 };
  }
  let deck;
  try {
    deck = JSON.parse(rows.map((row) => row.data).join(''));
  } catch (error) {
    if (!(error instanceof SyntaxError)) throw error;
    return { error: 'Deck data is invalid. Restore the full record before editing.', status: 409 };
  }
  if (!validDeck(deck) || deck.id !== id || deck.ownerUserId !== first.owner_user_id) {
    return { error: 'Deck data is invalid. Restore the full record before editing.', status: 409 };
  }
  return { deck, revision: first.revision };
}
