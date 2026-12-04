function cardImageUrl(value) {
  const url = String(value || '').trim();
  if (!url) return '';
  try {
    let parsed = new URL(url, window.location.href);
    const isLegacyProxy = parsed.origin === 'https://commander.cards45and12.workers.dev';
    const isCurrentProxy = parsed.origin === window.location.origin;
    if ((isLegacyProxy || isCurrentProxy) && parsed.pathname === '/api/commander-image') {
      parsed = new URL(parsed.searchParams.get('src') || parsed.searchParams.get('url') || '');
    }
    if (parsed.protocol === 'https:' && parsed.hostname === 'cards.scryfall.io') {
      return `/api/commander-image?url=${encodeURIComponent(parsed.href)}`;
    }
  } catch (error) {
    if (!(error instanceof TypeError)) throw error;
  }
  return url;
}
