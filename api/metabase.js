/* Vercel serverless function: Hoora Metabase public-card proxy. */
const METABASE_HOST = 'https://metabase.admin.hoora.in';
const CARDS = {
  partner: {
    uuid: 'e03c8502-2d9f-4ac7-85c5-d746eb9986b0',
    label: 'Detail summary of HUB - Partner Count',
    paramId: '495bf27c-a42e-4f3a-8402-bc22dfa3052f',
    supportsDateParam: true
  },
  detail: {
    uuid: 'cdb834d9-809c-43b4-9296-bb9c23a8a4c3',
    label: 'Detail summary of HUB - Modified - ModifiedV1',
    supportsDateParam: false
  },
  offHour: {
    uuid: '2786f0a8-cbec-4012-8e17-053ad390c4e5',
    label: 'Off hour logic',
    supportsDateParam: false
  }
};

module.exports = async function handler(req, res) {
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');

  if (req.method !== 'GET') {
    res.setHeader('Allow', 'GET');
    return res.status(405).json({ error: 'Method not allowed' });
  }

  const qs = req.query || {};
  if (qs.health === '1') {
    return res.status(200).json({ ok: true, mode: 'vercel-function', cards: Object.keys(CARDS) });
  }

  const cardKey = typeof qs.card === 'string' ? qs.card : '';
  const card = CARDS[cardKey];
  if (!card) {
    return res.status(400).json({ error: `Invalid card parameter. Use: ${Object.keys(CARDS).join(', ')}` });
  }

  let url = `${METABASE_HOST}/api/public/card/${card.uuid}/query/json`;
  if (card.supportsDateParam) {
    const allowed = new Set(['past7days', 'past14days', 'past30days', 'yesterday', 'today']);
    const requestedDate = typeof qs.date === 'string' ? qs.date : 'past7days';
    const safeDate = allowed.has(requestedDate) ? requestedDate : 'past7days';
    const parameters = [{
      type: 'date/all-options',
      target: ['dimension', ['template-tag', 'date']],
      value: safeDate,
      id: card.paramId
    }];
    url += `?parameters=${encodeURIComponent(JSON.stringify(parameters))}`;
  }

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 55000);
  try {
    const response = await fetch(url, {
      headers: { Accept: 'application/json' },
      signal: controller.signal
    });
    if (!response.ok) {
      const body = (await response.text()).slice(0, 200);
      return res.status(502).json({ error: `Metabase HTTP ${response.status}: ${body}`, card: cardKey });
    }
    const rows = await response.json();
    return res.status(200).json({
      card: cardKey,
      label: card.label,
      uuid: card.uuid,
      fetchedAt: new Date().toISOString(),
      rowCount: Array.isArray(rows) ? rows.length : 0,
      rows: Array.isArray(rows) ? rows : [],
      cached: false
    });
  } catch (error) {
    const message = error.name === 'AbortError' ? 'Metabase request timed out' : error.message;
    return res.status(502).json({ error: message, card: cardKey });
  } finally {
    clearTimeout(timeout);
  }
};
