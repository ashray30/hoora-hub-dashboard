/* =====================================================================
   NETLIFY SERVERLESS FUNCTION — METABASE PUBLIC CARD PROXY
   Enables zero-CORS live auto-fetch when deployed on Netlify.
   ===================================================================== */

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

exports.handler = async (event) => {
  const qs = event.queryStringParameters || {};

  if (qs.health === '1') {
    return {
      statusCode: 200,
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ok: true, mode: 'netlify-function', cards: Object.keys(CARDS) })
    };
  }

  const cardKey = qs.card || '';
  const card = CARDS[cardKey];
  if (!card) {
    return {
      statusCode: 400,
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ error: `Invalid card parameter. Use: ${Object.keys(CARDS).join(', ')}` })
    };
  }

  let url = `${METABASE_HOST}/api/public/card/${card.uuid}/query/json`;
  if (card.supportsDateParam && qs.date) {
    const allowed = new Set(['past7days', 'past14days', 'past30days', 'yesterday', 'today']);
    const safeDate = allowed.has(qs.date) ? qs.date : 'past7days';
    const params = JSON.stringify([
      {
        type: 'date/all-options',
        target: ['dimension', ['template-tag', 'date']],
        value: safeDate,
        id: card.paramId
      }
    ]);
    url += `?parameters=${encodeURIComponent(params)}`;
  }

  try {
    const res = await fetch(url, { headers: { Accept: 'application/json' } });
    if (!res.ok) {
      const txt = await res.text();
      return {
        statusCode: 502,
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ error: `Metabase HTTP ${res.status}: ${txt.slice(0, 200)}`, card: cardKey })
      };
    }
    const rows = await res.json();
    return {
      statusCode: 200,
      headers: {
        'Content-Type': 'application/json; charset=utf-8',
        'Cache-Control': 'public, max-age=120'
      },
      body: JSON.stringify({
        card: cardKey,
        label: card.label,
        uuid: card.uuid,
        fetchedAt: new Date().toISOString(),
        rowCount: Array.isArray(rows) ? rows.length : 0,
        rows: Array.isArray(rows) ? rows : []
      })
    };
  } catch (err) {
    return {
      statusCode: 502,
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ error: err.message, card: cardKey })
    };
  }
};
