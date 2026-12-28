/* =====================================================================
   HOORA HUB — LOCAL DASHBOARD SERVER & METABASE PROXY
   Zero dependencies (uses built-in Node.js http/https/fs/path only).
   Run: node server.js  (or double-click "Start Hoora HUB Dashboard.bat")
   ===================================================================== */

'use strict';

const http = require('http');
const https = require('https');
const fs = require('fs');
const path = require('path');
const { URL } = require('url');

const PORT = Number(process.env.PORT) || 4173;
const ROOT = __dirname;

// Strictly allowlisted Hoora public Metabase question UUIDs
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

// In-memory cache (2 minutes) so switching tabs/refreshing UI is instant
const CACHE_TTL_MS = 2 * 60 * 1000;
const cache = new Map();

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.ico': 'image/x-icon',
  '.woff2': 'font/woff2'
};

function fetchMetabaseCard(cardKey, dateParam) {
  const card = CARDS[cardKey];
  if (!card) return Promise.reject(new Error(`Unknown card key: ${cardKey}`));

  let urlStr = `${METABASE_HOST}/api/public/card/${card.uuid}/query/json`;
  if (card.supportsDateParam && dateParam) {
    const allowed = new Set(['past7days', 'past14days', 'past30days', 'yesterday', 'today']);
    const safeDate = allowed.has(dateParam) ? dateParam : 'past7days';
    const params = JSON.stringify([
      {
        type: 'date/all-options',
        target: ['dimension', ['template-tag', 'date']],
        value: safeDate,
        id: card.paramId
      }
    ]);
    urlStr += `?parameters=${encodeURIComponent(params)}`;
  }

  return new Promise((resolve, reject) => {
    const req = https.get(urlStr, { timeout: 90000, headers: { Accept: 'application/json' } }, (res) => {
      const chunks = [];
      res.on('data', (c) => chunks.push(c));
      res.on('end', () => {
        const body = Buffer.concat(chunks).toString('utf8');
        if (res.statusCode !== 200) {
          return reject(new Error(`Metabase returned HTTP ${res.statusCode}: ${body.slice(0, 200)}`));
        }
        try {
          const rows = JSON.parse(body);
          resolve({
            card: cardKey,
            label: card.label,
            uuid: card.uuid,
            fetchedAt: new Date().toISOString(),
            rowCount: Array.isArray(rows) ? rows.length : 0,
            rows: Array.isArray(rows) ? rows : []
          });
        } catch (err) {
          reject(new Error(`Invalid JSON from Metabase (${cardKey}): ${err.message}`));
        }
      });
    });

    req.on('timeout', () => {
      req.destroy(new Error(`Metabase query timed out after 90s (${cardKey})`));
    });
    req.on('error', reject);
  });
}

function sendJson(res, status, data) {
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store'
  });
  res.end(JSON.stringify(data));
}

const server = http.createServer(async (req, res) => {
  const reqUrl = new URL(req.url, `http://localhost:${PORT}`);
  const pathname = reqUrl.pathname;

  // Health check endpoint (tells UI whether live proxy is available)
  if (pathname === '/api/health') {
    return sendJson(res, 200, { ok: true, mode: 'local-proxy', cards: Object.keys(CARDS) });
  }

  // Metabase proxy endpoint
  if (pathname === '/api/metabase') {
    const cardKey = reqUrl.searchParams.get('card') || '';
    const dateParam = reqUrl.searchParams.get('date') || 'past7days';
    const forceRefresh = reqUrl.searchParams.get('refresh') === '1';

    if (!CARDS[cardKey]) {
      return sendJson(res, 400, { error: `Invalid card parameter. Use: ${Object.keys(CARDS).join(', ')}` });
    }

    const cacheKey = `${cardKey}:${dateParam}`;
    const hit = cache.get(cacheKey);
    if (!forceRefresh && hit && (Date.now() - hit.ts < CACHE_TTL_MS)) {
      return sendJson(res, 200, { ...hit.payload, cached: true });
    }

    try {
      const payload = await fetchMetabaseCard(cardKey, dateParam);
      cache.set(cacheKey, { ts: Date.now(), payload });
      return sendJson(res, 200, { ...payload, cached: false });
    } catch (err) {
      console.error(`[Metabase Error] ${cardKey}:`, err.message);
      return sendJson(res, 502, { error: err.message, card: cardKey });
    }
  }

  // Serve static files cleanly
  let relPath = pathname === '/' ? '/index.html' : decodeURIComponent(pathname);
  const fullPath = path.normalize(path.join(ROOT, relPath));
  if (!fullPath.startsWith(ROOT)) {
    res.writeHead(403);
    return res.end('Forbidden');
  }

  fs.readFile(fullPath, (err, content) => {
    if (err) {
      res.writeHead(404);
      return res.end('Not Found');
    }
    const ext = path.extname(fullPath).toLowerCase();
    res.writeHead(200, { 'Content-Type': MIME[ext] || 'application/octet-stream' });
    res.end(content);
  });
});

server.listen(PORT, '127.0.0.1', () => {
  console.log('');
  console.log('====================================================');
  console.log('  HOORA HUB — LIVE PERFORMANCE REPORT DASHBOARD');
  console.log(`  Open: http://localhost:${PORT}`);
  console.log('  Live Metabase proxy: ENABLED (/api/metabase)');
  console.log('  Keep this window open while using the dashboard.');
  console.log('====================================================');
  console.log('');
});
