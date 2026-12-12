'use strict';

const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { WebSocketServer } = require('ws');
const store = require('./store');
const {
  parseWorkbook,
  applySuggestionsToSheets,
  sheetsToBuffer,
} = require('./workbook');
const {
  normalizeCategory,
  categoryTag,
  buildExportDocument,
  buildExportXlsx,
} = require('./export');

const PORT = Number(process.env.PORT) || 3847;
const PUBLIC_DIR = path.join(__dirname, '..', 'public');
const MAX_UPLOAD_BYTES = 25 * 1024 * 1024;
const MAX_JSON_BODY_BYTES = 8 * 1024;
const WRITE_RATE_WINDOW_MS = 60_000;
const WRITE_RATE_MAX = 60;

/** @type {Map<string, { start: number, count: number }>} */
const writeBuckets = new Map();

function clientKey(req, identity) {
  if (identity && identity.sub) return `sub:${identity.sub}`;
  const xf = req.headers['x-forwarded-for'];
  const ip =
    (typeof xf === 'string' && xf.split(',')[0].trim()) ||
    req.socket?.remoteAddress ||
    'unknown';
  return `ip:${ip}`;
}

function assertWriteRate(key) {
  const now = Date.now();
  let bucket = writeBuckets.get(key);
  if (!bucket || now - bucket.start > WRITE_RATE_WINDOW_MS) {
    bucket = { start: now, count: 0 };
    writeBuckets.set(key, bucket);
  }
  bucket.count += 1;
  if (bucket.count > WRITE_RATE_MAX) {
    const err = new Error('Too many writes; try again shortly');
    err.status = 429;
    throw err;
  }
}

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.xlsx':
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.ico': 'image/x-icon',
};

/** @type {Map<import('ws').WebSocket, { name?: string, sub?: string }>} */
const clients = new Map();

let cachedDoc = null;
let loadPromise = null;
/** @type {null | typeof import('../cursor/identity.js')} */
let identityMod = null;

async function identityApi() {
  if (!identityMod) {
    identityMod = await import('../cursor/identity.js');
  }
  return identityMod;
}

/**
 * True on Grok Build / Cursor-hosted apps (platform sets CURSOR_APP_ID or VERCEL).
 * Self-hosted intranet leaves these unset and stays name-only with no auth gate.
 */
function isCursorHosted() {
  const appId =
    typeof process.env.CURSOR_APP_ID === 'string'
      ? process.env.CURSOR_APP_ID.trim()
      : '';
  const vercel =
    typeof process.env.VERCEL === 'string' ? process.env.VERCEL.trim() : '';
  return appId !== '' || vercel !== '';
}

/**
 * Require a verified signed-in viewer (person). Writes 401/403 and returns null on failure.
 * Only used when isCursorHosted().
 */
async function requirePerson(req, res) {
  const { getIdentity } = await identityApi();
  const identity = await getIdentity(req);
  if (!identity.verified || identity.simulated) {
    sendJson(res, 401, {
      error: 'Sign-in required',
      reason: identity.verified ? 'simulated_identity' : identity.reason,
    });
    return null;
  }
  if (identity.kind === 'key') {
    sendJson(res, 403, { error: 'Person sign-in required for this action' });
    return null;
  }
  return identity;
}

/**
 * Hosted: require a real person identity (null if response already sent).
 * Self-host: { hosted: false } with no auth.
 */
async function hostedGate(req, res) {
  if (!isCursorHosted()) return { hosted: false, identity: null };
  const identity = await requirePerson(req, res);
  if (!identity) return null;
  return { hosted: true, identity };
}

function authorFromBody(body) {
  const author = String(body.author || '').trim().slice(0, 80);
  if (!author) {
    const err = new Error('author is required');
    err.status = 400;
    throw err;
  }
  return author;
}

async function loadDocument(force) {
  if (cachedDoc && !force) return cachedDoc;
  if (loadPromise && !force) return loadPromise;

  loadPromise = (async () => {
    const meta = store.loadMeta();
    if (!store.hasWorkbook()) {
      cachedDoc = {
        hasDocument: false,
        filename: null,
        uploadedAt: null,
        sheets: [],
        comments: meta.comments,
        suggestions: meta.suggestions,
      };
      return cachedDoc;
    }

    const buffer = store.readWorkbookBuffer();
    const parsed = await parseWorkbook(buffer);
    if (
      !meta.sheets.length ||
      meta.sheets.map((s) => s.name).join('\0') !==
        parsed.sheets.map((s) => s.name).join('\0')
    ) {
      meta.sheets = parsed.sheets.map((s) => ({ name: s.name }));
      store.saveMeta(meta);
    }

    const sheets = applySuggestionsToSheets(parsed.sheets, meta.suggestions);
    cachedDoc = {
      hasDocument: true,
      filename: meta.filename,
      uploadedAt: meta.uploadedAt,
      sheets,
      comments: meta.comments,
      suggestions: meta.suggestions,
    };
    return cachedDoc;
  })();

  try {
    return await loadPromise;
  } finally {
    loadPromise = null;
  }
}

function broadcast(message, except) {
  const raw = JSON.stringify(message);
  for (const [ws] of clients) {
    if (ws !== except && ws.readyState === 1) {
      ws.send(raw);
    }
  }
}

function sendJson(res, status, body) {
  const data = JSON.stringify(body);
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': Buffer.byteLength(data),
    'Cache-Control': 'private, no-store',
  });
  res.end(data);
}

function serveStatic(req, res, urlPath) {
  let rel = decodeURIComponent(urlPath.split('?')[0]);
  if (rel === '/') rel = '/index.html';
  const filePath = path.normalize(path.join(PUBLIC_DIR, rel));
  if (!filePath.startsWith(PUBLIC_DIR)) {
    res.writeHead(403).end('Forbidden');
    return;
  }
  fs.readFile(filePath, (err, data) => {
    if (err) {
      res.writeHead(404).end('Not found');
      return;
    }
    const ext = path.extname(filePath);
    res.writeHead(200, {
      'Content-Type': MIME[ext] || 'application/octet-stream',
      'Cache-Control': 'no-cache',
    });
    res.end(data);
  });
}

function readBody(req, limit) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > limit) {
        reject(Object.assign(new Error('Payload too large'), { status: 413 }));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

/**
 * Minimal multipart/form-data parser for a single file field named "file".
 */
function parseMultipart(buffer, contentType) {
  const match = /boundary=(?:"([^"]+)"|([^;]+))/i.exec(contentType || '');
  if (!match) throw Object.assign(new Error('Missing boundary'), { status: 400 });
  const boundary = match[1] || match[2];
  const sep = Buffer.from('--' + boundary);
  const parts = [];
  let start = indexOf(buffer, sep, 0);
  while (start !== -1) {
    let next = indexOf(buffer, sep, start + sep.length);
    if (next === -1) break;
    let part = buffer.subarray(start + sep.length, next);
    if (part[0] === 13 && part[1] === 10) part = part.subarray(2);
    if (
      part.length >= 2 &&
      part[part.length - 2] === 13 &&
      part[part.length - 1] === 10
    ) {
      part = part.subarray(0, part.length - 2);
    }
    parts.push(part);
    start = next;
  }

  for (const part of parts) {
    const headerEnd = indexOf(part, Buffer.from('\r\n\r\n'), 0);
    if (headerEnd === -1) continue;
    const headerText = part.subarray(0, headerEnd).toString('utf8');
    const body = part.subarray(headerEnd + 4);
    if (!/name="file"/i.test(headerText)) continue;
    const filenameMatch = /filename="([^"]*)"/i.exec(headerText);
    const filename = filenameMatch
      ? path.basename(filenameMatch[1])
      : 'upload.xlsx';
    return { filename, buffer: body };
  }
  throw Object.assign(new Error('No file field found'), { status: 400 });
}

function indexOf(haystack, needle, from) {
  for (let i = from; i <= haystack.length - needle.length; i++) {
    let ok = true;
    for (let j = 0; j < needle.length; j++) {
      if (haystack[i + j] !== needle[j]) {
        ok = false;
        break;
      }
    }
    if (ok) return i;
  }
  return -1;
}

function newId() {
  return crypto.randomBytes(8).toString('hex');
}

/** Parse pathname without trusting the Host header (malformed Host must not crash). */
function pathnameOf(req) {
  try {
    return new URL(req.url || '/', 'http://127.0.0.1').pathname;
  } catch {
    const raw = String(req.url || '/');
    const noHash = raw.split('#')[0];
    const pathOnly = noHash.split('?')[0] || '/';
    return pathOnly.startsWith('/') ? pathOnly : '/' + pathOnly;
  }
}

async function handleApi(req, res, pathname) {
  if (req.method === 'GET' && pathname === '/api/me') {
    if (!isCursorHosted()) {
      sendJson(res, 200, {
        authRequired: false,
        verified: false,
        name: null,
        claimedName: null,
      });
      return;
    }
    const { getIdentity } = await identityApi();
    const identity = await getIdentity(req);
    if (!identity.verified || identity.kind === 'key' || identity.simulated) {
      sendJson(res, 200, {
        authRequired: true,
        verified: false,
        name: null,
        claimedName: null,
      });
      return;
    }
    sendJson(res, 200, {
      authRequired: true,
      verified: true,
      name: identity.name || '',
      claimedName: store.getReviewerName(identity.sub),
      simulated: false,
    });
    return;
  }

  if (req.method === 'POST' && pathname === '/api/reviewer') {
    if (!isCursorHosted()) {
      // Self-host: typed name only; no server-side claim registry.
      try {
        const raw = await readBody(req, 8 * 1024);
        const body = JSON.parse(raw.toString('utf8'));
        const name = authorFromBody(body);
        sendJson(res, 200, { name, authRequired: false });
      } catch (err) {
        sendJson(res, err.status || 400, {
          error: err.message || 'Could not set name',
        });
      }
      return;
    }
    const identity = await requirePerson(req, res);
    if (!identity) return;
    try {
      const raw = await readBody(req, 8 * 1024);
      const body = JSON.parse(raw.toString('utf8'));
      const name = store.claimReviewerName(identity.sub, body.name);
      sendJson(res, 200, { name, sub: identity.sub, authRequired: true });
    } catch (err) {
      sendJson(res, err.status || 400, {
        error: err.message || 'Could not claim name',
      });
    }
    return;
  }

  if (req.method === 'GET' && pathname === '/api/document') {
    sendJson(res, 200, await loadDocument());
    return;
  }

  if (req.method === 'GET' && pathname === '/api/download') {
    if (!store.hasWorkbook()) {
      sendJson(res, 404, { error: 'No document uploaded' });
      return;
    }
    const doc = await loadDocument();
    const buffer = await sheetsToBuffer(doc.sheets);
    const name = (doc.filename || 'workbook.xlsx').replace(/[^\w.\-]+/g, '_');
    res.writeHead(200, {
      'Content-Type': MIME['.xlsx'],
      'Content-Disposition': `attachment; filename="${name}"`,
      'Content-Length': buffer.length,
      'Cache-Control': 'private, no-store',
    });
    res.end(buffer);
    return;
  }

  if (req.method === 'GET' && pathname === '/api/export') {
    const meta = store.loadMeta();
    const exportDoc = buildExportDocument(meta);
    const format = String(
      new URL(req.url || '/', 'http://localhost').searchParams.get('format') ||
        'json'
    ).toLowerCase();

    if (format === 'xlsx' || format === 'excel') {
      const buffer = await buildExportXlsx(exportDoc);
      const base = (meta.filename || 'peer-review')
        .replace(/\.xlsx$/i, '')
        .replace(/[^\w.\-]+/g, '_');
      res.writeHead(200, {
        'Content-Type': MIME['.xlsx'],
        'Content-Disposition': `attachment; filename="${base}-comments.xlsx"`,
        'Content-Length': buffer.length,
        'Cache-Control': 'no-store',
      });
      res.end(buffer);
      return;
    }

    if (format === 'json' || format === '') {
      sendJson(res, 200, exportDoc);
      return;
    }

    sendJson(res, 400, {
      error: 'Unsupported format. Use format=json or format=xlsx',
    });
    return;
  }

  if (req.method === 'POST' && pathname === '/api/upload') {
    const gate = await hostedGate(req, res);
    if (gate === null) return;
    try {
      if (gate.hosted) {
        const meta = store.loadMeta();
        if (
          store.hasWorkbook() &&
          meta.uploaderSub &&
          meta.uploaderSub !== gate.identity.sub
        ) {
          sendJson(res, 403, {
            error:
              'Only the person who uploaded the current workbook can replace it',
          });
          return;
        }
      }

      const raw = await readBody(req, MAX_UPLOAD_BYTES);
      const { filename, buffer } = parseMultipart(
        raw,
        req.headers['content-type']
      );
      if (!/\.xlsx$/i.test(filename)) {
        sendJson(res, 400, { error: 'Only .xlsx files are supported' });
        return;
      }
      const parsed = await parseWorkbook(buffer);
      store.saveWorkbookBuffer(
        buffer,
        filename,
        parsed.sheets.map((s) => ({ name: s.name })),
        gate.hosted ? gate.identity.sub : null
      );
      const doc = await loadDocument(true);
      broadcast({ type: 'document', document: doc });
      sendJson(res, 200, doc);
    } catch (err) {
      const status = err.status || 500;
      sendJson(res, status, { error: err.message || 'Upload failed' });
    }
    return;
  }

  if (req.method === 'POST' && pathname === '/api/comments') {
    const gate = await hostedGate(req, res);
    if (gate === null) return;
    try {
      assertWriteRate(clientKey(req, gate.identity));
      const raw = await readBody(req, MAX_JSON_BODY_BYTES);
      const body = JSON.parse(raw.toString('utf8'));

      let author;
      let authorSub = null;
      if (gate.hosted) {
        author = store.getReviewerName(gate.identity.sub);
        if (!author) {
          sendJson(res, 400, {
            error: 'Claim a display name before commenting',
          });
          return;
        }
        authorSub = gate.identity.sub;
      } else {
        author = authorFromBody(body);
      }

      const sheet = String(body.sheet || '').trim();
      const text = String(body.text || '').trim().slice(0, 4000);
      const scope = body.scope === 'row' ? 'row' : 'cell';
      const row = Number(body.row);
      const col =
        body.col === undefined || body.col === null ? null : Number(body.col);
      const category = normalizeCategory(body.category);

      if (!sheet || !text || !Number.isFinite(row) || row < 1) {
        sendJson(res, 400, {
          error: 'sheet, text, and row are required',
        });
        return;
      }
      if (!category) {
        sendJson(res, 400, {
          error: 'category must be @min, @maj, or @cmt (min / maj / cmt)',
        });
        return;
      }
      if (
        scope === 'cell' &&
        (col === null || !Number.isFinite(col) || col < 0)
      ) {
        sendJson(res, 400, { error: 'col is required for cell comments' });
        return;
      }

      const comment = {
        id: newId(),
        author,
        authorSub,
        sheet,
        scope,
        row,
        col: scope === 'cell' ? col : null,
        category,
        categoryTag: categoryTag(category),
        text,
        createdAt: new Date().toISOString(),
      };
      store.addComment(comment);
      if (cachedDoc) cachedDoc.comments = store.loadMeta().comments;
      broadcast({ type: 'comment', comment });
      sendJson(res, 201, comment);
    } catch (err) {
      sendJson(res, err.status || 400, {
        error: err.message || 'Invalid comment',
      });
    }
    return;
  }

  if (req.method === 'POST' && pathname === '/api/suggestions') {
    const gate = await hostedGate(req, res);
    if (gate === null) return;
    try {
      assertWriteRate(clientKey(req, gate.identity));
      const raw = await readBody(req, MAX_JSON_BODY_BYTES);
      const body = JSON.parse(raw.toString('utf8'));

      let author;
      let authorSub = null;
      if (gate.hosted) {
        author = store.getReviewerName(gate.identity.sub);
        if (!author) {
          sendJson(res, 400, {
            error: 'Claim a display name before suggesting',
          });
          return;
        }
        authorSub = gate.identity.sub;
      } else {
        author = authorFromBody(body);
      }

      const sheet = String(body.sheet || '').trim();
      const text = String(body.text || '').trim().slice(0, 4000);
      const row = Number(body.row);

      if (!sheet || !text || !Number.isFinite(row) || row < 1) {
        sendJson(res, 400, {
          error: 'sheet, text, and row are required',
        });
        return;
      }

      const suggestion = {
        id: newId(),
        author,
        authorSub,
        sheet,
        row,
        text,
        createdAt: new Date().toISOString(),
      };
      store.addSuggestion(suggestion);
      const meta = store.loadMeta();
      let doc;
      if (cachedDoc && cachedDoc.hasDocument) {
        cachedDoc.suggestions = meta.suggestions;
        cachedDoc.comments = meta.comments;
        cachedDoc.sheets = applySuggestionsToSheets(
          cachedDoc.sheets,
          meta.suggestions
        );
        doc = cachedDoc;
      } else {
        doc = await loadDocument(true);
      }
      broadcast({ type: 'suggestion', suggestion, document: doc });
      sendJson(res, 201, { suggestion, document: doc });
    } catch (err) {
      sendJson(res, err.status || 400, {
        error: err.message || 'Invalid suggestion',
      });
    }
    return;
  }

  sendJson(res, 404, { error: 'Not found' });
}

const server = http.createServer(async (req, res) => {
  try {
    const pathname = pathnameOf(req);
    if (pathname.startsWith('/api/')) {
      await handleApi(req, res, pathname);
      return;
    }
    serveStatic(req, res, pathname);
  } catch (err) {
    console.error(err);
    if (!res.headersSent) {
      sendJson(res, 500, { error: 'Internal server error' });
    }
  }
});

const wss = new WebSocketServer({ server, path: '/ws' });

wss.on('connection', (ws) => {
  clients.set(ws, {});
  loadDocument()
    .then((document) => {
      if (ws.readyState === 1) {
        ws.send(JSON.stringify({ type: 'document', document }));
      }
    })
    .catch((err) => console.error(err));

  ws.on('message', (data) => {
    try {
      const msg = JSON.parse(String(data));
      if (msg.type === 'hello' && typeof msg.name === 'string') {
        clients.set(ws, { name: String(msg.name).trim().slice(0, 80) });
        broadcast({
          type: 'presence',
          reviewers: [...clients.values()]
            .map((c) => c.name)
            .filter(Boolean),
        });
      }
    } catch {
      // ignore malformed
    }
  });

  ws.on('close', () => {
    clients.delete(ws);
    broadcast({
      type: 'presence',
      reviewers: [...clients.values()].map((c) => c.name).filter(Boolean),
    });
  });
});

async function maybeSeedSample() {
  if (store.hasWorkbook()) return;
  const dataPath = path.join(__dirname, '..', 'sample', 'sample-data.json');
  if (!fs.existsSync(dataPath)) return;
  const data = JSON.parse(fs.readFileSync(dataPath, 'utf8'));
  const { buildFromData } = require('../scripts/make-sample');
  const buffer = await buildFromData(data);
  const parsed = await parseWorkbook(buffer);
  const filename = data.filename || 'sample-review.xlsx';
  store.saveWorkbookBuffer(
    buffer,
    filename,
    parsed.sheets.map((s) => ({ name: s.name })),
    null
  );
  console.log('Seeded sample workbook from sample/sample-data.json');
}

async function main() {
  await maybeSeedSample();
  await loadDocument(true);
  server.listen(PORT, () => {
    console.log(`Peer review server listening on http://localhost:${PORT}`);
  });
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
