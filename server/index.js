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

/** @type {Map<import('ws').WebSocket, { name?: string }>} */
const clients = new Map();

let cachedDoc = null;
let loadPromise = null;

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
    'Cache-Control': 'no-store',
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

async function handleApi(req, res, pathname) {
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
    try {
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
        parsed.sheets.map((s) => ({ name: s.name }))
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
    try {
      const raw = await readBody(req, 64 * 1024);
      const body = JSON.parse(raw.toString('utf8'));
      const author = String(body.author || '').trim();
      const sheet = String(body.sheet || '').trim();
      const text = String(body.text || '').trim();
      const scope = body.scope === 'row' ? 'row' : 'cell';
      const row = Number(body.row);
      const col =
        body.col === undefined || body.col === null ? null : Number(body.col);
      const category = normalizeCategory(body.category);

      if (!author || !sheet || !text || !Number.isFinite(row) || row < 1) {
        sendJson(res, 400, {
          error: 'author, sheet, text, and row are required',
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
      sendJson(res, 400, { error: err.message || 'Invalid comment' });
    }
    return;
  }

  if (req.method === 'POST' && pathname === '/api/suggestions') {
    try {
      const raw = await readBody(req, 64 * 1024);
      const body = JSON.parse(raw.toString('utf8'));
      const author = String(body.author || '').trim();
      const sheet = String(body.sheet || '').trim();
      const text = String(body.text || '').trim();
      const row = Number(body.row);

      if (!author || !sheet || !text || !Number.isFinite(row) || row < 1) {
        sendJson(res, 400, {
          error: 'author, sheet, text, and row are required',
        });
        return;
      }

      const suggestion = {
        id: newId(),
        author,
        sheet,
        row,
        text,
        createdAt: new Date().toISOString(),
      };
      store.addSuggestion(suggestion);
      const doc = await loadDocument(true);
      broadcast({ type: 'suggestion', suggestion, document: doc });
      sendJson(res, 201, { suggestion, document: doc });
    } catch (err) {
      sendJson(res, 400, { error: err.message || 'Invalid suggestion' });
    }
    return;
  }

  sendJson(res, 404, { error: 'Not found' });
}

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url || '/', `http://${req.headers.host || 'localhost'}`);
  try {
    if (url.pathname.startsWith('/api/')) {
      await handleApi(req, res, url.pathname);
      return;
    }
    serveStatic(req, res, url.pathname);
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
  const samplePath = path.join(__dirname, '..', 'sample', 'sample-review.xlsx');
  if (!fs.existsSync(samplePath)) return;
  const buffer = fs.readFileSync(samplePath);
  const parsed = await parseWorkbook(buffer);
  store.saveWorkbookBuffer(
    buffer,
    'sample-review.xlsx',
    parsed.sheets.map((s) => ({ name: s.name }))
  );
  console.log('Seeded sample workbook from sample/sample-review.xlsx');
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
