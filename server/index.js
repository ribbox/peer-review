'use strict';

/**
 * Corporate self-host entry: Node HTTP + WebSocket.
 * Grok Build hosting uses Next.js App Router (app/api/*) instead — see web-handlers.js.
 */

const http = require('http');
const fs = require('fs');
const path = require('path');
const { WebSocketServer } = require('ws');
const store = require('./store');
const {
  handleMe,
  handleReviewsList,
  handleReviewDelete,
  handleDocumentGet,
  handleDownload,
  handleExport,
  handleUpload,
  handleReviewer,
  handleReleaseUpload,
  handleClearReview,
  handleComments,
  handleSuggestions,
  handleRowOks,
  handleWordMedia,
  ensureSeeded,
  loadDocument,
  publicDocument,
} = require('./web-handlers');

const PORT = Number(process.env.PORT) || 3847;
/** Bind address for LAN/Docker access. Override with HOST or LISTEN_HOST. */
const HOST =
  process.env.HOST ||
  process.env.LISTEN_HOST ||
  '0.0.0.0';
const PUBLIC_DIR = path.join(__dirname, '..', 'public');
const MAX_WS_CONNECTIONS = 100;
const MAX_WS_MESSAGE_BYTES = 8 * 1024;
const { basePathFromEnv, applyBasePathToHtml } = require('./base-path');
const PUBLIC_BASE_PATH = basePathFromEnv();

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

/** @type {Map<import('ws').WebSocket, { name?: string, sub?: string, reviewId?: string }>} */
const clients = new Map();

function isSelfHostOpen() {
  return (
    typeof process.env.PEER_REVIEW_SELF_HOST === 'string' &&
    process.env.PEER_REVIEW_SELF_HOST.trim() === '1'
  );
}

/** Fail closed unless PEER_REVIEW_SELF_HOST=1 (see web-handlers.js). */
function isCursorHosted() {
  return !isSelfHostOpen();
}

function pathnameOf(req) {
  try {
    return new URL(req.url || '/', 'http://127.0.0.1').pathname;
  } catch {
    const raw = String(req.url || '/');
    const pathOnly = raw.split('#')[0].split('?')[0] || '/';
    return pathOnly.startsWith('/') ? pathOnly : '/' + pathOnly;
  }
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
    const headers = {
      'Content-Type': MIME[ext] || 'application/octet-stream',
      'Cache-Control': 'no-cache',
    };
    // Inject <base href> so relative CSS/JS/API URLs work under /peer (Caddy handle_path).
    if (path.basename(filePath) === 'index.html') {
      const html = applyBasePathToHtml(data.toString('utf8'), PUBLIC_BASE_PATH);
      const body = Buffer.from(html, 'utf8');
      res.writeHead(200, { ...headers, 'Content-Length': body.length });
      res.end(body);
      return;
    }
    res.writeHead(200, headers);
    res.end(data);
  });
}

function broadcast(message, except, reviewId) {
  const raw = JSON.stringify(message);
  const scope = reviewId ? String(reviewId) : null;
  for (const [ws, meta] of clients) {
    if (ws === except || ws.readyState !== 1) continue;
    if (scope && meta.reviewId && meta.reviewId !== scope) continue;
    ws.send(raw);
  }
}

function presenceFor(reviewId) {
  const names = [];
  for (const meta of clients.values()) {
    if (!meta.name) continue;
    if (reviewId && meta.reviewId && meta.reviewId !== reviewId) continue;
    if (reviewId && !meta.reviewId) continue;
    names.push(meta.name);
  }
  return names;
}

async function nodeReqToWebRequest(req) {
  const host = req.headers.host || '127.0.0.1';
  const url = new URL(req.url || '/', `http://${host}`);
  const headers = new Headers();
  for (const [key, value] of Object.entries(req.headers)) {
    if (value == null) continue;
    if (Array.isArray(value)) value.forEach((v) => headers.append(key, v));
    else headers.set(key, value);
  }
  const method = req.method || 'GET';
  if (method === 'GET' || method === 'HEAD') {
    return new Request(url, { method, headers });
  }
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  const body = Buffer.concat(chunks);
  return new Request(url, { method, headers, body });
}

async function sendWebResponse(res, response) {
  const headers = {};
  response.headers.forEach((value, key) => {
    headers[key] = value;
  });
  const buf = Buffer.from(await response.arrayBuffer());
  res.writeHead(response.status, headers);
  res.end(buf);
}

async function handleApi(req, res, pathname) {
  const request = await nodeReqToWebRequest(req);
  let response;
  if (req.method === 'GET' && pathname === '/api/me') {
    response = await handleMe(request);
  } else if (req.method === 'GET' && pathname === '/api/reviews') {
    response = await handleReviewsList(request);
  } else if (req.method === 'DELETE' && pathname.startsWith('/api/reviews/')) {
    const id = pathname.slice('/api/reviews/'.length);
    response = await handleReviewDelete(request, id);
    if (response.ok) {
      try {
        const body = await response.clone().json();
        broadcast(
          { type: 'reviews', reviews: body.reviews, deleted: body.reviewId },
          null,
          null
        );
      } catch (err) {
        console.error(err);
      }
    }
  } else if (req.method === 'GET' && pathname === '/api/document') {
    response = await handleDocumentGet(request);
  } else if (req.method === 'GET' && pathname === '/api/download') {
    response = await handleDownload(request);
  } else if (req.method === 'GET' && pathname === '/api/export') {
    response = await handleExport(request);
  } else if (req.method === 'POST' && pathname === '/api/upload') {
    response = await handleUpload(request);
    if (response.ok) {
      try {
        const body = await response.clone().json();
        const reviewId = body.reviewId;
        broadcast(
          { type: 'document', document: body, reviews: body.reviews },
          null,
          reviewId
        );
        broadcast({ type: 'reviews', reviews: body.reviews }, null, null);
      } catch (err) {
        console.error(err);
      }
    }
  } else if (req.method === 'POST' && pathname === '/api/reviewer') {
    response = await handleReviewer(request);
  } else if (req.method === 'POST' && pathname === '/api/release-upload') {
    response = await handleReleaseUpload(request);
  } else if (req.method === 'POST' && pathname === '/api/clear-review') {
    response = await handleClearReview(request);
    if (response.ok) {
      try {
        const body = await response.clone().json();
        broadcast(
          { type: 'document', document: body },
          null,
          body.reviewId || null
        );
      } catch (err) {
        console.error(err);
      }
    }
  } else if (req.method === 'POST' && pathname === '/api/comments') {
    response = await handleComments(request);
    if (response.ok) {
      try {
        const comment = await response.clone().json();
        broadcast(
          { type: 'comment', comment, reviewId: comment.reviewId },
          null,
          comment.reviewId
        );
      } catch (err) {
        console.error(err);
      }
    }
  } else if (req.method === 'POST' && pathname === '/api/suggestions') {
    response = await handleSuggestions(request);
    if (response.ok) {
      try {
        const body = await response.clone().json();
        broadcast(
          {
            type: 'suggestion',
            suggestion: body.suggestion,
            document: body.document,
            reviewId: body.reviewId,
          },
          null,
          body.reviewId
        );
      } catch (err) {
        console.error(err);
      }
    }
  } else if (req.method === 'POST' && pathname === '/api/oks') {
    response = await handleRowOks(request);
    if (response.ok) {
      try {
        const body = await response.clone().json();
        broadcast(
          {
            type: 'rowOk',
            ok: body.ok,
            rowOk: body.rowOk,
            document: body.document,
            reviewId: body.reviewId,
          },
          null,
          body.reviewId
        );
      } catch (err) {
        console.error(err);
      }
    }
  } else if (req.method === 'GET' && pathname.startsWith('/api/word-media/')) {
    const id = pathname.slice('/api/word-media/'.length);
    response = await handleWordMedia(request, id);
  } else {
    response = Response.json(
      { error: 'Not found' },
      { status: 404, headers: { 'Cache-Control': 'private, no-store' } }
    );
  }
  await sendWebResponse(res, response);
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
      const data = JSON.stringify({ error: 'Internal server error' });
      res.writeHead(500, {
        'Content-Type': 'application/json; charset=utf-8',
        'Cache-Control': 'private, no-store',
      });
      res.end(data);
    }
  }
});

const wss = new WebSocketServer({
  server,
  path: '/ws',
  maxPayload: MAX_WS_MESSAGE_BYTES,
  verifyClient(info, done) {
    if (wss.clients.size >= MAX_WS_CONNECTIONS) {
      done(false, 503, 'Too many connections');
      return;
    }
    if (!isCursorHosted()) {
      done(true);
      return;
    }
    import('../cursor/identity.js')
      .then(({ getIdentity }) => getIdentity(info.req))
      .then((identity) => {
        if (
          !identity.verified ||
          identity.simulated ||
          identity.kind === 'key'
        ) {
          // Public hosted often has no person JWT — allow WS in name-only mode.
          done(true);
          return;
        }
        info.req.peerIdentity = identity;
        done(true);
      })
      .catch(() => done(false, 500, 'Auth error'));
  },
});

wss.on('connection', (ws, req) => {
  const identity = req && req.peerIdentity;
  clients.set(ws, {
    name: undefined,
    reviewId: undefined,
    sub: identity && identity.sub ? identity.sub : undefined,
  });

  store
    .listReviews()
    .then((reviews) => {
      if (ws.readyState === 1) {
        ws.send(JSON.stringify({ type: 'reviews', reviews }));
      }
    })
    .catch((err) => console.error(err));

  ws.on('error', (err) => {
    console.warn('WebSocket error:', err && err.message ? err.message : err);
  });

  ws.on('message', (data) => {
    const size = Buffer.isBuffer(data)
      ? data.length
      : Array.isArray(data)
        ? data.reduce((n, part) => n + part.length, 0)
        : Buffer.byteLength(String(data));
    if (size > MAX_WS_MESSAGE_BYTES) {
      ws.close(1009, 'Message too large');
      return;
    }
    try {
      const msg = JSON.parse(
        Buffer.isBuffer(data) ? data.toString('utf8') : String(data)
      );
      if (msg.type === 'hello' && typeof msg.name === 'string') {
        const prev = clients.get(ws) || {};
        const reviewId =
          typeof msg.reviewId === 'string' && msg.reviewId.trim()
            ? msg.reviewId.trim()
            : prev.reviewId;
        clients.set(ws, {
          ...prev,
          name: String(msg.name).trim().slice(0, 80),
          reviewId,
        });
        if (reviewId) {
          loadDocument(reviewId)
            .then((document) => {
              if (ws.readyState === 1) {
                ws.send(
                  JSON.stringify({
                    type: 'document',
                    document: publicDocument(document),
                  })
                );
              }
            })
            .catch((err) => console.error(err));
          broadcast(
            {
              type: 'presence',
              reviewId,
              reviewers: presenceFor(reviewId),
            },
            null,
            reviewId
          );
        }
      } else if (msg.type === 'join' && typeof msg.reviewId === 'string') {
        const prev = clients.get(ws) || {};
        const reviewId = String(msg.reviewId).trim();
        const prevReview = prev.reviewId;
        clients.set(ws, { ...prev, reviewId });
        if (prevReview && prevReview !== reviewId) {
          broadcast(
            {
              type: 'presence',
              reviewId: prevReview,
              reviewers: presenceFor(prevReview),
            },
            null,
            prevReview
          );
        }
        loadDocument(reviewId)
          .then((document) => {
            if (ws.readyState === 1) {
              ws.send(
                JSON.stringify({
                  type: 'document',
                  document: publicDocument(document),
                })
              );
            }
          })
          .catch((err) => console.error(err));
        broadcast(
          {
            type: 'presence',
            reviewId,
            reviewers: presenceFor(reviewId),
          },
          null,
          reviewId
        );
      }
    } catch {
      // ignore malformed
    }
  });

  ws.on('close', () => {
    const prev = clients.get(ws);
    clients.delete(ws);
    if (prev && prev.reviewId) {
      broadcast(
        {
          type: 'presence',
          reviewId: prev.reviewId,
          reviewers: presenceFor(prev.reviewId),
        },
        null,
        prev.reviewId
      );
    }
  });
});

async function main() {
  await ensureSeeded();
  server.listen(PORT, HOST, () => {
    const publicPath = PUBLIC_BASE_PATH || '';
    console.log(
      `Peer review server listening on http://${HOST}:${PORT}` +
        (HOST === '0.0.0.0' || HOST === '::'
          ? ` (reachable via this host's LAN IP, e.g. http://192.168.x.x:${PORT})`
          : '')
    );
    if (publicPath) {
      console.log(
        `Public base path ${publicPath}/ (set PEER_REVIEW_BASE_PATH for reverse-proxy subpaths)`
      );
    }
  });
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
