'use strict';

/**
 * Web-standard Request/Response handlers for Grok Build / Next.js hosting.
 * Self-host continues to use server/index.js (Node http + WebSocket).
 */

const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const store = require('./store');
const {
  parseWorkbook,
  applySuggestionsToSheets,
  sheetsToBuffer,
} = require('./workbook');
const { parseDocx, WORD_SHEET, getWordMedia } = require('./word');
const {
  normalizeCategory,
  categoryTag,
  buildExportDocument,
  buildExportXlsx,
} = require('./export');

const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const MAX_UPLOAD_BYTES = 25 * 1024 * 1024;
const MAX_JSON_BODY_BYTES = 8 * 1024;
const WRITE_RATE_WINDOW_MS = 60_000;
const WRITE_RATE_MAX = 60;
const UPLOAD_RATE_WINDOW_MS = 60_000;
const UPLOAD_RATE_MAX = 6;
const EXPORT_RATE_WINDOW_MS = 60_000;
const EXPORT_RATE_MAX = 12;

/** @type {Map<string, { start: number, count: number }>} */
const writeBuckets = globalThis.__prWriteBuckets || (globalThis.__prWriteBuckets = new Map());
/** @type {Map<string, { start: number, count: number }>} */
const uploadBuckets = globalThis.__prUploadBuckets || (globalThis.__prUploadBuckets = new Map());
/** @type {Map<string, { start: number, count: number }>} */
const exportBuckets = globalThis.__prExportBuckets || (globalThis.__prExportBuckets = new Map());

let cachedDoc = null;
let loadPromise = null;
let identityMod = null;
let seeded = false;

const XLSX_MIME =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function json(status, body) {
  return Response.json(body, {
    status,
    headers: { 'Cache-Control': 'private, no-store' },
  });
}

function binary(status, buffer, filename, contentType) {
  return new Response(buffer, {
    status,
    headers: {
      'Content-Type': contentType,
      'Content-Disposition': `attachment; filename="${filename}"`,
      'Cache-Control': 'private, no-store',
    },
  });
}

function clientKey(_request, identity) {
  if (identity && identity.sub) return `sub:${identity.sub}`;
  // Do not trust client-supplied X-Forwarded-For / X-Real-IP for rate limits.
  return 'shared:anonymous';
}

function assertRate(buckets, key, windowMs, max, message) {
  const now = Date.now();
  let bucket = buckets.get(key);
  if (!bucket || now - bucket.start > windowMs) {
    bucket = { start: now, count: 0 };
    buckets.set(key, bucket);
  }
  bucket.count += 1;
  if (bucket.count > max) {
    const err = new Error(message);
    err.status = 429;
    throw err;
  }
}

/**
 * Corporate intranet opt-in: name-only, no Cursor JWT.
 * Must be set explicitly (`PEER_REVIEW_SELF_HOST=1`); missing env never opens the app.
 */
function isSelfHostOpen() {
  return (
    typeof process.env.PEER_REVIEW_SELF_HOST === 'string' &&
    process.env.PEER_REVIEW_SELF_HOST.trim() === '1'
  );
}

/**
 * Fail closed: unless self-host is opted in, treat as hosted and require a
 * verified Cursor person (covers Grok/Vercel and any ambiguous env).
 */
function isCursorHosted() {
  return !isSelfHostOpen();
}

async function identityApi() {
  if (!identityMod) {
    identityMod = await import('../cursor/identity.js');
  }
  return identityMod;
}

/**
 * Self-host (PEER_REVIEW_SELF_HOST=1): open (name-only).
 * Otherwise: require a verified non-simulated Cursor person JWT for every
 * document read/write. Public hosts without person tokens get 401.
 */
async function accessMode(request) {
  if (isSelfHostOpen()) return { mode: 'open', identity: null };
  const { getIdentity } = await identityApi();
  const identity = await getIdentity(request);
  if (
    identity.verified &&
    !identity.simulated &&
    identity.kind === 'person'
  ) {
    return { mode: 'identity', identity };
  }
  return {
    mode: 'denied',
    identity: null,
    response: json(401, {
      error: 'Sign-in required',
      reason: identity.verified
        ? identity.kind === 'key'
          ? 'key_not_allowed'
          : 'simulated_identity'
        : identity.reason || 'missing_header',
    }),
  };
}

function stripAuthorSub(item) {
  if (!item || typeof item !== 'object') return item;
  const { authorSub: _a, ...rest } = item;
  return rest;
}

function publicDocument(doc) {
  if (!doc) return doc;
  return {
    ...doc,
    comments: (doc.comments || []).map(stripAuthorSub),
    suggestions: (doc.suggestions || []).map(stripAuthorSub),
    rowOks: (doc.rowOks || []).map(stripAuthorSub),
  };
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

function newId() {
  return crypto.randomBytes(8).toString('hex');
}

async function assertHostedOwner(identity, actionLabel) {
  const meta = await store.loadMeta();
  if (!meta.uploaderSub) {
    const err = new Error(
      `No workbook owner is set; only the uploader can ${actionLabel}`
    );
    err.status = 403;
    throw err;
  }
  if (meta.uploaderSub !== identity.sub) {
    const err = new Error(`Only the workbook owner can ${actionLabel}`);
    err.status = 403;
    throw err;
  }
  return meta;
}

async function loadDocument(force) {
  if (cachedDoc && !force) return cachedDoc;
  if (loadPromise && !force) return loadPromise;
  loadPromise = (async () => {
    const meta = await store.loadMeta();
    if (!(await store.hasWorkbook())) {
      cachedDoc = {
        hasDocument: false,
        kind: meta.kind || 'workbook',
        filename: null,
        uploadedAt: null,
        sheets: [],
        paragraphs: [],
        comments: meta.comments,
        suggestions: meta.suggestions,
        rowOks: meta.rowOks,
      };
      return cachedDoc;
    }
    const buffer = await store.readWorkbookBuffer();
    const kind =
      meta.kind === 'word' || /\.docx$/i.test(meta.filename || '')
        ? 'word'
        : 'workbook';

    if (kind === 'word') {
      const parsed = await parseDocx(buffer);
      if (!meta.sheets.length || meta.sheets[0].name !== WORD_SHEET) {
        meta.sheets = [{ name: WORD_SHEET }];
        meta.kind = 'word';
        await store.saveMeta(meta);
      }
      cachedDoc = {
        hasDocument: true,
        kind: 'word',
        filename: meta.filename,
        uploadedAt: meta.uploadedAt,
        sheets: [{ name: WORD_SHEET }],
        paragraphs: parsed.paragraphs,
        comments: meta.comments,
        suggestions: meta.suggestions,
        rowOks: meta.rowOks,
      };
      return cachedDoc;
    }

    const parsed = await parseWorkbook(buffer);
    if (
      !meta.sheets.length ||
      meta.sheets.map((s) => s.name).join('\0') !==
        parsed.sheets.map((s) => s.name).join('\0')
    ) {
      meta.sheets = parsed.sheets.map((s) => ({ name: s.name }));
      meta.kind = 'workbook';
      await store.saveMeta(meta);
    }
    cachedDoc = {
      hasDocument: true,
      kind: 'workbook',
      filename: meta.filename,
      uploadedAt: meta.uploadedAt,
      sheets: applySuggestionsToSheets(parsed.sheets, meta.suggestions),
      paragraphs: [],
      comments: meta.comments,
      suggestions: meta.suggestions,
      rowOks: meta.rowOks,
    };
    return cachedDoc;
  })();
  try {
    return await loadPromise;
  } finally {
    loadPromise = null;
  }
}

async function ensureSeeded() {
  if (seeded) return;
  seeded = true;
  // Hosted: never seed an unowned workbook (that would let any signed-in
  // person replace it and wipe reviews). Empty state until someone uploads.
  if (isCursorHosted()) return;
  if (await store.hasWorkbook()) return;
  try {
    const dataPath = path.join(__dirname, '..', 'sample', 'sample-data.json');
    if (!fs.existsSync(dataPath)) return;
    const data = JSON.parse(fs.readFileSync(dataPath, 'utf8'));
    const { buildFromData } = require('../scripts/make-sample');
    const buffer = await buildFromData(data);
    const parsed = await parseWorkbook(buffer);
    await store.saveWorkbookBuffer(
      buffer,
      data.filename || 'sample-review.xlsx',
      {
        kind: 'workbook',
        sheets: parsed.sheets.map((s) => ({ name: s.name })),
      },
      null
    );
    cachedDoc = null;
  } catch (err) {
    console.warn('Sample seed skipped:', err.message || err);
  }
}

function parseMultipart(buffer, contentType) {
  const match = /boundary=(?:"([^"]+)"|([^;]+))/i.exec(contentType || '');
  if (!match) {
    const err = new Error('Missing boundary');
    err.status = 400;
    throw err;
  }
  const boundary = match[1] || match[2];
  const sep = Buffer.from('--' + boundary);
  const parts = [];
  let start = indexOf(buffer, sep, 0);
  while (start !== -1) {
    const next = indexOf(buffer, sep, start + sep.length);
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
  const err = new Error('No file field found');
  err.status = 400;
  throw err;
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

async function handleMe(request) {
  await ensureSeeded();
  if (!isCursorHosted()) {
    return json(200, {
      authRequired: false,
      verified: false,
      name: null,
      claimedName: null,
    });
  }
  const { getIdentity } = await identityApi();
  const identity = await getIdentity(request);
  if (!identity.verified || identity.kind === 'key' || identity.simulated) {
    // Hosted collaboration needs a person JWT (private/team visibility).
    return json(200, {
      authRequired: true,
      verified: false,
      name: null,
      claimedName: null,
    });
  }
  return json(200, {
    authRequired: true,
    verified: true,
    name: identity.name || '',
    claimedName: await store.getReviewerName(identity.sub),
    simulated: false,
  });
}

async function handleDocumentGet(request) {
  await ensureSeeded();
  const access = await accessMode(request);
  if (access.mode === 'denied') return access.response;
  return json(200, publicDocument(await loadDocument()));
}

async function handleDownload(request) {
  await ensureSeeded();
  try {
    const access = await accessMode(request);
    if (access.mode === 'denied') return access.response;
    assertRate(
      exportBuckets,
      clientKey(request, access.identity),
      EXPORT_RATE_WINDOW_MS,
      EXPORT_RATE_MAX,
      'Too many downloads; try again shortly'
    );
    if (!(await store.hasWorkbook())) {
      return json(404, { error: 'No document uploaded' });
    }
    const doc = await loadDocument();
    const name = (doc.filename || 'workbook.xlsx').replace(/[^\w.\-]+/g, '_');
    if (doc.kind === 'word') {
      const raw = await store.readWorkbookBuffer();
      return binary(200, raw, name, DOCX_MIME);
    }
    const buffer = await sheetsToBuffer(doc.sheets);
    return binary(200, buffer, name, XLSX_MIME);
  } catch (err) {
    return json(err.status || 500, { error: err.message || 'Download failed' });
  }
}

async function handleExport(request) {
  await ensureSeeded();
  try {
    const access = await accessMode(request);
    if (access.mode === 'denied') return access.response;
    assertRate(
      exportBuckets,
      clientKey(request, access.identity),
      EXPORT_RATE_WINDOW_MS,
      EXPORT_RATE_MAX,
      'Too many downloads; try again shortly'
    );
    const meta = await store.loadMeta();
    const exportDoc = buildExportDocument(meta);
    exportDoc.comments = (exportDoc.comments || []).map((entry) => {
      const cleaned = stripAuthorSub(entry);
      if (Array.isArray(cleaned.suggestions)) {
        cleaned.suggestions = cleaned.suggestions.map(stripAuthorSub);
      }
      return cleaned;
    });
    const format = String(
      new URL(request.url).searchParams.get('format') || 'json'
    ).toLowerCase();
    if (format === 'xlsx' || format === 'excel') {
      const buffer = await buildExportXlsx(exportDoc);
      const base = (meta.filename || 'peer-review')
        .replace(/\.xlsx$/i, '')
        .replace(/[^\w.\-]+/g, '_');
      return binary(200, buffer, `${base}-comments.xlsx`, XLSX_MIME);
    }
    if (format === 'json' || format === '') {
      return json(200, exportDoc);
    }
    return json(400, {
      error: 'Unsupported format. Use format=json or format=xlsx',
    });
  } catch (err) {
    return json(err.status || 500, { error: err.message || 'Export failed' });
  }
}

async function handleUpload(request) {
  await ensureSeeded();
  try {
    const access = await accessMode(request);
    if (access.mode === 'denied') return access.response;
    assertRate(
      uploadBuckets,
      clientKey(request, access.identity),
      UPLOAD_RATE_WINDOW_MS,
      UPLOAD_RATE_MAX,
      'Too many uploads; try again shortly'
    );

    const has = await store.hasWorkbook();
    const meta = await store.loadMeta();
    let nextOwner = null;

    if (access.mode === 'identity') {
      // Only the recorded owner may replace. Unowned existing workbooks
      // cannot be claimed (closes the seed / release hole).
      if (has) {
        if (!meta.uploaderSub || meta.uploaderSub !== access.identity.sub) {
          return json(403, {
            error: 'Only the person who uploaded this workbook can replace it',
          });
        }
      }
      nextOwner = access.identity.sub;
    }
    // Self-host (open): name-only, no ownership lock — nextOwner stays null.

    const ab = await request.arrayBuffer();
    if (ab.byteLength > MAX_UPLOAD_BYTES) {
      return json(413, { error: 'Payload too large' });
    }
    const raw = Buffer.from(ab);
    const { filename, buffer } = parseMultipart(
      raw,
      request.headers.get('content-type')
    );
    const isDocx = /\.docx$/i.test(filename);
    const isXlsx = /\.xlsx$/i.test(filename);
    if (!isDocx && !isXlsx) {
      return json(400, { error: 'Only .xlsx or .docx files are supported' });
    }

    if (isDocx) {
      const parsed = await parseDocx(buffer);
      await store.saveWorkbookBuffer(
        buffer,
        filename,
        { kind: 'word', sheets: [{ name: WORD_SHEET }] },
        nextOwner
      );
      // Touch cache with parsed paragraph count for logging clarity.
      void parsed.paragraphs.length;
    } else {
      const parsed = await parseWorkbook(buffer);
      await store.saveWorkbookBuffer(
        buffer,
        filename,
        {
          kind: 'workbook',
          sheets: parsed.sheets.map((s) => ({ name: s.name })),
        },
        nextOwner
      );
    }
    cachedDoc = null;
    const doc = publicDocument(await loadDocument(true));
    return json(200, doc);
  } catch (err) {
    return json(err.status || 500, { error: err.message || 'Upload failed' });
  }
}

async function handleReviewer(request) {
  await ensureSeeded();
  try {
    const access = await accessMode(request);
    if (access.mode === 'denied') return access.response;
    const body = await request.json();
    if (access.mode !== 'identity') {
      const name = authorFromBody(body);
      return json(200, { name, authRequired: false });
    }
    const name = await store.claimReviewerName(access.identity.sub, body.name);
    return json(200, {
      name,
      sub: access.identity.sub,
      authRequired: true,
    });
  } catch (err) {
    return json(err.status || 400, {
      error: err.message || 'Could not set name',
    });
  }
}

async function handleReleaseUpload(request) {
  await ensureSeeded();
  // Disabled: releasing ownership recreated an unowned workbook any signed-in
  // person could seize. Self-host has no ownership lock anyway.
  if (!isCursorHosted()) {
    return json(200, {
      released: false,
      authRequired: false,
      uploaderSub: null,
    });
  }
  return json(403, {
    error: 'Ownership transfer is disabled',
    released: false,
  });
}

async function handleClearReview(request) {
  await ensureSeeded();
  try {
    const access = await accessMode(request);
    if (access.mode === 'denied') return access.response;
    assertRate(
      writeBuckets,
      clientKey(request, access.identity),
      WRITE_RATE_WINDOW_MS,
      WRITE_RATE_MAX,
      'Too many writes; try again shortly'
    );
    if (access.mode === 'identity') {
      const meta = await store.loadMeta();
      if (!meta.uploaderSub || meta.uploaderSub !== access.identity.sub) {
        return json(403, {
          error: 'Only the workbook owner can clear review data',
        });
      }
    }
    await store.clearReviewData();
    cachedDoc = null;
    return json(200, publicDocument(await loadDocument(true)));
  } catch (err) {
    return json(err.status || 400, {
      error: err.message || 'Could not clear review data',
    });
  }
}

async function handleComments(request) {
  await ensureSeeded();
  try {
    const access = await accessMode(request);
    if (access.mode === 'denied') return access.response;
    assertRate(
      writeBuckets,
      clientKey(request, access.identity),
      WRITE_RATE_WINDOW_MS,
      WRITE_RATE_MAX,
      'Too many writes; try again shortly'
    );
    const raw = Buffer.from(await request.arrayBuffer());
    if (raw.length > MAX_JSON_BODY_BYTES) {
      return json(413, { error: 'Payload too large' });
    }
    const body = JSON.parse(raw.toString('utf8'));
    let author;
    let authorSub = null;
    if (access.mode === 'identity') {
      author = await store.getReviewerName(access.identity.sub);
      if (!author) {
        return json(400, { error: 'Claim a display name before commenting' });
      }
      authorSub = access.identity.sub;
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
      return json(400, { error: 'sheet, text, and row are required' });
    }
    if (!category) {
      return json(400, {
        error: 'category must be @min, @maj, or @cmt (min / maj / cmt)',
      });
    }
    if (
      scope === 'cell' &&
      (col === null || !Number.isFinite(col) || col < 0)
    ) {
      return json(400, { error: 'col is required for cell comments' });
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
    await store.addComment(comment);
    if (cachedDoc) cachedDoc.comments = (await store.loadMeta()).comments;
    return json(201, stripAuthorSub(comment));
  } catch (err) {
    return json(err.status || 400, {
      error: err.message || 'Invalid comment',
    });
  }
}

async function handleSuggestions(request) {
  await ensureSeeded();
  try {
    const access = await accessMode(request);
    if (access.mode === 'denied') return access.response;
    assertRate(
      writeBuckets,
      clientKey(request, access.identity),
      WRITE_RATE_WINDOW_MS,
      WRITE_RATE_MAX,
      'Too many writes; try again shortly'
    );
    const raw = Buffer.from(await request.arrayBuffer());
    if (raw.length > MAX_JSON_BODY_BYTES) {
      return json(413, { error: 'Payload too large' });
    }
    const body = JSON.parse(raw.toString('utf8'));
    let author;
    let authorSub = null;
    if (access.mode === 'identity') {
      author = await store.getReviewerName(access.identity.sub);
      if (!author) {
        return json(400, { error: 'Claim a display name before suggesting' });
      }
      authorSub = access.identity.sub;
    } else {
      author = authorFromBody(body);
    }
    const sheet = String(body.sheet || '').trim();
    const text = String(body.text || '').trim().slice(0, 4000);
    const row = Number(body.row);
    if (!sheet || !text || !Number.isFinite(row) || row < 1) {
      return json(400, { error: 'sheet, text, and row are required' });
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
    await store.addSuggestion(suggestion);
    cachedDoc = null;
    const doc = publicDocument(await loadDocument(true));
    return json(201, {
      suggestion: stripAuthorSub(suggestion),
      document: doc,
    });
  } catch (err) {
    return json(err.status || 400, {
      error: err.message || 'Invalid suggestion',
    });
  }
}

async function handleWordMedia(request, id) {
  await ensureSeeded();
  try {
    const access = await accessMode(request);
    if (access.mode === 'denied') return access.response;
    const safeId = String(id || '').replace(/[^a-f0-9]/gi, '');
    if (!safeId || safeId.length < 8) {
      return json(404, { error: 'Not found' });
    }
    const item = getWordMedia(safeId);
    if (!item) {
      return json(404, { error: 'Media not found (re-upload the document)' });
    }
    return new Response(item.buffer, {
      status: 200,
      headers: {
        'Content-Type': item.mime,
        'Cache-Control': 'private, max-age=3600',
      },
    });
  } catch (err) {
    return json(err.status || 500, {
      error: err.message || 'Media error',
    });
  }
}

async function handleRowOks(request) {
  await ensureSeeded();
  try {
    const access = await accessMode(request);
    if (access.mode === 'denied') return access.response;
    assertRate(
      writeBuckets,
      clientKey(request, access.identity),
      WRITE_RATE_WINDOW_MS,
      WRITE_RATE_MAX,
      'Too many writes; try again shortly'
    );
    const raw = Buffer.from(await request.arrayBuffer());
    if (raw.length > MAX_JSON_BODY_BYTES) {
      return json(413, { error: 'Payload too large' });
    }
    const body = JSON.parse(raw.toString('utf8'));
    let author;
    let authorSub = null;
    if (access.mode === 'identity') {
      author = await store.getReviewerName(access.identity.sub);
      if (!author) {
        return json(400, { error: 'Claim a display name before marking OK' });
      }
      authorSub = access.identity.sub;
    } else {
      author = authorFromBody(body);
    }
    const sheet = String(body.sheet || '').trim();
    const row = Number(body.row);
    const ok = body.ok !== false && body.ok !== 'false' && body.ok !== 0;
    if (!sheet || !Number.isFinite(row) || row < 1) {
      return json(400, { error: 'sheet and row are required' });
    }
    const entry = {
      id: newId(),
      author,
      authorSub,
      sheet,
      row,
      createdAt: new Date().toISOString(),
    };
    const saved = await store.setRowOk(entry, Boolean(ok));
    cachedDoc = null;
    const doc = publicDocument(await loadDocument(true));
    return json(ok ? 201 : 200, {
      ok: Boolean(ok),
      rowOk: saved ? stripAuthorSub(saved) : null,
      document: doc,
    });
  } catch (err) {
    return json(err.status || 400, {
      error: err.message || 'Invalid row OK',
    });
  }
}

module.exports = {
  handleMe,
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
};
