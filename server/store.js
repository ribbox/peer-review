'use strict';

const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const { normalizeCategory, categoryTag } = require('./export');
const { sql, useDatabase } = require('./db');

const DATA_DIR = path.join(__dirname, '..', 'data');
const APP_PATH = path.join(DATA_DIR, 'app.json');
const LEGACY_META_PATH = path.join(DATA_DIR, 'document.json');
const LEGACY_WORKBOOK_PATH = path.join(DATA_DIR, 'workbook.xlsx');
const REVIEWS_DIR = path.join(DATA_DIR, 'reviews');
const INDEX_PATH = path.join(REVIEWS_DIR, 'index.json');

const MAX_REVIEWS = 40;
const MAX_COMMENTS = 2_000;
const MAX_SUGGESTIONS = 2_000;
const MAX_ROW_OKS = 5_000;
const MAX_COMMENTS_PER_AUTHOR = 100;
const MAX_SUGGESTIONS_PER_AUTHOR = 100;

let migrated = false;

function authorBucketKey(item) {
  if (item && typeof item.authorSub === 'string' && item.authorSub) {
    return `sub:${item.authorSub}`;
  }
  return `name:${String((item && item.author) || '')
    .trim()
    .toLowerCase()}`;
}

function ensureDataDir() {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
}

function ensureReviewsDir() {
  ensureDataDir();
  if (!fs.existsSync(REVIEWS_DIR)) {
    fs.mkdirSync(REVIEWS_DIR, { recursive: true });
  }
}

function newReviewId() {
  return crypto.randomBytes(8).toString('hex');
}

function defaultApp() {
  return { reviewers: {} };
}

function defaultReviewMeta() {
  return {
    sheets: [],
    comments: [],
    suggestions: [],
    rowOks: [],
  };
}

function normalizeComment(comment) {
  const category = normalizeCategory(comment.category) || 'cmt';
  return {
    ...comment,
    category,
    categoryTag: comment.categoryTag || categoryTag(category),
  };
}

function normalizeReviewMeta(parsed) {
  const src = parsed && typeof parsed === 'object' ? parsed : {};
  return {
    sheets: Array.isArray(src.sheets) ? src.sheets : [],
    comments: Array.isArray(src.comments)
      ? src.comments.map(normalizeComment)
      : [],
    suggestions: Array.isArray(src.suggestions) ? src.suggestions : [],
    rowOks: Array.isArray(src.rowOks) ? src.rowOks : [],
  };
}

function reviewDir(id) {
  return path.join(REVIEWS_DIR, String(id));
}

function reviewMetaPath(id) {
  return path.join(reviewDir(id), 'meta.json');
}

function reviewFilePath(id) {
  return path.join(reviewDir(id), 'document.bin');
}

function titleFromFilename(filename) {
  const base = path.basename(String(filename || 'Untitled'), path.extname(filename || ''));
  return base || 'Untitled';
}

function summaryFromRow(row) {
  return {
    id: String(row.id),
    filename: row.filename || null,
    kind: row.kind === 'word' ? 'word' : 'workbook',
    title: row.title || titleFromFilename(row.filename),
    uploadedAt: row.uploaded_at || row.uploadedAt || null,
    uploaderSub:
      typeof row.uploader_sub === 'string'
        ? row.uploader_sub
        : typeof row.uploaderSub === 'string'
          ? row.uploaderSub
          : null,
    hasDocument: row.hasDocument !== false && (row.bytes != null || row.hasFile === true),
  };
}

async function loadAppFile() {
  ensureDataDir();
  if (!fs.existsSync(APP_PATH)) {
    // Legacy document.json may hold reviewers.
    if (fs.existsSync(LEGACY_META_PATH)) {
      try {
        const legacy = JSON.parse(fs.readFileSync(LEGACY_META_PATH, 'utf8'));
        return {
          reviewers:
            legacy.reviewers && typeof legacy.reviewers === 'object'
              ? legacy.reviewers
              : {},
        };
      } catch {
        return defaultApp();
      }
    }
    return defaultApp();
  }
  try {
    const parsed = JSON.parse(fs.readFileSync(APP_PATH, 'utf8'));
    return {
      reviewers:
        parsed.reviewers && typeof parsed.reviewers === 'object'
          ? parsed.reviewers
          : {},
    };
  } catch {
    return defaultApp();
  }
}

async function saveAppFile(app) {
  ensureDataDir();
  const tmp = APP_PATH + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(app, null, 2), 'utf8');
  fs.renameSync(tmp, APP_PATH);
}

async function loadAppDb() {
  const rows = await sql('select payload from app_meta where id = 1');
  if (!rows.length || !rows[0].payload) return defaultApp();
  const payload =
    typeof rows[0].payload === 'string'
      ? JSON.parse(rows[0].payload)
      : rows[0].payload;
  return {
    reviewers:
      payload && payload.reviewers && typeof payload.reviewers === 'object'
        ? payload.reviewers
        : {},
  };
}

async function saveAppDb(app) {
  await sql(
    `insert into app_meta (id, payload) values (1, $1::jsonb)
     on conflict (id) do update set payload = excluded.payload`,
    [JSON.stringify({ reviewers: app.reviewers || {} })]
  );
}

async function loadApp() {
  if (useDatabase()) return loadAppDb();
  return loadAppFile();
}

async function saveApp(app) {
  if (useDatabase()) return saveAppDb(app);
  return saveAppFile(app);
}

function readIndexFile() {
  ensureReviewsDir();
  if (!fs.existsSync(INDEX_PATH)) return [];
  try {
    const parsed = JSON.parse(fs.readFileSync(INDEX_PATH, 'utf8'));
    return Array.isArray(parsed.reviews) ? parsed.reviews : [];
  } catch {
    return [];
  }
}

function writeIndexFile(reviews) {
  ensureReviewsDir();
  const tmp = INDEX_PATH + '.tmp';
  fs.writeFileSync(
    tmp,
    JSON.stringify({ reviews }, null, 2),
    'utf8'
  );
  fs.renameSync(tmp, INDEX_PATH);
}

function readReviewMetaFile(id) {
  const p = reviewMetaPath(id);
  if (!fs.existsSync(p)) return defaultReviewMeta();
  try {
    return normalizeReviewMeta(JSON.parse(fs.readFileSync(p, 'utf8')));
  } catch {
    return defaultReviewMeta();
  }
}

function writeReviewMetaFile(id, meta) {
  const dir = reviewDir(id);
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
  const p = reviewMetaPath(id);
  const tmp = p + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(normalizeReviewMeta(meta), null, 2), 'utf8');
  fs.renameSync(tmp, p);
}

async function migrateLegacyOnce() {
  if (migrated) return;
  migrated = true;

  if (useDatabase()) {
    try {
      const existing = await sql('select id from reviews limit 1');
      if (existing.length) return;
      const wb = await sql(
        'select bytes, filename, uploaded_at from workbook where id = 1'
      );
      if (!wb.length || wb[0].bytes == null) return;
      const metaRows = await sql('select payload from app_meta where id = 1');
      let payload = {};
      if (metaRows.length && metaRows[0].payload) {
        payload =
          typeof metaRows[0].payload === 'string'
            ? JSON.parse(metaRows[0].payload)
            : metaRows[0].payload || {};
      }
      const id = newReviewId();
      const kind =
        payload.kind === 'word' || /\.docx$/i.test(wb[0].filename || '')
          ? 'word'
          : 'workbook';
      const meta = normalizeReviewMeta({
        sheets: payload.sheets,
        comments: payload.comments,
        suggestions: payload.suggestions,
        rowOks: payload.rowOks,
      });
      const bytes = Buffer.isBuffer(wb[0].bytes)
        ? wb[0].bytes
        : Buffer.from(wb[0].bytes);
      await sql(
        `insert into reviews
          (id, filename, kind, title, uploaded_at, uploader_sub, meta, bytes)
         values ($1,$2,$3,$4,$5::timestamptz,$6,$7::jsonb,$8)`,
        [
          id,
          wb[0].filename || 'document.xlsx',
          kind,
          titleFromFilename(wb[0].filename),
          wb[0].uploaded_at || new Date().toISOString(),
          typeof payload.uploaderSub === 'string' ? payload.uploaderSub : null,
          JSON.stringify(meta),
          bytes,
        ]
      );
      await saveAppDb({
        reviewers:
          payload.reviewers && typeof payload.reviewers === 'object'
            ? payload.reviewers
            : {},
      });
    } catch (err) {
      // reviews table may not exist yet during early boot; ignore.
      if (!/reviews/i.test(String(err && err.message))) throw err;
    }
    return;
  }

  ensureReviewsDir();
  const index = readIndexFile();
  if (index.length) return;
  if (!fs.existsSync(LEGACY_WORKBOOK_PATH) && !fs.existsSync(LEGACY_META_PATH)) {
    return;
  }
  let legacy = {};
  if (fs.existsSync(LEGACY_META_PATH)) {
    try {
      legacy = JSON.parse(fs.readFileSync(LEGACY_META_PATH, 'utf8'));
    } catch {
      legacy = {};
    }
  }
  const id = newReviewId();
  const filename = legacy.filename || 'workbook.xlsx';
  const kind =
    legacy.kind === 'word' || /\.docx$/i.test(filename) ? 'word' : 'workbook';
  const summary = {
    id,
    filename,
    kind,
    title: titleFromFilename(filename),
    uploadedAt: legacy.uploadedAt || new Date().toISOString(),
    uploaderSub:
      typeof legacy.uploaderSub === 'string' ? legacy.uploaderSub : null,
    hasDocument: fs.existsSync(LEGACY_WORKBOOK_PATH),
  };
  writeIndexFile([summary]);
  writeReviewMetaFile(id, {
    sheets: legacy.sheets,
    comments: legacy.comments,
    suggestions: legacy.suggestions,
    rowOks: legacy.rowOks,
  });
  if (fs.existsSync(LEGACY_WORKBOOK_PATH)) {
    fs.mkdirSync(reviewDir(id), { recursive: true });
    fs.copyFileSync(LEGACY_WORKBOOK_PATH, reviewFilePath(id));
  }
  await saveAppFile({
    reviewers:
      legacy.reviewers && typeof legacy.reviewers === 'object'
        ? legacy.reviewers
        : {},
  });
}

async function listReviews() {
  await migrateLegacyOnce();
  if (useDatabase()) {
    const rows = await sql(
      `select id, filename, kind, title, uploaded_at, uploader_sub,
              (bytes is not null) as has_file
       from reviews
       order by uploaded_at desc nulls last, id asc`
    );
    return rows.map((r) =>
      summaryFromRow({
        ...r,
        hasFile: !!r.has_file,
      })
    );
  }
  return readIndexFile().map((r) =>
    summaryFromRow({
      ...r,
      hasFile: fs.existsSync(reviewFilePath(r.id)),
    })
  );
}

async function getReviewSummary(id) {
  const reviews = await listReviews();
  return reviews.find((r) => r.id === id) || null;
}

async function loadReviewMeta(id) {
  await migrateLegacyOnce();
  if (!id) {
    const err = new Error('reviewId is required');
    err.status = 400;
    throw err;
  }
  if (useDatabase()) {
    const rows = await sql('select meta from reviews where id = $1', [id]);
    if (!rows.length) {
      const err = new Error('Review not found');
      err.status = 404;
      throw err;
    }
    return normalizeReviewMeta(rows[0].meta);
  }
  const index = readIndexFile();
  if (!index.some((r) => r.id === id)) {
    const err = new Error('Review not found');
    err.status = 404;
    throw err;
  }
  return readReviewMetaFile(id);
}

async function saveReviewMeta(id, meta) {
  await migrateLegacyOnce();
  if (useDatabase()) {
    const rows = await sql(
      `update reviews set meta = $2::jsonb where id = $1 returning id`,
      [id, JSON.stringify(normalizeReviewMeta(meta))]
    );
    if (!rows.length) {
      const err = new Error('Review not found');
      err.status = 404;
      throw err;
    }
    return normalizeReviewMeta(meta);
  }
  const index = readIndexFile();
  if (!index.some((r) => r.id === id)) {
    const err = new Error('Review not found');
    err.status = 404;
    throw err;
  }
  writeReviewMetaFile(id, meta);
  return normalizeReviewMeta(meta);
}

async function hasReviewDocument(id) {
  await migrateLegacyOnce();
  if (useDatabase()) {
    const rows = await sql(
      'select 1 as ok from reviews where id = $1 and bytes is not null',
      [id]
    );
    return rows.length > 0;
  }
  return fs.existsSync(reviewFilePath(id));
}

async function readReviewBuffer(id) {
  if (!(await hasReviewDocument(id))) return null;
  if (useDatabase()) {
    const rows = await sql('select bytes from reviews where id = $1', [id]);
    if (!rows.length || rows[0].bytes == null) return null;
    return Buffer.isBuffer(rows[0].bytes)
      ? rows[0].bytes
      : Buffer.from(rows[0].bytes);
  }
  return fs.readFileSync(reviewFilePath(id));
}

/**
 * Create a new review or replace an existing review's document.
 * @returns {{ summary: object, meta: object, created: boolean }}
 */
async function saveReviewDocument(buffer, filename, opts, uploaderSub, reviewId) {
  await migrateLegacyOnce();
  const sheets = Array.isArray(opts)
    ? opts
    : Array.isArray(opts && opts.sheets)
      ? opts.sheets
      : [];
  const kind =
    opts && opts.kind === 'word'
      ? 'word'
      : /\.docx$/i.test(filename || '')
        ? 'word'
        : 'workbook';
  const title =
    (opts && opts.title && String(opts.title).trim().slice(0, 120)) ||
    titleFromFilename(filename);
  const uploadedAt = new Date().toISOString();
  const meta = {
    sheets,
    comments: [],
    suggestions: [],
    rowOks: [],
  };

  if (reviewId) {
    const existing = await getReviewSummary(reviewId);
    if (!existing) {
      const err = new Error('Review not found');
      err.status = 404;
      throw err;
    }
    const summary = {
      id: reviewId,
      filename,
      kind,
      title,
      uploadedAt,
      uploaderSub:
        uploaderSub !== undefined ? uploaderSub || null : existing.uploaderSub,
      hasDocument: true,
    };
    if (useDatabase()) {
      await sql(
        `update reviews set
           filename = $2,
           kind = $3,
           title = $4,
           uploaded_at = $5::timestamptz,
           uploader_sub = $6,
           meta = $7::jsonb,
           bytes = $8
         where id = $1`,
        [
          reviewId,
          filename,
          kind,
          title,
          uploadedAt,
          summary.uploaderSub,
          JSON.stringify(meta),
          buffer,
        ]
      );
    } else {
      const index = readIndexFile().map((r) => (r.id === reviewId ? summary : r));
      writeIndexFile(index);
      writeReviewMetaFile(reviewId, meta);
      fs.mkdirSync(reviewDir(reviewId), { recursive: true });
      fs.writeFileSync(reviewFilePath(reviewId), buffer);
    }
    return { summary, meta, created: false };
  }

  const reviews = await listReviews();
  if (reviews.length >= MAX_REVIEWS) {
    const err = new Error(`Review limit reached (max ${MAX_REVIEWS})`);
    err.status = 429;
    throw err;
  }
  const id = newReviewId();
  const summary = {
    id,
    filename,
    kind,
    title,
    uploadedAt,
    uploaderSub: uploaderSub || null,
    hasDocument: true,
  };
  if (useDatabase()) {
    await sql(
      `insert into reviews
        (id, filename, kind, title, uploaded_at, uploader_sub, meta, bytes)
       values ($1,$2,$3,$4,$5::timestamptz,$6,$7::jsonb,$8)`,
      [
        id,
        filename,
        kind,
        title,
        uploadedAt,
        summary.uploaderSub,
        JSON.stringify(meta),
        buffer,
      ]
    );
  } else {
    const index = [summary, ...readIndexFile()];
    writeIndexFile(index);
    writeReviewMetaFile(id, meta);
    fs.mkdirSync(reviewDir(id), { recursive: true });
    fs.writeFileSync(reviewFilePath(id), buffer);
  }
  return { summary, meta, created: true };
}

async function deleteReview(id) {
  await migrateLegacyOnce();
  if (useDatabase()) {
    const rows = await sql('delete from reviews where id = $1 returning id', [
      id,
    ]);
    if (!rows.length) {
      const err = new Error('Review not found');
      err.status = 404;
      throw err;
    }
    return;
  }
  const index = readIndexFile();
  if (!index.some((r) => r.id === id)) {
    const err = new Error('Review not found');
    err.status = 404;
    throw err;
  }
  writeIndexFile(index.filter((r) => r.id !== id));
  const dir = reviewDir(id);
  if (fs.existsSync(dir)) {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

async function clearReviewData(id) {
  const meta = await loadReviewMeta(id);
  meta.comments = [];
  meta.suggestions = [];
  meta.rowOks = [];
  await saveReviewMeta(id, meta);
  return meta;
}

async function addComment(id, comment) {
  const meta = await loadReviewMeta(id);
  if (meta.comments.length >= MAX_COMMENTS) {
    const err = new Error(`Comment limit reached (max ${MAX_COMMENTS})`);
    err.status = 429;
    throw err;
  }
  const key = authorBucketKey(comment);
  const mine = meta.comments.filter((c) => authorBucketKey(c) === key).length;
  if (mine >= MAX_COMMENTS_PER_AUTHOR) {
    const err = new Error(
      `Your comment limit reached (max ${MAX_COMMENTS_PER_AUTHOR} per reviewer)`
    );
    err.status = 429;
    throw err;
  }
  meta.comments.push(comment);
  await saveReviewMeta(id, meta);
  return comment;
}

async function addSuggestion(id, suggestion) {
  const meta = await loadReviewMeta(id);
  const next = meta.suggestions.filter(
    (s) =>
      !(
        s.sheet === suggestion.sheet &&
        s.row === suggestion.row &&
        (suggestion.authorSub
          ? s.authorSub === suggestion.authorSub
          : s.author === suggestion.author)
      )
  );
  if (next.length >= MAX_SUGGESTIONS) {
    const err = new Error(`Suggestion limit reached (max ${MAX_SUGGESTIONS})`);
    err.status = 429;
    throw err;
  }
  const key = authorBucketKey(suggestion);
  const mine = next.filter((s) => authorBucketKey(s) === key).length;
  if (mine >= MAX_SUGGESTIONS_PER_AUTHOR) {
    const err = new Error(
      `Your suggestion limit reached (max ${MAX_SUGGESTIONS_PER_AUTHOR} per reviewer)`
    );
    err.status = 429;
    throw err;
  }
  next.push(suggestion);
  meta.suggestions = next;
  await saveReviewMeta(id, meta);
  return suggestion;
}

async function setRowOk(id, entry, ok) {
  const meta = await loadReviewMeta(id);
  const sameAuthor = (existing) =>
    existing.sheet === entry.sheet &&
    existing.row === entry.row &&
    (entry.authorSub
      ? existing.authorSub === entry.authorSub
      : String(existing.author || '').toLowerCase() ===
        String(entry.author || '').toLowerCase());

  let next = (meta.rowOks || []).filter((o) => !sameAuthor(o));
  if (ok) {
    if (next.length >= MAX_ROW_OKS) {
      const err = new Error(`Row OK limit reached (max ${MAX_ROW_OKS})`);
      err.status = 429;
      throw err;
    }
    next.push(entry);
  }
  meta.rowOks = next;
  await saveReviewMeta(id, meta);
  return ok ? entry : null;
}

async function claimReviewerName(sub, name) {
  const cleaned = String(name || '').trim().slice(0, 80);
  if (!sub || !cleaned) {
    const err = new Error('name is required');
    err.status = 400;
    throw err;
  }
  const app = await loadApp();
  const lower = cleaned.toLowerCase();
  for (const [otherSub, otherName] of Object.entries(app.reviewers || {})) {
    if (otherSub === sub) continue;
    if (String(otherName).toLowerCase() === lower) {
      const err = new Error('That display name is already in use');
      err.status = 409;
      throw err;
    }
  }
  app.reviewers[sub] = cleaned;
  await saveApp(app);
  return cleaned;
}

async function getReviewerName(sub) {
  if (!sub) return null;
  const app = await loadApp();
  return (app.reviewers && app.reviewers[sub]) || null;
}

/** Resolve reviewId: explicit, else sole review, else null. */
async function resolveReviewId(requested) {
  await migrateLegacyOnce();
  const id = requested ? String(requested).trim() : '';
  if (id) {
    const found = await getReviewSummary(id);
    if (!found) {
      const err = new Error('Review not found');
      err.status = 404;
      throw err;
    }
    return id;
  }
  const reviews = await listReviews();
  if (reviews.length === 1) return reviews[0].id;
  return null;
}

module.exports = {
  DATA_DIR,
  MAX_REVIEWS,
  MAX_COMMENTS,
  MAX_SUGGESTIONS,
  MAX_ROW_OKS,
  MAX_COMMENTS_PER_AUTHOR,
  MAX_SUGGESTIONS_PER_AUTHOR,
  listReviews,
  getReviewSummary,
  loadReviewMeta,
  saveReviewMeta,
  hasReviewDocument,
  readReviewBuffer,
  saveReviewDocument,
  deleteReview,
  clearReviewData,
  addComment,
  addSuggestion,
  setRowOk,
  claimReviewerName,
  getReviewerName,
  resolveReviewId,
  newReviewId,
  useDatabase,
  // Back-compat aliases used by older scripts during transition
  loadMeta: async (id) => {
    const reviewId = id || (await resolveReviewId(null));
    if (!reviewId) return { ...defaultReviewMeta(), filename: null, kind: 'workbook', uploadedAt: null, uploaderSub: null, reviewers: (await loadApp()).reviewers };
    const summary = await getReviewSummary(reviewId);
    const meta = await loadReviewMeta(reviewId);
    return {
      ...meta,
      filename: summary.filename,
      kind: summary.kind,
      uploadedAt: summary.uploadedAt,
      uploaderSub: summary.uploaderSub,
      reviewers: (await loadApp()).reviewers,
    };
  },
  hasWorkbook: async (id) => {
    const reviewId = id || (await resolveReviewId(null));
    if (!reviewId) return false;
    return hasReviewDocument(reviewId);
  },
  readWorkbookBuffer: async (id) => {
    const reviewId = id || (await resolveReviewId(null));
    if (!reviewId) return null;
    return readReviewBuffer(reviewId);
  },
  saveWorkbookBuffer: async (buffer, filename, opts, uploaderSub, reviewId) => {
    const result = await saveReviewDocument(
      buffer,
      filename,
      opts,
      uploaderSub,
      reviewId
    );
    return {
      ...result.meta,
      filename: result.summary.filename,
      kind: result.summary.kind,
      uploadedAt: result.summary.uploadedAt,
      uploaderSub: result.summary.uploaderSub,
      reviewId: result.summary.id,
    };
  },
  workbookPath: () => LEGACY_WORKBOOK_PATH,
};
