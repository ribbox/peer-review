'use strict';

const fs = require('fs');
const path = require('path');
const { normalizeCategory, categoryTag } = require('./export');
const { sql, useDatabase } = require('./db');

const DATA_DIR = path.join(__dirname, '..', 'data');
const META_PATH = path.join(DATA_DIR, 'document.json');
const WORKBOOK_PATH = path.join(DATA_DIR, 'workbook.xlsx');

const MAX_COMMENTS = 2_000;
const MAX_SUGGESTIONS = 2_000;
const MAX_ROW_OKS = 5_000;
const MAX_COMMENTS_PER_AUTHOR = 100;
const MAX_SUGGESTIONS_PER_AUTHOR = 100;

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

function defaultMeta() {
  return {
    filename: null,
    uploadedAt: null,
    uploaderSub: null,
    /** 'workbook' (.xlsx) or 'word' (.docx) */
    kind: 'workbook',
    sheets: [],
    comments: [],
    suggestions: [],
    rowOks: [],
    reviewers: {},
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

function normalizeMeta(parsed) {
  const kind =
    parsed.kind === 'word' ||
    (typeof parsed.filename === 'string' && /\.docx$/i.test(parsed.filename))
      ? 'word'
      : 'workbook';
  return {
    ...defaultMeta(),
    ...parsed,
    kind,
    comments: Array.isArray(parsed.comments)
      ? parsed.comments.map(normalizeComment)
      : [],
    suggestions: Array.isArray(parsed.suggestions) ? parsed.suggestions : [],
    rowOks: Array.isArray(parsed.rowOks) ? parsed.rowOks : [],
    sheets: Array.isArray(parsed.sheets) ? parsed.sheets : [],
    reviewers:
      parsed.reviewers && typeof parsed.reviewers === 'object'
        ? parsed.reviewers
        : {},
    uploaderSub:
      typeof parsed.uploaderSub === 'string' ? parsed.uploaderSub : null,
  };
}

function loadMetaFile() {
  ensureDataDir();
  if (!fs.existsSync(META_PATH)) return defaultMeta();
  try {
    return normalizeMeta(JSON.parse(fs.readFileSync(META_PATH, 'utf8')));
  } catch {
    return defaultMeta();
  }
}

function saveMetaFile(meta) {
  ensureDataDir();
  const tmp = META_PATH + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(meta, null, 2), 'utf8');
  fs.renameSync(tmp, META_PATH);
}

async function loadMetaDb() {
  const rows = await sql('select payload from app_meta where id = 1');
  if (!rows.length || !rows[0].payload) return defaultMeta();
  const payload =
    typeof rows[0].payload === 'string'
      ? JSON.parse(rows[0].payload)
      : rows[0].payload;
  return normalizeMeta(payload || {});
}

async function saveMetaDb(meta) {
  await sql(
    `insert into app_meta (id, payload) values (1, $1::jsonb)
     on conflict (id) do update set payload = excluded.payload`,
    [JSON.stringify(meta)]
  );
}

async function loadMeta() {
  if (useDatabase()) return loadMetaDb();
  return loadMetaFile();
}

async function saveMeta(meta) {
  if (useDatabase()) return saveMetaDb(meta);
  return saveMetaFile(meta);
}

async function hasWorkbook() {
  if (useDatabase()) {
    const rows = await sql(
      'select 1 as ok from workbook where id = 1 and bytes is not null'
    );
    return rows.length > 0;
  }
  return fs.existsSync(WORKBOOK_PATH);
}

/**
 * Persist uploaded bytes (xlsx or docx) and reset review annotations.
 * @param {Buffer} buffer
 * @param {string} filename
 * @param {{ kind?: 'workbook'|'word', sheets?: Array<{name:string}> }} opts
 * @param {string|null|undefined} uploaderSub
 */
async function saveWorkbookBuffer(buffer, filename, opts, uploaderSub) {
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

  const meta = await loadMeta();
  meta.filename = filename;
  meta.uploadedAt = new Date().toISOString();
  meta.kind = kind;
  meta.sheets = sheets;
  if (uploaderSub !== undefined) {
    meta.uploaderSub = uploaderSub || null;
  }
  meta.comments = [];
  meta.suggestions = [];
  meta.rowOks = [];

  if (useDatabase()) {
    await sql(
      `insert into workbook (id, bytes, filename, uploaded_at)
       values (1, $1, $2, $3::timestamptz)
       on conflict (id) do update set
         bytes = excluded.bytes,
         filename = excluded.filename,
         uploaded_at = excluded.uploaded_at`,
      [buffer, filename, meta.uploadedAt]
    );
    await saveMetaDb(meta);
    return meta;
  }

  ensureDataDir();
  fs.writeFileSync(WORKBOOK_PATH, buffer);
  saveMetaFile(meta);
  return meta;
}

async function clearReviewData() {
  const meta = await loadMeta();
  meta.comments = [];
  meta.suggestions = [];
  meta.rowOks = [];
  await saveMeta(meta);
  return meta;
}

async function releaseUploadOwner() {
  const meta = await loadMeta();
  meta.uploaderSub = null;
  await saveMeta(meta);
  return meta;
}

async function readWorkbookBuffer() {
  if (!(await hasWorkbook())) return null;
  if (useDatabase()) {
    const rows = await sql('select bytes from workbook where id = 1');
    if (!rows.length || rows[0].bytes == null) return null;
    return Buffer.isBuffer(rows[0].bytes)
      ? rows[0].bytes
      : Buffer.from(rows[0].bytes);
  }
  return fs.readFileSync(WORKBOOK_PATH);
}

async function addComment(comment) {
  const meta = await loadMeta();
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
  await saveMeta(meta);
  return comment;
}

async function addSuggestion(suggestion) {
  const meta = await loadMeta();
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
  await saveMeta(meta);
  return suggestion;
}

/**
 * Toggle a reviewer's "line OK" mark for a sheet row.
 * Each reviewer may have at most one OK per sheet+row; ok=false removes it.
 */
async function setRowOk(entry, ok) {
  const meta = await loadMeta();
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
  await saveMeta(meta);
  return ok ? entry : null;
}

async function claimReviewerName(sub, name) {
  const cleaned = String(name || '').trim().slice(0, 80);
  if (!sub || !cleaned) {
    const err = new Error('name is required');
    err.status = 400;
    throw err;
  }
  const meta = await loadMeta();
  const lower = cleaned.toLowerCase();
  for (const [otherSub, otherName] of Object.entries(meta.reviewers)) {
    if (otherSub === sub) continue;
    if (String(otherName).toLowerCase() === lower) {
      const err = new Error('That display name is already in use');
      err.status = 409;
      throw err;
    }
  }
  meta.reviewers[sub] = cleaned;
  await saveMeta(meta);
  return cleaned;
}

async function getReviewerName(sub) {
  if (!sub) return null;
  const meta = await loadMeta();
  return meta.reviewers[sub] || null;
}

function workbookPath() {
  return WORKBOOK_PATH;
}

module.exports = {
  DATA_DIR,
  MAX_COMMENTS,
  MAX_SUGGESTIONS,
  MAX_ROW_OKS,
  MAX_COMMENTS_PER_AUTHOR,
  MAX_SUGGESTIONS_PER_AUTHOR,
  loadMeta,
  saveMeta,
  hasWorkbook,
  saveWorkbookBuffer,
  clearReviewData,
  releaseUploadOwner,
  readWorkbookBuffer,
  addComment,
  addSuggestion,
  setRowOk,
  claimReviewerName,
  getReviewerName,
  workbookPath,
  useDatabase,
};
