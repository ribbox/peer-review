'use strict';

const fs = require('fs');
const path = require('path');
const { normalizeCategory, categoryTag } = require('./export');

const DATA_DIR = path.join(__dirname, '..', 'data');
const META_PATH = path.join(DATA_DIR, 'document.json');
const WORKBOOK_PATH = path.join(DATA_DIR, 'workbook.xlsx');

const MAX_COMMENTS = 2_000;
const MAX_SUGGESTIONS = 2_000;
/** Per-reviewer caps so one account cannot exhaust the shared pool. */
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
    sheets: [],
    comments: [],
    suggestions: [],
    /** @type {Record<string, string>} viewer sub → claimed display name */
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

function loadMeta() {
  ensureDataDir();
  if (!fs.existsSync(META_PATH)) {
    return defaultMeta();
  }
  try {
    const raw = fs.readFileSync(META_PATH, 'utf8');
    const parsed = JSON.parse(raw);
    return {
      ...defaultMeta(),
      ...parsed,
      comments: Array.isArray(parsed.comments)
        ? parsed.comments.map(normalizeComment)
        : [],
      suggestions: Array.isArray(parsed.suggestions) ? parsed.suggestions : [],
      sheets: Array.isArray(parsed.sheets) ? parsed.sheets : [],
      reviewers:
        parsed.reviewers && typeof parsed.reviewers === 'object'
          ? parsed.reviewers
          : {},
      uploaderSub:
        typeof parsed.uploaderSub === 'string' ? parsed.uploaderSub : null,
    };
  } catch {
    return defaultMeta();
  }
}

function saveMeta(meta) {
  ensureDataDir();
  const tmp = META_PATH + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(meta, null, 2), 'utf8');
  fs.renameSync(tmp, META_PATH);
}

function hasWorkbook() {
  return fs.existsSync(WORKBOOK_PATH);
}

/**
 * Persist a new workbook. Always clears comments and suggestions so review
 * caps reset with each replace (sheet names may change; stale review data
 * must not survive).
 *
 * Ownership (hosted):
 * - `uploaderSub` string → set / take ownership
 * - `null` → leave ownership unset (sample seed / self-host)
 * - `undefined` → keep existing uploaderSub
 */
function saveWorkbookBuffer(buffer, filename, sheets, uploaderSub) {
  ensureDataDir();
  fs.writeFileSync(WORKBOOK_PATH, buffer);
  const meta = loadMeta();
  meta.filename = filename;
  meta.uploadedAt = new Date().toISOString();
  meta.sheets = sheets;
  if (uploaderSub !== undefined) {
    meta.uploaderSub = uploaderSub || null;
  }
  meta.comments = [];
  meta.suggestions = [];
  saveMeta(meta);
  return meta;
}

/** Clear comments and suggestions without changing the workbook bytes. */
function clearReviewData() {
  const meta = loadMeta();
  meta.comments = [];
  meta.suggestions = [];
  saveMeta(meta);
  return meta;
}

/**
 * Drop workbook ownership so another hosted viewer can replace the file.
 * Does not delete the workbook or review data by itself.
 */
function releaseUploadOwner() {
  const meta = loadMeta();
  meta.uploaderSub = null;
  saveMeta(meta);
  return meta;
}

function readWorkbookBuffer() {
  if (!hasWorkbook()) return null;
  return fs.readFileSync(WORKBOOK_PATH);
}

function addComment(comment) {
  const meta = loadMeta();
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
  saveMeta(meta);
  return comment;
}

function addSuggestion(suggestion) {
  const meta = loadMeta();
  // One suggestion per sheet+row from a given reviewer replaces prior.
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
  // Count remaining suggestions for this author after the replace filter.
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
  saveMeta(meta);
  return suggestion;
}

/**
 * Bind a display name to a verified viewer sub.
 * Names are unique across reviewers (case-insensitive).
 */
function claimReviewerName(sub, name) {
  const cleaned = String(name || '').trim().slice(0, 80);
  if (!sub || !cleaned) {
    const err = new Error('name is required');
    err.status = 400;
    throw err;
  }
  const meta = loadMeta();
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
  saveMeta(meta);
  return cleaned;
}

function getReviewerName(sub) {
  if (!sub) return null;
  const meta = loadMeta();
  return meta.reviewers[sub] || null;
}

function workbookPath() {
  return WORKBOOK_PATH;
}

module.exports = {
  DATA_DIR,
  MAX_COMMENTS,
  MAX_SUGGESTIONS,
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
  claimReviewerName,
  getReviewerName,
  workbookPath,
};
