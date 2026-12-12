'use strict';

const fs = require('fs');
const path = require('path');
const { normalizeCategory, categoryTag } = require('./export');

const DATA_DIR = path.join(__dirname, '..', 'data');
const META_PATH = path.join(DATA_DIR, 'document.json');
const WORKBOOK_PATH = path.join(DATA_DIR, 'workbook.xlsx');

const MAX_COMMENTS = 2_000;
const MAX_SUGGESTIONS = 2_000;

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

function saveWorkbookBuffer(buffer, filename, sheets, uploaderSub) {
  ensureDataDir();
  fs.writeFileSync(WORKBOOK_PATH, buffer);
  const meta = loadMeta();
  meta.filename = filename;
  meta.uploadedAt = new Date().toISOString();
  meta.sheets = sheets;
  if (uploaderSub) {
    meta.uploaderSub = uploaderSub;
  }
  // Keep existing comments/suggestions only if sheet names still match; otherwise reset.
  const sheetNames = new Set(sheets.map((s) => s.name));
  meta.comments = meta.comments.filter((c) => sheetNames.has(c.sheet));
  meta.suggestions = meta.suggestions.filter((s) => sheetNames.has(s.sheet));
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
  loadMeta,
  saveMeta,
  hasWorkbook,
  saveWorkbookBuffer,
  readWorkbookBuffer,
  addComment,
  addSuggestion,
  claimReviewerName,
  getReviewerName,
  workbookPath,
};
