'use strict';

const fs = require('fs');
const path = require('path');
const { normalizeCategory, categoryTag } = require('./export');

const DATA_DIR = path.join(__dirname, '..', 'data');
const META_PATH = path.join(DATA_DIR, 'document.json');
const WORKBOOK_PATH = path.join(DATA_DIR, 'workbook.xlsx');

function ensureDataDir() {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
}

function defaultMeta() {
  return {
    filename: null,
    uploadedAt: null,
    sheets: [],
    comments: [],
    suggestions: [],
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

function saveWorkbookBuffer(buffer, filename, sheets) {
  ensureDataDir();
  fs.writeFileSync(WORKBOOK_PATH, buffer);
  const meta = loadMeta();
  meta.filename = filename;
  meta.uploadedAt = new Date().toISOString();
  meta.sheets = sheets;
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
  meta.comments.push(comment);
  saveMeta(meta);
  return comment;
}

function addSuggestion(suggestion) {
  const meta = loadMeta();
  // One suggestion per sheet+row from a given author replaces prior.
  meta.suggestions = meta.suggestions.filter(
    (s) =>
      !(
        s.sheet === suggestion.sheet &&
        s.row === suggestion.row &&
        s.author === suggestion.author
      )
  );
  meta.suggestions.push(suggestion);
  saveMeta(meta);
  return suggestion;
}

function workbookPath() {
  return WORKBOOK_PATH;
}

module.exports = {
  DATA_DIR,
  loadMeta,
  saveMeta,
  hasWorkbook,
  saveWorkbookBuffer,
  readWorkbookBuffer,
  addComment,
  addSuggestion,
  workbookPath,
};
