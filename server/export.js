'use strict';

const ExcelJS = require('exceljs');

const CATEGORY_LABELS = {
  min: 'minor',
  maj: 'major',
  cmt: 'comment',
};

const VALID_CATEGORIES = new Set(Object.keys(CATEGORY_LABELS));

function normalizeCategory(raw) {
  if (raw == null || raw === '') return 'cmt';
  let value = String(raw).trim().toLowerCase();
  if (value.startsWith('@')) value = value.slice(1);
  if (VALID_CATEGORIES.has(value)) return value;
  return null;
}

function categoryTag(category) {
  const key = normalizeCategory(category) || 'cmt';
  return `@${key}`;
}

function categoryLabel(category) {
  const key = normalizeCategory(category) || 'cmt';
  return CATEGORY_LABELS[key];
}

function colLetter(index) {
  if (index == null || !Number.isFinite(index) || index < 0) return null;
  let n = index;
  let s = '';
  while (n >= 0) {
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

function cellRef(comment) {
  if (comment.scope === 'row' || comment.col == null) {
    return `row ${comment.row}`;
  }
  return `${colLetter(comment.col)}${comment.row}`;
}

function suggestionKey(sheet, row) {
  return `${sheet}\0${row}`;
}

/**
 * Build export payload where each comment nests suggestions for the same
 * sheet + row. Orphan suggestions (no comments on that row) become
 * synthetic entries so suggestions are never a disconnected top-level list.
 */
function buildExportDocument(meta) {
  const comments = Array.isArray(meta.comments) ? meta.comments : [];
  const suggestions = Array.isArray(meta.suggestions) ? meta.suggestions : [];

  const byLocation = new Map();
  for (const s of suggestions) {
    const key = suggestionKey(s.sheet, s.row);
    if (!byLocation.has(key)) byLocation.set(key, []);
    byLocation.get(key).push({
      id: s.id,
      author: s.author,
      text: s.text,
      createdAt: s.createdAt,
    });
  }

  const usedKeys = new Set();
  const items = comments
    .slice()
    .sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt)))
    .map((c) => {
      const key = suggestionKey(c.sheet, c.row);
      usedKeys.add(key);
      const category = normalizeCategory(c.category) || 'cmt';
      return {
        id: c.id,
        category: categoryTag(category),
        categoryCode: category,
        categoryLabel: categoryLabel(category),
        author: c.author,
        sheet: c.sheet,
        scope: c.scope,
        row: c.row,
        col: c.col,
        cell: cellRef(c),
        text: c.text,
        createdAt: c.createdAt,
        suggestions: (byLocation.get(key) || []).slice(),
      };
    });

  // Attach orphan suggestions as synthetic comment-shaped items.
  for (const [key, nested] of byLocation) {
    if (usedKeys.has(key) || !nested.length) continue;
    const [sheet, rowStr] = key.split('\0');
    const row = Number(rowStr);
    items.push({
      id: null,
      category: null,
      categoryCode: null,
      categoryLabel: null,
      author: null,
      sheet,
      scope: 'row',
      row,
      col: null,
      cell: `row ${row}`,
      text: null,
      createdAt: nested[0].createdAt,
      suggestions: nested,
      suggestionOnly: true,
    });
  }

  items.sort((a, b) => {
    const sheetCmp = String(a.sheet).localeCompare(String(b.sheet));
    if (sheetCmp) return sheetCmp;
    if (a.row !== b.row) return a.row - b.row;
    return String(a.createdAt || '').localeCompare(String(b.createdAt || ''));
  });

  const rowOks = Array.isArray(meta.rowOks) ? meta.rowOks : [];

  return {
    exportedAt: new Date().toISOString(),
    filename: meta.filename || null,
    uploadedAt: meta.uploadedAt || null,
    commentCount: comments.length,
    suggestionCount: suggestions.length,
    rowOkCount: rowOks.length,
    comments: items,
    rowOks: rowOks.map((o) => ({
      id: o.id,
      author: o.author,
      sheet: o.sheet,
      row: o.row,
      createdAt: o.createdAt,
    })),
  };
}

async function buildExportXlsx(exportDoc) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Peer Review';
  wb.created = new Date();

  const sheet = wb.addWorksheet('Review export', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  sheet.columns = [
    { header: 'Sheet', key: 'sheet', width: 18 },
    { header: 'Cell / row', key: 'cell', width: 12 },
    { header: 'Category', key: 'category', width: 10 },
    { header: 'Category label', key: 'categoryLabel', width: 12 },
    { header: 'Comment author', key: 'author', width: 18 },
    { header: 'Comment', key: 'text', width: 40 },
    { header: 'Commented at', key: 'createdAt', width: 22 },
    { header: 'Suggestion author', key: 'suggestionAuthor', width: 18 },
    { header: 'Suggestion', key: 'suggestionText', width: 40 },
    { header: 'Suggested at', key: 'suggestionAt', width: 22 },
  ];

  sheet.getRow(1).font = { bold: true };

  for (const item of exportDoc.comments) {
    const nested = item.suggestions && item.suggestions.length
      ? item.suggestions
      : [null];

    nested.forEach((suggestion, index) => {
      sheet.addRow({
        sheet: index === 0 ? item.sheet : '',
        cell: index === 0 ? item.cell : '',
        category: index === 0 ? item.category || '' : '',
        categoryLabel: index === 0 ? item.categoryLabel || '' : '',
        author: index === 0 ? item.author || '' : '',
        text: index === 0 ? item.text || '' : '',
        createdAt: index === 0 ? item.createdAt || '' : '',
        suggestionAuthor: suggestion ? suggestion.author : '',
        suggestionText: suggestion ? suggestion.text : '',
        suggestionAt: suggestion ? suggestion.createdAt : '',
      });
    });
  }

  const oks = Array.isArray(exportDoc.rowOks) ? exportDoc.rowOks : [];
  if (oks.length) {
    const okSheet = wb.addWorksheet('Row OK', {
      views: [{ state: 'frozen', ySplit: 1 }],
    });
    okSheet.columns = [
      { header: 'Sheet', key: 'sheet', width: 18 },
      { header: 'Row', key: 'row', width: 10 },
      { header: 'Reviewer', key: 'author', width: 22 },
      { header: 'Marked at', key: 'createdAt', width: 22 },
    ];
    okSheet.getRow(1).font = { bold: true };
    for (const o of oks) {
      okSheet.addRow({
        sheet: o.sheet || '',
        row: o.row,
        author: o.author || '',
        createdAt: o.createdAt || '',
      });
    }
  }

  const buffer = await wb.xlsx.writeBuffer();
  return Buffer.from(buffer);
}

module.exports = {
  VALID_CATEGORIES,
  normalizeCategory,
  categoryTag,
  categoryLabel,
  buildExportDocument,
  buildExportXlsx,
};
