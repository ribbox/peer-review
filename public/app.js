'use strict';

const STORAGE_KEY = 'peer-review-display-name';
const REVIEW_STORAGE_KEY = 'peer-review-active-review';
/** Matches server/word.js — paragraph anchors reuse sheet+row comment storage. */
const WORD_SHEET = 'Document';

/**
 * Resolve app-relative paths against document.baseURI (honours <base href>,
 * e.g. /peer/ behind Caddy handle_path). Pass paths like 'api/document' or '/api/document'.
 */
function appUrl(relPath) {
  const rel = String(relPath || '').replace(/^\//, '');
  return new URL(rel, document.baseURI);
}

function appHref(relPath) {
  const u = appUrl(relPath);
  return u.pathname + u.search + u.hash;
}

function withReviewQuery(relPath, reviewId) {
  const u = appUrl(relPath);
  const id = reviewId || state.reviewId;
  if (id) u.searchParams.set('reviewId', id);
  return u;
}

function reviewApiHref(relPath, reviewId) {
  const u = withReviewQuery(relPath, reviewId);
  return u.pathname + u.search;
}

const state = {
  name: localStorage.getItem(STORAGE_KEY) || '',
  /** When true (Grok Build / Cursor hosting), display names are claimed server-side. */
  authRequired: false,
  reviewId: localStorage.getItem(REVIEW_STORAGE_KEY) || '',
  reviews: [],
  document: null,
  activeSheet: null,
  selection: null, // { row, col, scope: 'cell'|'row'|'paragraph', paragraphId? }
  ws: null,
  reconnectTimer: null,
  pollTimer: null,
  liveMode: 'connecting', // connecting | ws | polling | offline
};

function isWordDoc() {
  return state.document?.kind === 'word';
}

/** Parse JSON only when the response is JSON; otherwise surface a clear error. */
async function readJsonResponse(res) {
  const text = await res.text();
  const ct = (res.headers.get('content-type') || '').toLowerCase();
  const looksJson =
    ct.includes('application/json') ||
    (text.length > 0 && (text[0] === '{' || text[0] === '['));
  if (!looksJson) {
    const snippet = text.replace(/\s+/g, ' ').trim().slice(0, 140);
    const err = new Error(
      snippet
        ? `HTTP ${res.status}: ${snippet}`
        : `HTTP ${res.status} (non-JSON response)`
    );
    err.status = res.status;
    err.body = null;
    throw err;
  }
  try {
    return text ? JSON.parse(text) : {};
  } catch {
    const err = new Error(`Invalid JSON (HTTP ${res.status})`);
    err.status = res.status;
    throw err;
  }
}

const el = {
  gate: document.getElementById('name-gate'),
  app: document.getElementById('app'),
  nameForm: document.getElementById('name-form'),
  displayName: document.getElementById('display-name'),
  docTitle: document.getElementById('doc-title'),
  presence: document.getElementById('presence'),
  connStatus: document.getElementById('conn-status'),
  fileInput: document.getElementById('file-input'),
  replaceInput: document.getElementById('replace-input'),
  replaceLabel: document.getElementById('replace-label'),
  deleteReview: document.getElementById('delete-review'),
  reviewSelect: document.getElementById('review-select'),
  downloadLink: document.getElementById('download-link'),
  exportMenu: document.getElementById('export-menu'),
  exportToggle: document.getElementById('export-toggle'),
  exportDropdown: document.getElementById('export-dropdown'),
  changeName: document.getElementById('change-name'),
  sheetTabs: document.getElementById('sheet-tabs'),
  emptyState: document.getElementById('empty-state'),
  sheetGrid: document.getElementById('sheet-grid'),
  wordWrap: document.getElementById('word-wrap'),
  wordOutline: document.getElementById('word-outline'),
  wordDoc: document.getElementById('word-doc'),
  selectionLabel: document.getElementById('selection-label'),
  commentCategory: document.getElementById('comment-category'),
  commentText: document.getElementById('comment-text'),
  commentRowScope: document.getElementById('comment-row-scope'),
  commentSubmit: document.getElementById('comment-submit'),
  suggestionHint: document.getElementById('suggestion-hint'),
  suggestionText: document.getElementById('suggestion-text'),
  suggestionSubmit: document.getElementById('suggestion-submit'),
  rowOkHint: document.getElementById('row-ok-hint'),
  rowOkCheck: document.getElementById('row-ok-check'),
  rowOkLabel: document.getElementById('row-ok-label'),
  rowOkList: document.getElementById('row-ok-list'),
  commentList: document.getElementById('comment-list'),
};

const CATEGORY_META = {
  min: { tag: '@min', label: 'Minor' },
  maj: { tag: '@maj', label: 'Major' },
  cmt: { tag: '@cmt', label: 'Comment' },
};

function selectedCategory() {
  const input = el.commentCategory.querySelector(
    'input[name="comment-category"]:checked'
  );
  return (input && input.value) || 'cmt';
}

function categoryInfo(raw) {
  let key = String(raw || 'cmt').trim().toLowerCase();
  if (key.startsWith('@')) key = key.slice(1);
  return CATEGORY_META[key] || CATEGORY_META.cmt;
}

function showApp() {
  el.gate.hidden = true;
  el.app.hidden = false;
  connectWs();
  refreshDocument();
}

function showGate() {
  el.app.hidden = true;
  el.gate.hidden = false;
  el.displayName.value = state.name;
  el.displayName.focus();
}

function setConn(stateName, label) {
  el.connStatus.dataset.state = stateName;
  el.connStatus.textContent = label;
}

function startPolling() {
  if (state.pollTimer) return;
  state.liveMode = 'polling';
  setConn('live', 'Live (refresh)');
  state.pollTimer = setInterval(() => {
    refreshDocument().catch(() => {});
  }, 2500);
}

function stopPolling() {
  if (state.pollTimer) {
    clearInterval(state.pollTimer);
    state.pollTimer = null;
  }
}

function connectWs() {
  if (state.ws && (state.ws.readyState === WebSocket.OPEN || state.ws.readyState === WebSocket.CONNECTING)) {
    return;
  }
  // Hosted serverless has no /ws — fall back to polling after a short wait.
  const fallback = setTimeout(() => {
    if (state.liveMode === 'ws') return;
    startPolling();
  }, 2500);

  let ws;
  try {
    const wsUrl = appUrl('ws');
    wsUrl.protocol = location.protocol === 'https:' ? 'wss:' : 'ws:';
    ws = new WebSocket(wsUrl);
  } catch {
    clearTimeout(fallback);
    startPolling();
    return;
  }
  state.ws = ws;
  state.liveMode = 'connecting';
  setConn('connecting', 'Connecting…');

  ws.addEventListener('open', () => {
    clearTimeout(fallback);
    stopPolling();
    state.liveMode = 'ws';
    setConn('live', 'Live');
    ws.send(
      JSON.stringify({
        type: 'hello',
        name: state.name,
        reviewId: state.reviewId || undefined,
      })
    );
  });

  ws.addEventListener('message', (event) => {
    let msg;
    try {
      msg = JSON.parse(event.data);
    } catch {
      return;
    }
    if (msg.type === 'reviews' && Array.isArray(msg.reviews)) {
      applyReviews(msg.reviews, { preferId: state.reviewId });
    } else if (msg.type === 'document' && msg.document) {
      if (
        msg.document.reviewId &&
        state.reviewId &&
        msg.document.reviewId !== state.reviewId
      ) {
        return;
      }
      applyDocument(msg.document);
    } else if (msg.type === 'comment' && msg.comment) {
      if (msg.reviewId && state.reviewId && msg.reviewId !== state.reviewId) {
        return;
      }
      if (!state.document) return;
      state.document.comments = [...(state.document.comments || []), msg.comment];
      el.exportMenu.hidden = false;
      renderMain();
      renderComments();
    } else if (msg.type === 'suggestion' && msg.document) {
      if (msg.reviewId && state.reviewId && msg.reviewId !== state.reviewId) {
        return;
      }
      applyDocument(msg.document);
    } else if (msg.type === 'rowOk' && msg.document) {
      if (msg.reviewId && state.reviewId && msg.reviewId !== state.reviewId) {
        return;
      }
      applyDocument(msg.document);
    } else if (msg.type === 'presence') {
      if (msg.reviewId && state.reviewId && msg.reviewId !== state.reviewId) {
        return;
      }
      const names = (msg.reviewers || []).filter(Boolean);
      el.presence.textContent = names.length
        ? `${names.length} online: ${names.join(', ')}`
        : '';
    }
  });

  ws.addEventListener('close', () => {
    clearTimeout(fallback);
    if (state.liveMode === 'ws') {
      state.liveMode = 'offline';
      setConn('offline', 'Reconnecting…');
      clearTimeout(state.reconnectTimer);
      state.reconnectTimer = setTimeout(connectWs, 1500);
    } else {
      startPolling();
    }
  });

  ws.addEventListener('error', () => {
    try {
      ws.close();
    } catch {
      /* ignore */
    }
  });
}

function renderReviewSelect() {
  if (!el.reviewSelect) return;
  const reviews = state.reviews || [];
  el.reviewSelect.innerHTML = '';
  if (!reviews.length) {
    const opt = document.createElement('option');
    opt.value = '';
    opt.textContent = 'No reviews yet';
    el.reviewSelect.appendChild(opt);
  } else {
    for (const r of reviews) {
      const opt = document.createElement('option');
      opt.value = r.id;
      const label = r.title || r.filename || r.id;
      opt.textContent = `${label}${r.kind === 'word' ? ' (Word)' : ''}`;
      el.reviewSelect.appendChild(opt);
    }
  }
  el.reviewSelect.value = state.reviewId || '';
  const hasActive = Boolean(state.reviewId);
  if (el.replaceLabel) el.replaceLabel.hidden = !hasActive;
  if (el.deleteReview) el.deleteReview.hidden = !hasActive;
  updateActionLinks();
}

function applyReviews(reviews, opts) {
  state.reviews = Array.isArray(reviews) ? reviews : [];
  const prefer =
    (opts && opts.preferId) ||
    state.reviewId ||
    localStorage.getItem(REVIEW_STORAGE_KEY) ||
    '';
  let next = prefer;
  if (next && !state.reviews.some((r) => r.id === next)) next = '';
  if (!next && state.reviews.length === 1) next = state.reviews[0].id;
  if (!next && state.reviews.length) next = state.reviews[0].id;
  const changed = next !== state.reviewId;
  state.reviewId = next || '';
  if (state.reviewId) {
    localStorage.setItem(REVIEW_STORAGE_KEY, state.reviewId);
  } else {
    localStorage.removeItem(REVIEW_STORAGE_KEY);
  }
  renderReviewSelect();
  if (changed && state.reviewId) {
    joinReviewRoom(state.reviewId);
  }
}

function joinReviewRoom(reviewId) {
  if (
    state.ws &&
    state.ws.readyState === WebSocket.OPEN &&
    reviewId
  ) {
    state.ws.send(JSON.stringify({ type: 'join', reviewId }));
  }
}

async function selectReview(reviewId) {
  if (!reviewId || reviewId === state.reviewId) return;
  state.reviewId = reviewId;
  localStorage.setItem(REVIEW_STORAGE_KEY, reviewId);
  state.selection = null;
  renderReviewSelect();
  joinReviewRoom(reviewId);
  await refreshDocument();
}

async function refreshDocument() {
  try {
    const path = state.reviewId
      ? `api/document?reviewId=${encodeURIComponent(state.reviewId)}`
      : 'api/document';
    const res = await fetch(appUrl(path), { cache: 'no-store' });
    const doc = await readJsonResponse(res);
    if (Array.isArray(doc.reviews)) {
      applyReviews(doc.reviews, {
        preferId: doc.reviewId || state.reviewId,
      });
    }
    if (doc.reviewId) {
      state.reviewId = doc.reviewId;
      localStorage.setItem(REVIEW_STORAGE_KEY, doc.reviewId);
    }
    applyDocument(doc);
  } catch (err) {
    console.error(err);
  }
}

function updateActionLinks() {
  const id = state.reviewId;
  if (el.downloadLink) {
    el.downloadLink.href = id
      ? reviewApiHref('api/download', id)
      : appHref('api/download');
  }
  const exportJson = el.exportDropdown?.querySelector('a[download$=".json"]');
  const exportXlsx = el.exportDropdown?.querySelector('a[download$=".xlsx"]');
  if (exportJson) {
    exportJson.href = id
      ? reviewApiHref('api/export?format=json', id)
      : appHref('api/export?format=json');
  }
  if (exportXlsx) {
    exportXlsx.href = id
      ? reviewApiHref('api/export?format=xlsx', id)
      : appHref('api/export?format=xlsx');
  }
}

function applyDocument(doc) {
  state.document = doc;
  if (doc.reviewId) {
    state.reviewId = doc.reviewId;
    localStorage.setItem(REVIEW_STORAGE_KEY, doc.reviewId);
  }
  if (Array.isArray(doc.reviews)) {
    state.reviews = doc.reviews;
    renderReviewSelect();
  } else {
    updateActionLinks();
  }
  seedReviewerColorsFromDocument();
  if (doc.hasDocument && doc.kind === 'word') {
    state.activeSheet = WORD_SHEET;
    if (
      state.selection &&
      state.selection.scope === 'paragraph' &&
      !(doc.paragraphs || []).some((p) => p.index === state.selection.row)
    ) {
      state.selection = null;
    }
  } else if (doc.hasDocument && doc.sheets?.length) {
    if (!state.activeSheet || !doc.sheets.some((s) => s.name === state.activeSheet)) {
      state.activeSheet = doc.sheets[0].name;
    }
  } else {
    state.activeSheet = null;
    state.selection = null;
  }
  el.docTitle.textContent = doc.hasDocument
    ? doc.title ||
      doc.filename ||
      (doc.kind === 'word' ? 'Document' : 'Workbook')
    : state.reviews.length
      ? 'Select a review'
      : 'No document';
  el.downloadLink.hidden = !doc.hasDocument;
  updateActionLinks();
  el.exportMenu.hidden = !(
    doc.comments?.length ||
    doc.suggestions?.length ||
    doc.rowOks?.length
  );
  renderTabs();
  renderMain();
  updateSidePanel();
}

function renderMain() {
  const doc = state.document;
  if (!doc?.hasDocument) {
    el.sheetGrid.hidden = true;
    if (el.wordWrap) el.wordWrap.hidden = true;
    el.emptyState.hidden = false;
    return;
  }
  el.emptyState.hidden = true;
  if (doc.kind === 'word') {
    el.sheetGrid.hidden = true;
    if (el.wordWrap) el.wordWrap.hidden = false;
    renderWordView();
    return;
  }
  if (el.wordWrap) el.wordWrap.hidden = true;
  renderGrid();
}

function currentSheet() {
  if (!state.document?.sheets) return null;
  return state.document.sheets.find((s) => s.name === state.activeSheet) || null;
}

function renderTabs() {
  el.sheetTabs.innerHTML = '';
  if (isWordDoc()) {
    el.sheetTabs.hidden = true;
    return;
  }
  el.sheetTabs.hidden = false;
  const sheets = state.document?.sheets || [];
  for (const sheet of sheets) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'sheet-tab';
    btn.textContent = sheet.name;
    btn.setAttribute('aria-selected', String(sheet.name === state.activeSheet));
    btn.addEventListener('click', () => {
      state.activeSheet = sheet.name;
      state.selection = null;
      renderTabs();
      renderMain();
      updateSidePanel();
    });
    el.sheetTabs.appendChild(btn);
  }
}

function suggestionsForParagraph(index) {
  return (state.document?.suggestions || []).filter(
    (s) => s.sheet === WORD_SHEET && s.row === index
  );
}

function commentsForParagraph(index) {
  return (state.document?.comments || []).filter(
    (c) => c.sheet === WORD_SHEET && c.row === index
  );
}

function renderWordView() {
  if (!el.wordDoc || !el.wordOutline) return;
  el.wordDoc.innerHTML = '';
  el.wordOutline.innerHTML = '';
  const paragraphs = state.document?.paragraphs || [];
  const outlineTitle = document.createElement('h3');
  outlineTitle.textContent = 'Outline';
  el.wordOutline.appendChild(outlineTitle);

  for (const para of paragraphs) {
    const block = document.createElement('div');
    block.className = 'word-para';
    if (para.type && para.type !== 'paragraph') {
      block.classList.add(`word-type-${para.type}`);
    }
    block.dataset.index = String(para.index);
    block.dataset.id = para.id;
    if (para.type) block.dataset.type = para.type;
    if (
      state.selection &&
      state.selection.scope === 'paragraph' &&
      state.selection.row === para.index
    ) {
      block.classList.add('selected');
    }
    const okNames = reviewersWhoOked(WORD_SHEET, para.index);
    if (okNames.length) block.classList.add('has-row-ok');

    const gutter = document.createElement('div');
    gutter.className = 'word-gutter';
    const num = document.createElement('span');
    num.className = 'word-para-num';
    num.textContent = String(para.index);
    gutter.appendChild(num);
    if (okNames.length) {
      const marks = document.createElement('span');
      marks.className = 'row-ok-marks';
      marks.title = `OK: ${okNames.join(', ')}`;
      for (const name of okNames) {
        const tick = document.createElement('span');
        tick.className = 'row-ok-tick';
        tick.style.backgroundColor = colorForReviewer(name);
        tick.title = name;
        tick.textContent = '✓';
        marks.appendChild(tick);
      }
      gutter.appendChild(marks);
    }

    const body = document.createElement('div');
    body.className = 'word-para-body';
    body.innerHTML = para.html || '<p></p>';

    const reviewers = [
      ...new Set(
        commentsForParagraph(para.index)
          .map((c) => String(c.author || '').trim())
          .filter(Boolean)
      ),
    ].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));
    if (reviewers.length) {
      body.classList.add('has-comment');
      appendCommentMarks(body, reviewers);
    }

    const sugg = suggestionsForParagraph(para.index);
    if (sugg.length) {
      const box = document.createElement('div');
      box.className = 'word-suggestions';
      const label = document.createElement('strong');
      label.textContent = 'Suggestions';
      box.appendChild(label);
      for (const s of sugg) {
        const line = document.createElement('div');
        line.className = 'word-suggestion-item';
        line.textContent = `${s.author}: ${s.text}`;
        box.appendChild(line);
      }
      body.appendChild(box);
    }

    block.append(gutter, body);
    block.addEventListener('click', () => selectParagraph(para));
    el.wordDoc.appendChild(block);

    if (para.headingLevel != null && para.headingLevel >= 0) {
      const link = document.createElement('button');
      link.type = 'button';
      link.className = `outline-item level-${para.headingLevel}`;
      link.textContent = para.text || `(heading ${para.index})`;
      link.addEventListener('click', () => {
        selectParagraph(para);
        block.scrollIntoView({ behavior: 'smooth', block: 'center' });
      });
      el.wordOutline.appendChild(link);
    }
  }
}

function selectParagraph(para) {
  state.selection = {
    row: para.index,
    col: null,
    scope: 'paragraph',
    paragraphId: para.id,
  };
  state.activeSheet = WORD_SHEET;
  if (el.commentRowScope) el.commentRowScope.checked = true;
  renderMain();
  updateSidePanel();
}

function commentsForCell(sheetName, row, col) {
  const comments = state.document?.comments || [];
  return comments.filter(
    (c) =>
      c.sheet === sheetName &&
      c.row === row &&
      ((c.scope === 'row' && col === null) ||
        (c.scope === 'cell' && c.col === col) ||
        (col !== null && c.scope === 'row' && c.row === row) ||
        (col !== null && c.scope === 'cell' && c.col === col))
  );
}

function normalizeReviewerKey(name) {
  return String(name || '')
    .trim()
    .toLowerCase();
}

/** Session/document colour slots — same display name keeps the same hue. */
const reviewerColorIndex = new Map();

function seedReviewerColorsFromDocument() {
  const comments = state.document?.comments || [];
  const oks = state.document?.rowOks || [];
  const keys = [];
  const seen = new Set();
  for (const item of [...comments, ...oks]) {
    const key = normalizeReviewerKey(item.author);
    if (!key || seen.has(key)) continue;
    seen.add(key);
    keys.push(key);
  }
  keys.sort((a, b) => a.localeCompare(b));
  for (const key of keys) {
    if (!reviewerColorIndex.has(key)) {
      reviewerColorIndex.set(key, reviewerColorIndex.size);
    }
  }
}

function rowOksFor(sheetName, row) {
  return (state.document?.rowOks || []).filter(
    (o) => o.sheet === sheetName && o.row === row
  );
}

function reviewersWhoOked(sheetName, row) {
  const byKey = new Map();
  for (const o of rowOksFor(sheetName, row)) {
    const display = String(o.author || '').trim();
    if (!display) continue;
    const key = normalizeReviewerKey(display);
    if (!byKey.has(key)) byKey.set(key, display);
  }
  return [...byKey.values()].sort((a, b) =>
    a.localeCompare(b, undefined, { sensitivity: 'base' })
  );
}

function currentUserOked(sheetName, row) {
  const me = normalizeReviewerKey(state.name);
  if (!me) return false;
  return rowOksFor(sheetName, row).some(
    (o) => normalizeReviewerKey(o.author) === me
  );
}

/** Stable colour per display name (case-insensitive). Golden-angle slots stay visually distinct. */
function colorForReviewer(name) {
  const key = normalizeReviewerKey(name);
  if (!key) return 'hsl(160 42% 38%)';
  if (!reviewerColorIndex.has(key)) {
    reviewerColorIndex.set(key, reviewerColorIndex.size);
  }
  const idx = reviewerColorIndex.get(key);
  const hue = Math.round((idx * 137.508) % 360);
  const sat = 60 + (idx % 8); // 60–67%
  const light = 36 + (idx % 6); // 36–41%
  return `hsl(${hue} ${sat}% ${light}%)`;
}

/** Distinct reviewers who commented on this cell (cell comments + row-scoped). */
function reviewersForCell(sheetName, row, col) {
  const comments = state.document?.comments || [];
  const byKey = new Map();
  for (const c of comments) {
    if (c.sheet !== sheetName || c.row !== row) continue;
    if (!(c.scope === 'row' || (c.scope === 'cell' && c.col === col))) continue;
    const display = String(c.author || '').trim();
    if (!display) continue;
    const key = normalizeReviewerKey(display);
    if (!byKey.has(key)) byKey.set(key, display);
  }
  return [...byKey.values()].sort((a, b) =>
    a.localeCompare(b, undefined, { sensitivity: 'base' })
  );
}

function appendCommentMarks(td, reviewers) {
  if (!reviewers.length) return;
  td.classList.add('has-comment');
  const marks = document.createElement('span');
  marks.className = 'comment-marks';
  marks.title = reviewers.join(', ');
  marks.setAttribute(
    'aria-label',
    reviewers.length === 1
      ? `Comment from ${reviewers[0]}`
      : `Comments from ${reviewers.join(', ')}`
  );
  for (const name of reviewers) {
    const dot = document.createElement('span');
    dot.className = 'comment-dot';
    dot.style.backgroundColor = colorForReviewer(name);
    dot.title = name;
    marks.appendChild(dot);
  }
  td.appendChild(marks);
}

function renderGrid() {
  const sheet = currentSheet();
  const thead = el.sheetGrid.querySelector('thead');
  const tbody = el.sheetGrid.querySelector('tbody');
  thead.innerHTML = '';
  tbody.innerHTML = '';

  if (!sheet) {
    el.sheetGrid.hidden = true;
    el.emptyState.hidden = false;
    return;
  }

  el.emptyState.hidden = true;
  el.sheetGrid.hidden = false;

  const headRow = document.createElement('tr');
  const corner = document.createElement('th');
  corner.className = 'row-head';
  corner.textContent = '#';
  headRow.appendChild(corner);

  sheet.headers.forEach((header, colIdx) => {
    const th = document.createElement('th');
    th.textContent = header || `Column ${colIdx + 1}`;
    if (colIdx === sheet.suggestionColIndex) th.classList.add('suggest-col');
    headRow.appendChild(th);
  });
  thead.appendChild(headRow);

  for (const row of sheet.rows) {
    const tr = document.createElement('tr');
    if (state.selection && state.selection.row === row.rowIndex) {
      tr.classList.add('selected');
    }

    const rh = document.createElement('td');
    rh.className = 'row-head';
    const okNames = reviewersWhoOked(sheet.name, row.rowIndex);
    if (okNames.length) {
      rh.classList.add('row-ok');
      tr.classList.add('has-row-ok');
    }
    const rowLabel = document.createElement('span');
    rowLabel.className = 'row-num';
    rowLabel.textContent = String(row.rowIndex);
    rh.appendChild(rowLabel);
    if (okNames.length) {
      const okMarks = document.createElement('span');
      okMarks.className = 'row-ok-marks';
      okMarks.title = `OK: ${okNames.join(', ')}`;
      okMarks.setAttribute(
        'aria-label',
        okNames.length === 1
          ? `Marked OK by ${okNames[0]}`
          : `Marked OK by ${okNames.join(', ')}`
      );
      for (const name of okNames) {
        const tick = document.createElement('span');
        tick.className = 'row-ok-tick';
        tick.style.backgroundColor = colorForReviewer(name);
        tick.title = name;
        tick.textContent = '✓';
        okMarks.appendChild(tick);
      }
      rh.appendChild(okMarks);
    }
    rh.title = okNames.length
      ? `Select entire row · OK: ${okNames.join(', ')}`
      : 'Select entire row';
    rh.addEventListener('click', (e) => {
      e.stopPropagation();
      selectRow(row.rowIndex);
    });
    tr.appendChild(rh);

    row.cells.forEach((value, colIdx) => {
      const td = document.createElement('td');
      td.textContent = value;
      if (colIdx === sheet.suggestionColIndex) td.classList.add('suggest-col');
      appendCommentMarks(
        td,
        reviewersForCell(sheet.name, row.rowIndex, colIdx)
      );
      if (
        state.selection &&
        state.selection.scope === 'cell' &&
        state.selection.row === row.rowIndex &&
        state.selection.col === colIdx
      ) {
        td.classList.add('selected-cell');
      }
      td.addEventListener('click', () => selectCell(row.rowIndex, colIdx));
      tr.appendChild(td);
    });

    tbody.appendChild(tr);
  }
}

function selectCell(row, col) {
  state.selection = { row, col, scope: 'cell' };
  el.commentRowScope.checked = false;
  renderMain();
  updateSidePanel();
}

function selectRow(row) {
  state.selection = { row, col: null, scope: 'row' };
  el.commentRowScope.checked = true;
  renderMain();
  updateSidePanel();
}

function colLetter(index) {
  let n = index;
  let s = '';
  while (n >= 0) {
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

function updateSidePanel() {
  const sheet = currentSheet();
  const sel = state.selection;
  const word = isWordDoc();
  const enabled = Boolean(
    sel && (word ? state.document?.paragraphs?.length : sheet)
  );

  el.commentText.disabled = !enabled;
  el.commentCategory.disabled = !enabled;
  el.commentRowScope.disabled = !enabled || word;
  el.commentSubmit.disabled = !enabled;
  el.suggestionText.disabled = !enabled;
  el.suggestionSubmit.disabled = !enabled;
  el.rowOkCheck.disabled = !enabled;

  if (word) {
    el.commentRowScope.checked = true;
    el.commentRowScope.parentElement.hidden = true;
    if (el.rowOkHint) {
      el.rowOkHint.textContent =
        'Mark this paragraph as OK for your review. Multiple reviewers can each tick their own box.';
    }
    if (el.rowOkLabel) el.rowOkLabel.textContent = 'This paragraph is OK';
    if (el.suggestionHint) {
      el.suggestionHint.innerHTML =
        'Proposed rewrite for the selected paragraph, attributed to you (shown under the paragraph).';
    }
    el.suggestionText.placeholder = 'Proposed rewrite for this paragraph…';
  } else {
    el.commentRowScope.parentElement.hidden = false;
    if (el.rowOkHint) {
      el.rowOkHint.textContent =
        'Mark this row as OK for your review. Multiple reviewers can each tick their own box.';
    }
    if (el.rowOkLabel) el.rowOkLabel.textContent = 'This line is OK';
    if (el.suggestionHint) {
      el.suggestionHint.innerHTML =
        'Writes into the <strong>Suggestions</strong> column for the selected row, attributed to you.';
    }
    el.suggestionText.placeholder = 'Proposed change for this row…';
  }

  if (!enabled) {
    el.selectionLabel.textContent = word
      ? 'Select a paragraph'
      : 'Select a cell or row';
    el.rowOkCheck.checked = false;
    el.rowOkList.textContent = '';
    renderComments();
    return;
  }

  if (word || sel.scope === 'paragraph') {
    el.selectionLabel.textContent = `Paragraph ${sel.row}`;
  } else if (sel.scope === 'row' || el.commentRowScope.checked) {
    el.selectionLabel.textContent = `Row ${sel.row} on “${sheet.name}”`;
  } else {
    el.selectionLabel.textContent = `Cell ${colLetter(sel.col)}${sel.row} on “${sheet.name}”`;
  }
  renderRowOk();
  renderComments();
}

function renderRowOk() {
  const sheet = currentSheet();
  const sel = state.selection;
  if (!sheet || !sel) {
    el.rowOkCheck.checked = false;
    el.rowOkList.textContent = '';
    return;
  }
  const sheetName = isWordDoc() ? WORD_SHEET : sheet.name;
  const names = reviewersWhoOked(sheetName, sel.row);
  el.rowOkCheck.checked = currentUserOked(sheetName, sel.row);
  const label = isWordDoc() ? 'paragraph' : 'line';
  if (!names.length) {
    el.rowOkList.textContent = `No one has marked this ${label} OK yet.`;
  } else if (names.length === 1) {
    el.rowOkList.textContent = `OK: ${names[0]}`;
  } else {
    el.rowOkList.textContent = `OK (${names.length}): ${names.join(', ')}`;
  }
}

function renderComments() {
  el.commentList.innerHTML = '';
  const sheet = currentSheet();
  const sel = state.selection;
  if (!sheet || !sel) {
    const li = document.createElement('li');
    li.className = 'empty-note';
    li.textContent = 'No selection.';
    el.commentList.appendChild(li);
    return;
  }

  const sheetName = isWordDoc() ? WORD_SHEET : sheet.name;
  const scopeIsRow =
    isWordDoc() ||
    sel.scope === 'paragraph' ||
    el.commentRowScope.checked ||
    sel.scope === 'row';
  const comments = (state.document.comments || []).filter((c) => {
    if (c.sheet !== sheetName || c.row !== sel.row) return false;
    if (scopeIsRow) return true;
    return c.scope === 'cell' && c.col === sel.col;
  });

  if (!comments.length) {
    const li = document.createElement('li');
    li.className = 'empty-note';
    li.textContent = 'No comments yet for this selection.';
    el.commentList.appendChild(li);
    return;
  }

  comments
    .slice()
    .sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt)))
    .forEach((c) => {
      const info = categoryInfo(c.category || c.categoryTag);
      const li = document.createElement('li');
      li.dataset.category = info.tag.slice(1);
      const authorColor = colorForReviewer(c.author);
      li.style.borderLeftColor = authorColor;
      const meta = document.createElement('div');
      meta.className = 'meta';
      const who = document.createElement('span');
      who.className = 'who';
      const badge = document.createElement('span');
      badge.className = `cat-badge cat-${info.tag.slice(1)}`;
      badge.textContent = info.tag;
      badge.title = info.label;
      const authorDot = document.createElement('span');
      authorDot.className = 'comment-dot author-dot';
      authorDot.style.backgroundColor = authorColor;
      authorDot.title = c.author;
      const author = document.createElement('span');
      author.textContent = c.author;
      who.append(badge, authorDot, author);
      const when = document.createElement('span');
      when.textContent =
        c.scope === 'row'
          ? `row · ${formatTime(c.createdAt)}`
          : `${colLetter(c.col)}${c.row} · ${formatTime(c.createdAt)}`;
      meta.append(who, when);
      const body = document.createElement('div');
      body.className = 'body';
      body.textContent = c.text;
      li.append(meta, body);
      el.commentList.appendChild(li);
    });
}

function formatTime(iso) {
  try {
    return new Date(iso).toLocaleString(undefined, {
      month: 'short',
      day: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    });
  } catch {
    return '';
  }
}

async function claimDisplayName(name) {
  const res = await fetch(appUrl('api/reviewer'), {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name }),
  });
  const body = await readJsonResponse(res);
  if (!res.ok) {
    throw new Error(body.error || 'Could not claim display name');
  }
  return body.name || name;
}

async function enterWithName(name) {
  if (state.authRequired) {
    const claimed = await claimDisplayName(name);
    state.name = claimed;
  } else {
    state.name = name;
  }
  localStorage.setItem(STORAGE_KEY, state.name);
  showApp();
}

el.nameForm.addEventListener('submit', async (e) => {
  e.preventDefault();
  const name = el.displayName.value.trim();
  if (!name) return;
  el.nameForm.querySelector('button[type="submit"]')?.setAttribute('disabled', 'disabled');
  try {
    await enterWithName(name);
  } catch (err) {
    alert(err.message || 'Could not set display name');
  } finally {
    el.nameForm.querySelector('button[type="submit"]')?.removeAttribute('disabled');
  }
});

el.changeName.addEventListener('click', () => {
  if (state.ws) {
    try {
      state.ws.close();
    } catch {
      /* ignore */
    }
  }
  showGate();
});

el.commentRowScope.addEventListener('change', () => {
  if (!state.selection || isWordDoc()) return;
  if (el.commentRowScope.checked) {
    state.selection = { ...state.selection, scope: 'row', col: null };
  } else if (state.selection.col == null) {
    state.selection = { ...state.selection, scope: 'cell', col: 0 };
  } else {
    state.selection = { ...state.selection, scope: 'cell' };
  }
  renderMain();
  updateSidePanel();
});

el.commentSubmit.addEventListener('click', async () => {
  const sheet = currentSheet();
  const sel = state.selection;
  const text = el.commentText.value.trim();
  if (!sel || !text) return;
  if (!isWordDoc() && !sheet) return;

  const word = isWordDoc();
  const scope = word || el.commentRowScope.checked ? 'row' : 'cell';
  const payload = {
    author: state.name,
    sheet: word ? WORD_SHEET : sheet.name,
    scope,
    row: sel.row,
    col: scope === 'cell' ? sel.col : null,
    category: selectedCategory(),
    text,
    reviewId: state.reviewId,
  };
  if (word && sel.paragraphId) payload.paragraphId = sel.paragraphId;

  el.commentSubmit.disabled = true;
  try {
    const res = await fetch(appUrl('api/comments'), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    const comment = await readJsonResponse(res);
    if (!res.ok) {
      alert(comment.error || 'Could not post comment');
      return;
    }
    el.commentText.value = '';
    state.document.comments = [...(state.document.comments || []), comment];
    const seen = new Set();
    state.document.comments = state.document.comments.filter((c) => {
      if (seen.has(c.id)) return false;
      seen.add(c.id);
      return true;
    });
    el.exportMenu.hidden = false;
    renderMain();
    renderComments();
  } catch (err) {
    alert(err.message || 'Could not post comment');
  } finally {
    updateSidePanel();
  }
});

el.suggestionSubmit.addEventListener('click', async () => {
  const sheet = currentSheet();
  const sel = state.selection;
  const text = el.suggestionText.value.trim();
  if (!sel || !text) return;
  if (!isWordDoc() && !sheet) return;

  el.suggestionSubmit.disabled = true;
  try {
    const res = await fetch(appUrl('api/suggestions'), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        author: state.name,
        sheet: isWordDoc() ? WORD_SHEET : sheet.name,
        row: sel.row,
        text,
        reviewId: state.reviewId,
        ...(sel.paragraphId ? { paragraphId: sel.paragraphId } : {}),
      }),
    });
    const body = await readJsonResponse(res);
    if (!res.ok) {
      alert(body.error || 'Could not add suggestion');
      return;
    }
    if (body.document) applyDocument(body.document);
    el.exportMenu.hidden = false;
    el.suggestionText.value = '';
  } catch (err) {
    alert(err.message || 'Could not add suggestion');
  } finally {
    updateSidePanel();
  }
});

el.rowOkCheck.addEventListener('change', async () => {
  const sheet = currentSheet();
  const sel = state.selection;
  if (!sel || !state.name) {
    el.rowOkCheck.checked = false;
    return;
  }
  if (!isWordDoc() && !sheet) {
    el.rowOkCheck.checked = false;
    return;
  }
  const wantOk = el.rowOkCheck.checked;
  el.rowOkCheck.disabled = true;
  try {
    const res = await fetch(appUrl('api/oks'), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        author: state.name,
        sheet: isWordDoc() ? WORD_SHEET : sheet.name,
        row: sel.row,
        ok: wantOk,
        reviewId: state.reviewId,
      }),
    });
    const body = await readJsonResponse(res);
    if (!res.ok) {
      el.rowOkCheck.checked = !wantOk;
      alert(body.error || 'Could not update line OK');
      return;
    }
    if (body.document) applyDocument(body.document);
    else {
      el.exportMenu.hidden = false;
      renderMain();
      renderRowOk();
    }
  } catch (err) {
    el.rowOkCheck.checked = !wantOk;
    alert(err.message || 'Could not update line OK');
  } finally {
    updateSidePanel();
  }
});

el.exportToggle.addEventListener('click', (e) => {
  e.stopPropagation();
  const open = el.exportDropdown.hidden;
  el.exportDropdown.hidden = !open;
  el.exportToggle.setAttribute('aria-expanded', String(open));
});

document.addEventListener('click', () => {
  if (!el.exportDropdown.hidden) {
    el.exportDropdown.hidden = true;
    el.exportToggle.setAttribute('aria-expanded', 'false');
  }
});

el.exportDropdown.addEventListener('click', (e) => {
  e.stopPropagation();
});

async function uploadDocument(file, { replace } = {}) {
  if (!file) return;
  if (!/\.(xlsx|docx)$/i.test(file.name)) {
    alert('Please upload an .xlsx or .docx file.');
    return;
  }
  if (replace && !state.reviewId) {
    alert('Select a review before replacing its document.');
    return;
  }
  const form = new FormData();
  form.append('file', file, file.name);
  const url = replace
    ? withReviewQuery('api/upload', state.reviewId)
    : appUrl('api/upload');
  try {
    const res = await fetch(url, { method: 'POST', body: form });
    const doc = await readJsonResponse(res);
    if (!res.ok) {
      alert(doc.error || 'Upload failed');
      return;
    }
    state.selection = null;
    if (Array.isArray(doc.reviews)) {
      applyReviews(doc.reviews, { preferId: doc.reviewId });
    }
    if (doc.reviewId) {
      state.reviewId = doc.reviewId;
      localStorage.setItem(REVIEW_STORAGE_KEY, doc.reviewId);
      joinReviewRoom(doc.reviewId);
    }
    applyDocument(doc);
  } catch (err) {
    alert('Upload failed: ' + (err.message || String(err)));
  }
}

el.fileInput.addEventListener('change', async () => {
  const file = el.fileInput.files && el.fileInput.files[0];
  el.fileInput.value = '';
  await uploadDocument(file, { replace: false });
});

if (el.replaceInput) {
  el.replaceInput.addEventListener('change', async () => {
    const file = el.replaceInput.files && el.replaceInput.files[0];
    el.replaceInput.value = '';
    await uploadDocument(file, { replace: true });
  });
}

if (el.reviewSelect) {
  el.reviewSelect.addEventListener('change', async () => {
    const id = el.reviewSelect.value;
    if (!id) return;
    await selectReview(id);
  });
}

if (el.deleteReview) {
  el.deleteReview.addEventListener('click', async () => {
    if (!state.reviewId) return;
    const current =
      state.reviews.find((r) => r.id === state.reviewId) || null;
    const label = current?.title || current?.filename || 'this review';
    if (!confirm(`Delete review “${label}”? Comments for it are removed.`)) {
      return;
    }
    try {
      const res = await fetch(appUrl(`api/reviews/${state.reviewId}`), {
        method: 'DELETE',
      });
      const body = await readJsonResponse(res);
      if (!res.ok) {
        alert(body.error || 'Could not delete review');
        return;
      }
      state.selection = null;
      state.reviewId = '';
      localStorage.removeItem(REVIEW_STORAGE_KEY);
      applyReviews(body.reviews || [], { preferId: '' });
      await refreshDocument();
    } catch (err) {
      alert(err.message || 'Could not delete review');
    }
  });
}

// Boot: self-host uses typed name only; Cursor hosting re-claims against identity.
(async function boot() {
  let me = { authRequired: false };
  try {
    const res = await fetch(appUrl('api/me'), { cache: 'no-store' });
    me = await readJsonResponse(res);
    state.authRequired = Boolean(me.authRequired);
  } catch (err) {
    console.error(err);
    state.authRequired = false;
  }

  updateActionLinks();

  if (!state.name) {
    showGate();
    return;
  }

  if (!state.authRequired) {
    showApp();
    return;
  }

  try {
    if (me.claimedName) {
      state.name = me.claimedName;
      localStorage.setItem(STORAGE_KEY, me.claimedName);
      showApp();
      return;
    }
    await enterWithName(state.name);
  } catch (err) {
    console.error(err);
    showGate();
  }
})();
