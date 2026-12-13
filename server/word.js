'use strict';

/**
 * Paragraph-anchored .docx parse for peer review.
 * Extracts paragraphs, tables, and pictures (via relationship media parts).
 * Uses JSZip (vendored) + a small OOXML walk — no CDN.
 */

const crypto = require('crypto');
const path = require('path');
const JSZip = require('jszip');
const { assertSafeZipBuffer } = require('./zip-guard');
const { createNumberingResolver } = require('./word-numbering');

/** Sheet name used to store Word block anchors in comments/suggestions/oks. */
const WORD_SHEET = 'Document';

const MAX_UNCOMPRESSED_BYTES = 40 * 1024 * 1024;
const MAX_BLOCKS = 8_000;
const MAX_PARAGRAPH_CHARS = 8_000;
const MAX_IMAGES = 80;
const MAX_IMAGE_BYTES = 2_500_000;
const MAX_TABLE_CELLS = 5_000;

const HEADING_LEVELS = {
  Title: 0,
  heading1: 1,
  Heading1: 1,
  heading2: 2,
  Heading2: 2,
  heading3: 3,
  Heading3: 3,
  heading4: 4,
  Heading4: 4,
  heading5: 5,
  Heading5: 5,
  heading6: 6,
  Heading6: 6,
};

const IMAGE_MIME = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.bmp': 'image/bmp',
};

/** @type {Map<string, { mime: string, buffer: Buffer }>} */
const mediaStore =
  globalThis.__peerReviewWordMedia ||
  (globalThis.__peerReviewWordMedia = new Map());

function mediaKey(reviewId, id) {
  const mid = String(id || '');
  if (!reviewId) return mid;
  return `${String(reviewId)}:${mid}`;
}

function clearWordMedia(reviewId) {
  if (!reviewId) {
    mediaStore.clear();
    return;
  }
  const prefix = `${String(reviewId)}:`;
  for (const key of [...mediaStore.keys()]) {
    if (key.startsWith(prefix)) mediaStore.delete(key);
  }
}

function getWordMedia(id, reviewId) {
  const mid = String(id || '');
  if (reviewId) {
    return mediaStore.get(mediaKey(reviewId, mid)) || null;
  }
  if (mediaStore.has(mid)) return mediaStore.get(mid);
  // Fallback: unique suffix match when reviewId omitted.
  for (const [key, value] of mediaStore) {
    if (key === mid || key.endsWith(`:${mid}`)) return value;
  }
  return null;
}

function assertSafeDocxBuffer(buffer) {
  try {
    assertSafeZipBuffer(buffer, MAX_UNCOMPRESSED_BYTES);
  } catch (err) {
    if (err && typeof err.message === 'string') {
      err.message = err.message
        .replace(/\.xlsx/gi, '.docx')
        .replace(/Workbook/g, 'Document');
    }
    throw err;
  }
}

function decodeXmlEntities(text) {
  return String(text || '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function normalizeText(text) {
  return String(text || '')
    .replace(/\u00a0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function blockId(index, text) {
  const hash = crypto
    .createHash('sha1')
    .update(normalizeText(text))
    .digest('hex')
    .slice(0, 10);
  return `p-${index}-${hash}`;
}

function headingLevelFromStyle(styleVal) {
  if (!styleVal) return null;
  if (Object.prototype.hasOwnProperty.call(HEADING_LEVELS, styleVal)) {
    return HEADING_LEVELS[styleVal];
  }
  const m = /^[Hh]eading\s*([1-6])$/.exec(styleVal);
  if (m) return Number(m[1]);
  return null;
}

function escapeHtml(text) {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Find end index (exclusive) of an element starting at `start` (`<w:name ...>`).
 */
function findElementEnd(xml, start, localName) {
  const openRe = new RegExp(`<w:${localName}(\\s[^>]*)?>`, 'iy');
  const closeTag = `</w:${localName}>`;
  openRe.lastIndex = start;
  const open = openRe.exec(xml);
  if (!open || open.index !== start) {
    // self-check failed — try simple
    const gt = xml.indexOf('>', start);
    if (gt === -1) return xml.length;
    if (xml[gt - 1] === '/') return gt + 1;
  }
  const firstGt = xml.indexOf('>', start);
  if (firstGt === -1) return xml.length;
  if (xml[firstGt - 1] === '/') return firstGt + 1;

  let depth = 1;
  let i = firstGt + 1;
  const openToken = `<w:${localName}`;
  while (i < xml.length && depth > 0) {
    const nextOpen = xml.indexOf(openToken, i);
    const nextClose = xml.indexOf(closeTag, i);
    if (nextClose === -1) return xml.length;
    if (nextOpen !== -1 && nextOpen < nextClose) {
      const after = nextOpen + openToken.length;
      const ch = xml[after];
      if (ch === '>' || ch === '/' || /\s/.test(ch || '')) {
        const gt = xml.indexOf('>', nextOpen);
        if (gt !== -1 && xml[gt - 1] === '/') {
          i = gt + 1;
          continue;
        }
        depth += 1;
        i = (gt === -1 ? nextOpen + openToken.length : gt + 1);
        continue;
      }
      i = after;
      continue;
    }
    depth -= 1;
    i = nextClose + closeTag.length;
    if (depth === 0) return i;
  }
  return xml.length;
}

function extractTopLevelBlocks(bodyXml) {
  const blocks = [];
  let i = 0;
  while (i < bodyXml.length) {
    const tblAt = bodyXml.indexOf('<w:tbl', i);
    const pAt = bodyXml.indexOf('<w:p', i);
    let next = -1;
    let kind = null;
    if (tblAt === -1 && pAt === -1) break;
    if (tblAt === -1 || (pAt !== -1 && pAt < tblAt)) {
      // ensure real w:p tag not w:pPr / w:pStyle etc.
      const after = bodyXml.slice(pAt, pAt + 8);
      if (/^<w:p(\s|>|\/)/.test(after)) {
        next = pAt;
        kind = 'paragraph';
      } else {
        i = pAt + 4;
        continue;
      }
    } else {
      const after = bodyXml.slice(tblAt, tblAt + 10);
      if (/^<w:tbl(\s|>|\/)/.test(after)) {
        next = tblAt;
        kind = 'table';
      } else {
        i = tblAt + 6;
        continue;
      }
    }
    // Skip if this w:p is not top-level (inside a table we already passed).
    // Because we consume tables wholly first when tbl comes first, nested ps are skipped.
    const end = findElementEnd(bodyXml, next, kind === 'table' ? 'tbl' : 'p');
    blocks.push({ kind, xml: bodyXml.slice(next, end) });
    i = end;
  }
  return blocks;
}

function textFromRuns(xmlFragment) {
  let raw = '';
  const withBreaks = String(xmlFragment || '')
    .replace(/<w:tab\b[^>]*\/>/gi, '\t')
    .replace(/<w:br\b[^>]*\/>/gi, '\n');
  const textRe = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>/gi;
  let tm;
  while ((tm = textRe.exec(withBreaks))) {
    raw += decodeXmlEntities(tm[1]);
  }
  return raw.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
}

function parseRelationships(relsXml) {
  /** @type {Map<string, string>} */
  const map = new Map();
  if (!relsXml) return map;
  const re =
    /<Relationship\b[^>]*\bId="([^"]+)"[^>]*\bTarget="([^"]+)"[^>]*\/?>/gi;
  let m;
  while ((m = re.exec(relsXml))) {
    map.set(m[1], m[2].replace(/\\/g, '/'));
  }
  // Target-first attribute order
  const re2 =
    /<Relationship\b[^>]*\bTarget="([^"]+)"[^>]*\bId="([^"]+)"[^>]*\/?>/gi;
  while ((m = re2.exec(relsXml))) {
    if (!map.has(m[2])) map.set(m[2], m[1].replace(/\\/g, '/'));
  }
  return map;
}

function resolveMediaPath(target) {
  let t = String(target || '');
  if (t.startsWith('/')) t = t.slice(1);
  if (t.startsWith('word/')) return t;
  return path.posix.normalize(`word/${t}`);
}

function mimeForMediaPath(mediaPath) {
  const ext = path.posix.extname(mediaPath).toLowerCase();
  return IMAGE_MIME[ext] || null;
}

/**
 * @param {string} fragmentXml
 * @param {Map<string, string>} rels
 * @param {import('jszip')} zip
 * @param {{ count: number }} imageCounter
 * @param {string|null} reviewId
 */
async function imagesHtmlFromFragment(fragmentXml, rels, zip, imageCounter, reviewId) {
  const parts = [];
  const embedRe =
    /(?:r:embed|r:link)=["'](rId[^"']+)["']/gi;
  const seen = new Set();
  let m;
  while ((m = embedRe.exec(fragmentXml))) {
    const rid = m[1];
    if (seen.has(rid)) continue;
    seen.add(rid);
    const target = rels.get(rid);
    if (!target) continue;
    if (/^https?:/i.test(target) || target.startsWith('#')) continue;
    const mediaPath = resolveMediaPath(target);
    const mime = mimeForMediaPath(mediaPath);
    if (!mime) {
      parts.push(
        `<div class="word-image-fallback">Unsupported image (${escapeHtml(
          path.posix.basename(mediaPath)
        )})</div>`
      );
      continue;
    }
    if (imageCounter.count >= MAX_IMAGES) {
      parts.push(`<div class="word-image-fallback">Image omitted (limit)</div>`);
      continue;
    }
    const file =
      zip.file(mediaPath) ||
      zip.file(mediaPath.replace(/^word\//, '')) ||
      zip.file(`/${mediaPath}`);
    if (!file) {
      parts.push(`<div class="word-image-fallback">Missing image</div>`);
      continue;
    }
    let buf = Buffer.from(await file.async('nodebuffer'));
    if (buf.length > MAX_IMAGE_BYTES) {
      parts.push(
        `<div class="word-image-fallback">Image too large to preview</div>`
      );
      continue;
    }
    imageCounter.count += 1;
    const id = crypto.createHash('sha1').update(buf).digest('hex').slice(0, 20);
    mediaStore.set(mediaKey(reviewId, id), { mime, buffer: buf });
    const q = reviewId
      ? `?reviewId=${encodeURIComponent(String(reviewId))}`
      : '';
    parts.push(
      `<figure class="word-figure"><img src="api/word-media/${id}${q}" alt="" loading="lazy" /></figure>`
    );
  }
  return parts.join('');
}

function normalizeNumberLabel(numberLabel) {
  if (!numberLabel) return null;
  // Word often uses tab/space suffix; keep a single trailing space for reading view.
  const core = String(numberLabel).replace(/[\t ]+$/g, '').replace(/\t/g, ' ').trim();
  if (!core) return null;
  return `${core} `;
}

function applyNumberPrefix(text, numberLabel) {
  const label = normalizeNumberLabel(numberLabel);
  if (!label) return text || '';
  return `${label}${text || ''}`;
}

function numberSpanHtml(numberLabel) {
  const label = normalizeNumberLabel(numberLabel);
  if (!label) return '';
  return `<span class="word-list-num">${escapeHtml(label)}</span>`;
}

async function blockFromParagraph(
  pXml,
  index,
  rels,
  zip,
  imageCounter,
  numbering,
  reviewId
) {
  const styleMatch =
    /<w:pStyle\b[^>]*\bw:val="([^"]+)"/i.exec(pXml) ||
    /<w:pStyle\b[^>]*\bw:val='([^']+)'/i.exec(pXml);
  const headingLevel = headingLevelFromStyle(styleMatch && styleMatch[1]);
  const numberLabel = numbering ? numbering.nextLabel(pXml) : null;
  let text = textFromRuns(pXml);
  if (text.length > MAX_PARAGRAPH_CHARS) text = text.slice(0, MAX_PARAGRAPH_CHARS);
  const imagesHtml = await imagesHtmlFromFragment(
    pXml,
    rels,
    zip,
    imageCounter,
    reviewId
  );
  const hasDrawing = /<w:drawing\b|<w:pict\b|<v:imagedata\b/i.test(pXml);

  if (!text && !numberLabel && !imagesHtml && !hasDrawing && !/<w:pPr\b/i.test(pXml)) {
    return null;
  }

  const displayText = applyNumberPrefix(text, numberLabel).slice(
    0,
    MAX_PARAGRAPH_CHARS
  );

  const tag =
    headingLevel === 0
      ? 'h1'
      : headingLevel >= 1 && headingLevel <= 6
        ? `h${headingLevel}`
        : 'p';

  const bodyHtml = escapeHtml(text).replace(/\n/g, '<br>');
  const prefixed = `${numberSpanHtml(numberLabel)}${bodyHtml}`;

  let html;
  if ((text || numberLabel) && imagesHtml) {
    html = `<${tag}>${prefixed}</${tag}>${imagesHtml}`;
  } else if (imagesHtml && !text && !numberLabel) {
    html = imagesHtml;
  } else if (text || numberLabel) {
    html = `<${tag}>${prefixed}</${tag}>`;
  } else {
    html = `<${tag} class="empty-para">\u00a0</${tag}>`;
  }

  const type = imagesHtml && !text && !numberLabel ? 'image' : 'paragraph';
  const id = blockId(index, displayText || imagesHtml || `empty-${index}`);
  return {
    id,
    index,
    type,
    text: displayText,
    numberLabel: normalizeNumberLabel(numberLabel),
    headingLevel,
    html,
  };
}

async function blockFromTable(tblXml, index, rels, zip, imageCounter, reviewId) {
  const rows = [];
  let cellCount = 0;
  let rowXmlStart = 0;
  while (true) {
    const rAt = tblXml.indexOf('<w:tr', rowXmlStart);
    if (rAt === -1) break;
    if (!/^<w:tr(\s|>|\/)/.test(tblXml.slice(rAt, rAt + 8))) {
      rowXmlStart = rAt + 5;
      continue;
    }
    const rEnd = findElementEnd(tblXml, rAt, 'tr');
    const trXml = tblXml.slice(rAt, rEnd);
    const cells = [];
    let cStart = 0;
    while (true) {
      const cAt = trXml.indexOf('<w:tc', cStart);
      if (cAt === -1) break;
      if (!/^<w:tc(\s|>|\/)/.test(trXml.slice(cAt, cAt + 8))) {
        cStart = cAt + 5;
        continue;
      }
      const cEnd = findElementEnd(trXml, cAt, 'tc');
      const tcXml = trXml.slice(cAt, cEnd);
      cellCount += 1;
      if (cellCount > MAX_TABLE_CELLS) {
        const err = new Error(`Table is too large (max ${MAX_TABLE_CELLS} cells)`);
        err.status = 413;
        throw err;
      }
      const cellText = textFromRuns(tcXml);
      const cellImgs = await imagesHtmlFromFragment(
        tcXml,
        rels,
        zip,
        imageCounter,
        reviewId
      );
      const inner = cellText
        ? `<div>${escapeHtml(cellText).replace(/\n/g, '<br>')}</div>`
        : '';
      cells.push(
        `<td>${inner}${cellImgs || (inner ? '' : '&nbsp;')}</td>`
      );
      cStart = cEnd;
    }
    if (cells.length) rows.push(`<tr>${cells.join('')}</tr>`);
    rowXmlStart = rEnd;
  }

  const plain = textFromRuns(tblXml);
  const html = `<div class="word-table-wrap"><table class="word-table">${rows.join(
    ''
  )}</table></div>`;
  return {
    id: blockId(index, plain || `table-${index}`),
    index,
    type: 'table',
    text: normalizeText(plain).slice(0, MAX_PARAGRAPH_CHARS),
    headingLevel: null,
    html,
  };
}

/**
 * @returns {Promise<{ paragraphs: Array<object> }>}
 */
async function blocksFromDocument(
  xml,
  relsXml,
  zip,
  numberingXml,
  stylesXml,
  reviewId
) {
  const bodyMatch = /<w:body\b[^>]*>([\s\S]*?)<\/w:body>/i.exec(xml);
  const body = bodyMatch ? bodyMatch[1] : xml;
  const rels = parseRelationships(relsXml);
  const numbering = createNumberingResolver(numberingXml || '', stylesXml || '');
  const top = extractTopLevelBlocks(body);
  const paragraphs = [];
  const imageCounter = { count: 0 };
  let index = 0;

  for (const item of top) {
    index += 1;
    if (index > MAX_BLOCKS) {
      const err = new Error(`Too many document blocks (max ${MAX_BLOCKS})`);
      err.status = 413;
      throw err;
    }
    let block;
    if (item.kind === 'table') {
      block = await blockFromTable(
        item.xml,
        index,
        rels,
        zip,
        imageCounter,
        reviewId
      );
    } else {
      block = await blockFromParagraph(
        item.xml,
        index,
        rels,
        zip,
        imageCounter,
        numbering,
        reviewId
      );
      if (!block) {
        index -= 1;
        continue;
      }
    }
    paragraphs.push(block);
  }

  if (!paragraphs.length) {
    const err = new Error('No readable content found in this .docx');
    err.status = 400;
    throw err;
  }

  return { paragraphs };
}

/**
 * @param {Buffer} buffer
 * @param {{ reviewId?: string|null }} [opts]
 */
async function parseDocx(buffer, opts) {
  if (!Buffer.isBuffer(buffer) || buffer.length < 4) {
    const err = new Error('Invalid or empty .docx file');
    err.status = 400;
    throw err;
  }
  assertSafeDocxBuffer(buffer);
  const reviewId = opts && opts.reviewId ? String(opts.reviewId) : null;

  let zip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    const err = new Error('Invalid or corrupted .docx file');
    err.status = 400;
    throw err;
  }

  const docFile = zip.file('word/document.xml') || zip.file('/word/document.xml');
  if (!docFile) {
    const err = new Error(
      'Not a valid Word document (missing word/document.xml)'
    );
    err.status = 400;
    throw err;
  }
  const relsFile =
    zip.file('word/_rels/document.xml.rels') ||
    zip.file('/word/_rels/document.xml.rels');
  const numberingFile =
    zip.file('word/numbering.xml') || zip.file('/word/numbering.xml');
  const stylesFile =
    zip.file('word/styles.xml') || zip.file('/word/styles.xml');

  clearWordMedia(reviewId);
  const xml = await docFile.async('string');
  const relsXml = relsFile ? await relsFile.async('string') : '';
  const numberingXml = numberingFile ? await numberingFile.async('string') : '';
  const stylesXml = stylesFile ? await stylesFile.async('string') : '';
  return blocksFromDocument(
    xml,
    relsXml,
    zip,
    numberingXml,
    stylesXml,
    reviewId
  );
}

module.exports = {
  WORD_SHEET,
  parseDocx,
  paragraphId: blockId,
  normalizeText,
  assertSafeDocxBuffer,
  getWordMedia,
  clearWordMedia,
};
