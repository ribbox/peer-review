'use strict';

/**
 * Paragraph-anchored .docx parse for Option A peer review.
 * Uses JSZip (already vendored via ExcelJS) + a small OOXML walk — no CDN.
 */

const crypto = require('crypto');
const JSZip = require('jszip');
const { assertSafeZipBuffer } = require('./zip-guard');

/** Sheet name used to store Word paragraph anchors in comments/suggestions/oks. */
const WORD_SHEET = 'Document';

const MAX_UNCOMPRESSED_BYTES = 40 * 1024 * 1024;
const MAX_PARAGRAPHS = 8_000;
const MAX_PARAGRAPH_CHARS = 8_000;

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

function assertSafeDocxBuffer(buffer) {
  try {
    assertSafeZipBuffer(buffer, MAX_UNCOMPRESSED_BYTES);
  } catch (err) {
    if (err && typeof err.message === 'string') {
      err.message = err.message.replace(/\.xlsx/gi, '.docx').replace(/Workbook/g, 'Document');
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

function paragraphId(index, text) {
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
 * Extract paragraphs from word/document.xml body.
 * @returns {{ paragraphs: Array<{ id: string, index: number, text: string, headingLevel: number|null, html: string }> }}
 */
function paragraphsFromDocumentXml(xml) {
  const bodyMatch = /<w:body\b[^>]*>([\s\S]*?)<\/w:body>/i.exec(xml);
  const body = bodyMatch ? bodyMatch[1] : xml;
  // Split on paragraph starts; ignore nested complexity (text boxes etc.).
  const parts = body.split(/<w:p\b[^>]*>/i);
  const paragraphs = [];
  let index = 0;

  for (let i = 1; i < parts.length; i++) {
    const chunk = parts[i];
    const end = chunk.search(/<\/w:p>/i);
    const pXml = end === -1 ? chunk : chunk.slice(0, end);

    const styleMatch =
      /<w:pStyle\b[^>]*\bw:val="([^"]+)"/i.exec(pXml) ||
      /<w:pStyle\b[^>]*\bw:val='([^']+)'/i.exec(pXml);
    const headingLevel = headingLevelFromStyle(styleMatch && styleMatch[1]);

    // Soft line breaks → space; preserve runs order.
    let raw = '';
    const withBreaks = pXml.replace(/<w:br\b[^>]*?\/>/gi, '\n');
    const textRe = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>/gi;
    let tm;
    while ((tm = textRe.exec(withBreaks))) {
      raw += decodeXmlEntities(tm[1]);
    }
    // Empty paragraphs still get a slot so numbering stays stable for the file.
    if (!raw && !/<w:drawing\b/i.test(pXml) && !/<w:tbl\b/i.test(pXml)) {
      // keep empty paras only if they look intentional (have pPr) — skip pure empties
      if (!/<w:pPr\b/i.test(pXml)) continue;
    }

    index += 1;
    if (index > MAX_PARAGRAPHS) {
      const err = new Error(`Too many paragraphs (max ${MAX_PARAGRAPHS})`);
      err.status = 413;
      throw err;
    }
    let text = raw.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    if (text.length > MAX_PARAGRAPH_CHARS) {
      text = text.slice(0, MAX_PARAGRAPH_CHARS);
    }
    const id = paragraphId(index, text || `empty-${index}`);
    const tag =
      headingLevel === 0
        ? 'h1'
        : headingLevel >= 1 && headingLevel <= 6
          ? `h${headingLevel}`
          : 'p';
    const html = text
      ? `<${tag}>${escapeHtml(text).replace(/\n/g, '<br>')}</${tag}>`
      : `<${tag} class="empty-para">\u00a0</${tag}>`;

    paragraphs.push({
      id,
      index,
      text,
      headingLevel,
      html,
    });
  }

  if (!paragraphs.length) {
    const err = new Error('No readable paragraphs found in this .docx');
    err.status = 400;
    throw err;
  }

  return { paragraphs };
}

async function parseDocx(buffer) {
  if (!Buffer.isBuffer(buffer) || buffer.length < 4) {
    const err = new Error('Invalid or empty .docx file');
    err.status = 400;
    throw err;
  }
  assertSafeDocxBuffer(buffer);

  let zip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    const err = new Error('Invalid or corrupted .docx file');
    err.status = 400;
    throw err;
  }

  const docFile =
    zip.file('word/document.xml') ||
    zip.file('/word/document.xml');
  if (!docFile) {
    const err = new Error('Not a valid Word document (missing word/document.xml)');
    err.status = 400;
    throw err;
  }
  const xml = await docFile.async('string');
  return paragraphsFromDocumentXml(xml);
}

module.exports = {
  WORD_SHEET,
  parseDocx,
  paragraphId,
  normalizeText,
  assertSafeDocxBuffer,
};
