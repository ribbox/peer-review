'use strict';

/**
 * Resolve Word list / outline numbering labels from numbering.xml (+ style numPr).
 * Numbers are not stored in w:t; Word applies them from w:numPr at display time.
 */

function attrVal(openTag, name) {
  const re = new RegExp(`\\b(?:w:)?${name}\\s*=\\s*"([^"]*)"`, 'i');
  const m = re.exec(openTag);
  if (m) return m[1];
  const re2 = new RegExp(`\\b(?:w:)?${name}\\s*=\\s*'([^']*)'`, 'i');
  const m2 = re2.exec(openTag);
  return m2 ? m2[1] : null;
}

function sliceElement(xml, localName, fromIndex) {
  const openRe = new RegExp(`<w:${localName}(\\s[^>]*)?>`, 'gi');
  openRe.lastIndex = fromIndex || 0;
  let open = openRe.exec(xml);
  // Skip lookalikes like w:abstractNumId when searching w:abstractNum — require tag boundary.
  while (open) {
    const afterName = open.index + 3 /* <w: */ + localName.length;
    const ch = xml[afterName];
    if (ch === '>' || ch === '/' || /\s/.test(ch || '')) break;
    open = openRe.exec(xml);
  }
  if (!open) return null;
  const start = open.index;
  const firstGt = xml.indexOf('>', start);
  if (firstGt === -1) return null;
  if (xml[firstGt - 1] === '/') {
    return { start, end: firstGt + 1, openTag: xml.slice(start, firstGt + 1), inner: '' };
  }
  const closeTag = `</w:${localName}>`;
  let depth = 1;
  let i = firstGt + 1;
  const openToken = `<w:${localName}`;
  while (i < xml.length && depth > 0) {
    const nextOpen = xml.indexOf(openToken, i);
    const nextClose = xml.indexOf(closeTag, i);
    if (nextClose === -1) return null;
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
        i = gt === -1 ? after : gt + 1;
        continue;
      }
      // Prefix of a longer name (e.g. abstractNum vs abstractNumId) — skip.
      i = after;
      continue;
    }
    depth -= 1;
    i = nextClose + closeTag.length;
    if (depth === 0) {
      return {
        start,
        end: i,
        openTag: xml.slice(start, firstGt + 1),
        inner: xml.slice(firstGt + 1, nextClose),
      };
    }
  }
  return null;
}

function eachElement(xml, localName, fn) {
  let i = 0;
  while (i < xml.length) {
    const el = sliceElement(xml, localName, i);
    if (!el) break;
    fn(el);
    i = el.end;
  }
}

function toRoman(n, lower) {
  const vals = [
    [1000, 'M'],
    [900, 'CM'],
    [500, 'D'],
    [400, 'CD'],
    [100, 'C'],
    [90, 'XC'],
    [50, 'L'],
    [40, 'XL'],
    [10, 'X'],
    [9, 'IX'],
    [5, 'V'],
    [4, 'IV'],
    [1, 'I'],
  ];
  let num = Math.max(1, Math.floor(n));
  let out = '';
  for (const [v, s] of vals) {
    while (num >= v) {
      out += s;
      num -= v;
    }
  }
  return lower ? out.toLowerCase() : out;
}

function toLetters(n, lower) {
  let num = Math.max(1, Math.floor(n));
  let out = '';
  while (num > 0) {
    num -= 1;
    out = String.fromCharCode(65 + (num % 26)) + out;
    num = Math.floor(num / 26);
  }
  return lower ? out.toLowerCase() : out;
}

function formatOrdinal(n, fmt, isLgl) {
  const useFmt = isLgl ? 'decimal' : String(fmt || 'decimal').toLowerCase();
  switch (useFmt) {
    case 'upperroman':
      return toRoman(n, false);
    case 'lowerroman':
      return toRoman(n, true);
    case 'upperletter':
      return toLetters(n, false);
    case 'lowerletter':
      return toLetters(n, true);
    case 'bullet':
    case 'none':
      return '';
    case 'decimal':
    case 'decimalzero':
    default:
      if (useFmt === 'decimalzero') return String(n).padStart(2, '0');
      return String(n);
  }
}

function parseLevel(lvlEl) {
  const ilvl = Number(attrVal(lvlEl.openTag, 'ilvl') || '0');
  const startMatch =
    /<w:start\b[^>]*\bw:val="(\d+)"/i.exec(lvlEl.inner) ||
    /<w:start\b[^>]*\bw:val='(\d+)'/i.exec(lvlEl.inner);
  const fmtMatch =
    /<w:numFmt\b[^>]*\bw:val="([^"]+)"/i.exec(lvlEl.inner) ||
    /<w:numFmt\b[^>]*\bw:val='([^']+)'/i.exec(lvlEl.inner);
  const textMatch =
    /<w:lvlText\b[^>]*\bw:val="([^"]*)"/i.exec(lvlEl.inner) ||
    /<w:lvlText\b[^>]*\bw:val='([^']*)'/i.exec(lvlEl.inner);
  const suffMatch =
    /<w:suff\b[^>]*\bw:val="([^"]+)"/i.exec(lvlEl.inner) ||
    /<w:suff\b[^>]*\bw:val='([^']+)'/i.exec(lvlEl.inner);
  const restartMatch =
    /<w:lvlRestart\b[^>]*\bw:val="(\d+)"/i.exec(lvlEl.inner) ||
    /<w:lvlRestart\b[^>]*\bw:val='(\d+)'/i.exec(lvlEl.inner);
  const isLgl = /<w:isLgl\b/i.test(lvlEl.inner);
  return {
    ilvl,
    start: startMatch ? Number(startMatch[1]) : 1,
    numFmt: fmtMatch ? fmtMatch[1] : 'decimal',
    lvlText: textMatch ? textMatch[1] : `%${ilvl + 1}.`,
    suff: suffMatch ? suffMatch[1] : 'tab',
    lvlRestart: restartMatch ? Number(restartMatch[1]) : null,
    isLgl,
  };
}

/**
 * @returns {{ abstractNums: Map<string, object>, nums: Map<string, object> }}
 */
function parseNumberingXml(xml) {
  const abstractNums = new Map();
  const nums = new Map();
  if (!xml) return { abstractNums, nums };

  eachElement(xml, 'abstractNum', (abs) => {
    const id = attrVal(abs.openTag, 'abstractNumId');
    if (id == null) return;
    const levels = new Map();
    eachElement(abs.inner, 'lvl', (lvl) => {
      const level = parseLevel(lvl);
      levels.set(level.ilvl, level);
    });
    abstractNums.set(String(id), { abstractNumId: String(id), levels });
  });

  eachElement(xml, 'num', (numEl) => {
    const numId = attrVal(numEl.openTag, 'numId');
    if (numId == null) return;
    const absMatch =
      /<w:abstractNumId\b[^>]*\bw:val="([^"]+)"/i.exec(numEl.inner) ||
      /<w:abstractNumId\b[^>]*\bw:val='([^']+)'/i.exec(numEl.inner);
    if (!absMatch) return;
    const overrides = new Map();
    eachElement(numEl.inner, 'lvlOverride', (ov) => {
      const ilvl = Number(attrVal(ov.openTag, 'ilvl') || '0');
      const startOv =
        /<w:startOverride\b[^>]*\bw:val="(\d+)"/i.exec(ov.inner) ||
        /<w:startOverride\b[^>]*\bw:val='(\d+)'/i.exec(ov.inner);
      let level = null;
      const nested = sliceElement(ov.inner, 'lvl', 0);
      if (nested) level = parseLevel(nested);
      overrides.set(ilvl, {
        startOverride: startOv ? Number(startOv[1]) : null,
        level,
      });
    });
    nums.set(String(numId), {
      numId: String(numId),
      abstractNumId: String(absMatch[1]),
      overrides,
    });
  });

  return { abstractNums, nums };
}

/**
 * Map styleId → { numId, ilvl } from styles.xml (including basedOn walk at resolve time).
 */
function parseStyleNumbering(stylesXml) {
  /** @type {Map<string, { numId: string|null, ilvl: number|null, basedOn: string|null }>} */
  const styles = new Map();
  if (!stylesXml) return styles;

  eachElement(stylesXml, 'style', (st) => {
    const type = attrVal(st.openTag, 'type') || 'paragraph';
    if (type !== 'paragraph') return;
    const styleId = attrVal(st.openTag, 'styleId');
    if (!styleId) return;
    const basedOnMatch =
      /<w:basedOn\b[^>]*\bw:val="([^"]+)"/i.exec(st.inner) ||
      /<w:basedOn\b[^>]*\bw:val='([^']+)'/i.exec(st.inner);
    const basedOn = basedOnMatch ? basedOnMatch[1] : null;
    const numPr = sliceElement(st.inner, 'numPr', 0);
    let numId = null;
    let ilvl = null;
    if (numPr) {
      const idM =
        /<w:numId\b[^>]*\bw:val="([^"]+)"/i.exec(numPr.inner) ||
        /<w:numId\b[^>]*\bw:val='([^']+)'/i.exec(numPr.inner);
      const ilM =
        /<w:ilvl\b[^>]*\bw:val="(\d+)"/i.exec(numPr.inner) ||
        /<w:ilvl\b[^>]*\bw:val='(\d+)'/i.exec(numPr.inner);
      if (idM) numId = idM[1];
      if (ilM) ilvl = Number(ilM[1]);
    }
    styles.set(styleId, { numId, ilvl, basedOn });
  });
  return styles;
}

function numPrFromParagraph(pXml) {
  const pPr = sliceElement(pXml, 'pPr', 0);
  if (!pPr) return { numId: null, ilvl: null, styleId: null };
  const styleMatch =
    /<w:pStyle\b[^>]*\bw:val="([^"]+)"/i.exec(pPr.inner) ||
    /<w:pStyle\b[^>]*\bw:val='([^']+)'/i.exec(pPr.inner);
  const styleId = styleMatch ? styleMatch[1] : null;
  const numPr = sliceElement(pPr.inner, 'numPr', 0);
  if (!numPr) return { numId: null, ilvl: null, styleId };
  const idM =
    /<w:numId\b[^>]*\bw:val="([^"]+)"/i.exec(numPr.inner) ||
    /<w:numId\b[^>]*\bw:val='([^']+)'/i.exec(numPr.inner);
  const ilM =
    /<w:ilvl\b[^>]*\bw:val="(\d+)"/i.exec(numPr.inner) ||
    /<w:ilvl\b[^>]*\bw:val='(\d+)'/i.exec(numPr.inner);
  return {
    numId: idM ? idM[1] : null,
    ilvl: ilM ? Number(ilM[1]) : 0,
    styleId,
  };
}

function resolveStyleNumPr(styleId, styleMap) {
  let id = styleId;
  const seen = new Set();
  let numId = null;
  let ilvl = null;
  while (id && !seen.has(id)) {
    seen.add(id);
    const st = styleMap.get(id);
    if (!st) break;
    if (st.numId != null && numId == null) numId = st.numId;
    if (st.ilvl != null && ilvl == null) ilvl = st.ilvl;
    if (numId != null && ilvl != null) break;
    id = st.basedOn;
  }
  return { numId, ilvl: ilvl == null ? 0 : ilvl };
}

function suffixChars(suff) {
  const s = String(suff || 'tab').toLowerCase();
  if (s === 'nothing' || s === 'none') return '';
  if (s === 'space') return ' ';
  return '\t';
}

function createNumberingResolver(numberingXml, stylesXml) {
  const { abstractNums, nums } = parseNumberingXml(numberingXml);
  const styleMap = parseStyleNumbering(stylesXml);
  /** @type {Map<string, number[]>} */
  const counters = new Map();
  /** @type {Map<string, Map<number, number>>} */
  const starts = new Map();

  function levelDef(numId, ilvl) {
    const num = nums.get(String(numId));
    if (!num) return null;
    const abs = abstractNums.get(num.abstractNumId);
    if (!abs) return null;
    const ov = num.overrides.get(ilvl);
    if (ov && ov.level) return { ...ov.level, start: ov.startOverride ?? ov.level.start };
    const base = abs.levels.get(ilvl);
    if (!base) return null;
    if (ov && ov.startOverride != null) return { ...base, start: ov.startOverride };
    return base;
  }

  function ensureCounters(numId) {
    const key = String(numId);
    if (!counters.has(key)) counters.set(key, []);
    if (!starts.has(key)) starts.set(key, new Map());
    return counters.get(key);
  }

  function startFor(numId, ilvl) {
    const key = String(numId);
    const cached = starts.get(key);
    if (cached && cached.has(ilvl)) return cached.get(ilvl);
    const def = levelDef(numId, ilvl);
    const start = def && Number.isFinite(def.start) ? def.start : 1;
    if (!starts.has(key)) starts.set(key, new Map());
    starts.get(key).set(ilvl, start);
    return start;
  }

  function nextLabel(pXml) {
    let { numId, ilvl, styleId } = numPrFromParagraph(pXml);
    if ((numId == null || numId === '0') && styleId) {
      const fromStyle = resolveStyleNumPr(styleId, styleMap);
      if (fromStyle.numId != null && fromStyle.numId !== '0') {
        numId = fromStyle.numId;
        if (ilvl == null) ilvl = fromStyle.ilvl;
      }
    }
    if (numId == null || numId === '0') return null;
    if (ilvl == null) ilvl = 0;

    const def = levelDef(numId, ilvl);
    if (!def) return null;

    const ctr = ensureCounters(numId);
    while (ctr.length <= ilvl) ctr.push(startFor(numId, ctr.length) - 1);

    // Restart deeper levels; respect lvlRestart when present on deeper defs.
    for (let L = ilvl + 1; L < ctr.length; L += 1) {
      const deeper = levelDef(numId, L);
      if (deeper && deeper.lvlRestart != null && deeper.lvlRestart > ilvl) {
        continue;
      }
      ctr[L] = startFor(numId, L) - 1;
    }

    ctr[ilvl] += 1;

    const fmt = String(def.numFmt || 'decimal').toLowerCase();
    if (fmt === 'bullet') {
      const bullet = (def.lvlText && def.lvlText.replace(/%\d+/g, '').trim()) || '•';
      return `${bullet}${suffixChars(def.suff)}`;
    }
    if (fmt === 'none') return null;

    let template = def.lvlText || `%${ilvl + 1}.`;
    const isLgl = !!def.isLgl;
    for (let L = 0; L <= ilvl; L += 1) {
      const Ldef = levelDef(numId, L) || { numFmt: 'decimal', isLgl: false };
      const n = ctr[L] > 0 ? ctr[L] : startFor(numId, L);
      const token = formatOrdinal(n, isLgl ? 'decimal' : Ldef.numFmt, false);
      template = template.replace(new RegExp(`%${L + 1}`, 'g'), token);
    }
    template = template.replace(/%\d+/g, '');
    return `${template}${suffixChars(def.suff)}`;
  }

  return { nextLabel };
}

module.exports = {
  createNumberingResolver,
  parseNumberingXml,
  parseStyleNumbering,
  formatOrdinal,
};
