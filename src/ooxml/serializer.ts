import { findChild, getAttr } from './parser';
import {
  A_NS,
  CSS_TO_WORD_HIGHLIGHT,
  DocxPackage,
  EMUS_PER_PX,
  PIC_NS,
  ParagraphModel,
  R_NS,
  W_NS,
  WORD_HIGHLIGHT_MAP,
  WP_NS,
  XML_NS,
} from './types';

function rgbToHex(color: string | undefined | null): string | undefined {
  if (!color) return undefined;
  const c = color.trim();
  if (!c || c === 'transparent' || c === 'inherit' || c === 'initial') return undefined;
  if (c.startsWith('#')) {
    const hex = c.slice(1).toUpperCase();
    if (hex.length === 3) {
      return hex
        .split('')
        .map((x) => x + x)
        .join('');
    }
    if (hex.length === 6) return hex;
    return undefined;
  }
  const m = c.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (!m) return undefined;
  const r = Math.min(255, parseInt(m[1], 10)).toString(16).padStart(2, '0');
  const g = Math.min(255, parseInt(m[2], 10)).toString(16).padStart(2, '0');
  const b = Math.min(255, parseInt(m[3], 10)).toString(16).padStart(2, '0');
  return `${r}${g}${b}`.toUpperCase();
}

function cssHighlightToWordName(bg: string | undefined | null, dataHl?: string | null): string | undefined {
  if (dataHl && dataHl !== 'none') {
    return CSS_TO_WORD_HIGHLIGHT[dataHl] || dataHl;
  }
  const hex = rgbToHex(bg);
  if (!hex) return undefined;
  const target = `#${hex.toLowerCase()}`;
  for (const [name, val] of Object.entries(WORD_HIGHLIGHT_MAP)) {
    if (val.toLowerCase() === target) return name;
  }
  return 'yellow';
}

interface InlineState {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  colorHex?: string;
  highlightName?: string;
  fontSizeHalfPt?: number;
  fontFamily?: string;
  vertAlign?: 'superscript' | 'subscript';
  linkRid?: string;
}

function createW(doc: Document, tag: string): Element {
  return doc.createElementNS(W_NS, `w:${tag}`);
}

const RPR_ORDER = [
  'rStyle',
  'rFonts',
  'b',
  'bCs',
  'i',
  'iCs',
  'caps',
  'smallCaps',
  'strike',
  'dstrike',
  'outline',
  'shadow',
  'emboss',
  'imprint',
  'noProof',
  'snapToGrid',
  'vanish',
  'webHidden',
  'color',
  'spacing',
  'w',
  'kern',
  'position',
  'sz',
  'szCs',
  'highlight',
  'u',
  'effect',
  'bdr',
  'shd',
  'fitText',
  'vertAlign',
  'rtl',
  'cs',
  'em',
  'lang',
  'eastAsianLayout',
  'specVanish',
  'oMath',
];

const PPR_ORDER = [
  'pStyle',
  'keepNext',
  'keepLines',
  'pageBreakBefore',
  'framePr',
  'widowControl',
  'numPr',
  'suppressLineNumbers',
  'pBdr',
  'shd',
  'tabs',
  'suppressAutoHyphens',
  'kinsoku',
  'wordWrap',
  'overflowPunct',
  'topLinePunct',
  'autoSpaceDE',
  'autoSpaceDN',
  'bidi',
  'adjustRightInd',
  'snapToGrid',
  'spacing',
  'ind',
  'contextualSpacing',
  'mirrorIndents',
  'suppressOverlap',
  'jc',
  'textDirection',
  'textAlignment',
  'textboxTightWrap',
  'outlineLvl',
  'divId',
  'cnfStyle',
  'rPr',
  'sectPr',
  'pPrChange',
];

function upsertOrderedChild(parent: Element, xmlDoc: Document, tag: string, order: string[]): Element {
  let existing = findChild(parent, tag);
  if (existing) return existing;
  existing = createW(xmlDoc, tag);
  const targetIdx = order.indexOf(tag);
  if (targetIdx === -1) {
    parent.appendChild(existing);
    return existing;
  }
  for (const ch of Array.from(parent.children)) {
    const chIdx = order.indexOf(ch.localName);
    if (chIdx !== -1 && chIdx > targetIdx) {
      parent.insertBefore(existing, ch);
      return existing;
    }
  }
  parent.appendChild(existing);
  return existing;
}

function parsePrimaryFontName(fontFamilyCss: string): string | undefined {
  if (!fontFamilyCss) return undefined;
  const first = fontFamilyCss.split(',')[0]?.trim().replace(/^['"]|['"]$/g, '');
  if (!first || first === 'inherit' || first === 'sans-serif' || first === 'serif' || first === 'monospace') {
    return undefined;
  }
  return first;
}

function buildRunFromState(
  xmlDoc: Document,
  text: string,
  state: InlineState,
  templateRPr: Element | null,
): Element {
  const r = createW(xmlDoc, 'r');
  const rPr = templateRPr ? (templateRPr.cloneNode(true) as Element) : createW(xmlDoc, 'rPr');

  if (state.fontFamily) {
    const rf = upsertOrderedChild(rPr, xmlDoc, 'rFonts', RPR_ORDER);
    rf.setAttributeNS(W_NS, 'w:ascii', state.fontFamily);
    rf.setAttributeNS(W_NS, 'w:hAnsi', state.fontFamily);
    rf.setAttributeNS(W_NS, 'w:cs', state.fontFamily);
    rf.setAttributeNS(W_NS, 'w:eastAsia', state.fontFamily);
  }

  const setOrRemoveOnOff = (tag: string, val: boolean | undefined) => {
    const existing = findChild(rPr, tag);
    if (val === undefined) return;
    if (existing) {
      if (val) {
        existing.removeAttributeNS(W_NS, 'val');
        existing.removeAttribute('w:val');
      } else {
        existing.setAttributeNS(W_NS, 'w:val', '0');
      }
    } else if (val) {
      upsertOrderedChild(rPr, xmlDoc, tag, RPR_ORDER);
    } else {
      const el = upsertOrderedChild(rPr, xmlDoc, tag, RPR_ORDER);
      el.setAttributeNS(W_NS, 'w:val', '0');
    }
  };

  setOrRemoveOnOff('b', state.bold);
  setOrRemoveOnOff('i', state.italic);
  setOrRemoveOnOff('strike', state.strike);

  if (state.underline !== undefined) {
    const existingU = findChild(rPr, 'u');
    if (state.underline) {
      const uEl = existingU || upsertOrderedChild(rPr, xmlDoc, 'u', RPR_ORDER);
      uEl.setAttributeNS(W_NS, 'w:val', 'single');
    } else if (existingU) {
      existingU.setAttributeNS(W_NS, 'w:val', 'none');
    }
  }

  if (state.colorHex) {
    const colorEl = upsertOrderedChild(rPr, xmlDoc, 'color', RPR_ORDER);
    colorEl.setAttributeNS(W_NS, 'w:val', state.colorHex);
  }

  if (state.fontSizeHalfPt) {
    const szEl = upsertOrderedChild(rPr, xmlDoc, 'sz', RPR_ORDER);
    szEl.setAttributeNS(W_NS, 'w:val', String(state.fontSizeHalfPt));
    const szCsEl = upsertOrderedChild(rPr, xmlDoc, 'szCs', RPR_ORDER);
    szCsEl.setAttributeNS(W_NS, 'w:val', String(state.fontSizeHalfPt));
  }

  if (state.highlightName) {
    const hlEl = upsertOrderedChild(rPr, xmlDoc, 'highlight', RPR_ORDER);
    hlEl.setAttributeNS(W_NS, 'w:val', state.highlightName);
  } else {
    const hlEl = findChild(rPr, 'highlight');
    if (hlEl && state.highlightName === '') {
      hlEl.parentNode?.removeChild(hlEl);
    }
  }

  if (state.vertAlign) {
    const vaEl = upsertOrderedChild(rPr, xmlDoc, 'vertAlign', RPR_ORDER);
    vaEl.setAttributeNS(W_NS, 'w:val', state.vertAlign);
  }

  if (rPr.children.length > 0) {
    r.appendChild(rPr);
  }

  const t = createW(xmlDoc, 't');
  t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
  t.textContent = text;
  r.appendChild(t);
  return r;
}

function parseInlineCssSizeToHalfPt(fs: string): number | undefined {
  if (!fs) return undefined;
  const ptMatch = fs.match(/^([\d.]+)pt$/i);
  if (ptMatch) return Math.round(parseFloat(ptMatch[1]) * 2);
  const pxMatch = fs.match(/^([\d.]+)px$/i);
  if (pxMatch) return Math.round((parseFloat(pxMatch[1]) * 72) / 96 * 2);
  return undefined;
}

export function patchParagraphElement(doc: DocxPackage, pId: string, editedEl: HTMLElement): void {
  const pEl = doc.paragraphNodes.get(pId);
  if (!pEl) return;

  const xmlDoc = doc.documentXml;

  // Capture a clean template <w:rPr> from the first non-drawing <w:r> in this paragraph
  let templateRPr: Element | null = null;
  for (let i = 0; i < pEl.children.length; i++) {
    const ch = pEl.children[i];
    if (ch.localName === 'r' && !findChild(ch, 'drawing')) {
      const rPr = findChild(ch, 'rPr');
      if (rPr) {
        templateRPr = rPr.cloneNode(true) as Element;
        // Strip transient formatting overrides from template so base font/size/color remain
        for (const tag of ['b', 'i', 'u', 'strike', 'highlight', 'vertAlign']) {
          const t = findChild(templateRPr, tag);
          if (t) templateRPr.removeChild(t);
        }
        break;
      }
    }
  }

  const emittedNodes: Element[] = [];
  const appendRunOrHyperlink = (node: Element, linkRid?: string) => {
    if (linkRid) {
      const last = emittedNodes[emittedNodes.length - 1];
      if (last && last.localName === 'hyperlink' && getAttr(last, 'id') === linkRid) {
        last.appendChild(node);
        return;
      }
      const hl = createW(xmlDoc, 'hyperlink');
      hl.setAttributeNS(R_NS, 'r:id', linkRid);
      hl.appendChild(node);
      emittedNodes.push(hl);
    } else {
      emittedNodes.push(node);
    }
  };

  const walk = (node: Node, state: InlineState) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const txt = node.textContent || '';
      if (!txt) return;
      appendRunOrHyperlink(buildRunFromState(xmlDoc, txt, state, templateRPr), state.linkRid);
      return;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();

    // Ignore non-editable list markers
    if (el.classList.contains('docx-list-marker')) return;

    // Preserve original <w:drawing> run intact
    const drawingId = el.getAttribute('data-drawing-id');
    if (drawingId && doc.drawingRegistry.has(drawingId)) {
      const origRun = doc.drawingRegistry.get(drawingId)!.cloneNode(true) as Element;
      appendRunOrHyperlink(origRun, state.linkRid);
      return;
    }

    if (el.classList.contains('docx-tab')) {
      const r = createW(xmlDoc, 'r');
      r.appendChild(createW(xmlDoc, 'tab'));
      appendRunOrHyperlink(r, state.linkRid);
      return;
    }

    if (tag === 'br') {
      const r = createW(xmlDoc, 'r');
      r.appendChild(createW(xmlDoc, 'br'));
      appendRunOrHyperlink(r, state.linkRid);
      return;
    }

    // Search highlight wrapper is purely transient — unwrap transparently
    if (el.getAttribute('data-search-hl') === '1') {
      for (const ch of Array.from(el.childNodes)) walk(ch, state);
      return;
    }

    const next: InlineState = { ...state };
    if (tag === 'b' || tag === 'strong') next.bold = true;
    if (tag === 'i' || tag === 'em') next.italic = true;
    if (tag === 'u') next.underline = true;
    if (tag === 's' || tag === 'strike' || tag === 'del') next.strike = true;
    if (tag === 'sup') next.vertAlign = 'superscript';
    if (tag === 'sub') next.vertAlign = 'subscript';

    if (tag === 'a') {
      const rid = el.getAttribute('data-link-rid');
      if (rid) next.linkRid = rid;
    }

    if (tag === 'font') {
      const c = rgbToHex(el.getAttribute('color'));
      if (c) next.colorHex = c;
    }

    const st = el.style;
    if (st) {
      if (st.fontWeight) {
        const fw = st.fontWeight.toLowerCase();
        next.bold = fw === 'bold' || parseInt(fw, 10) >= 600;
      }
      if (st.fontStyle) {
        next.italic = st.fontStyle === 'italic';
      }
      if (st.textDecorationLine || st.textDecoration) {
        const td = (st.textDecorationLine || st.textDecoration).toLowerCase();
        if (td.includes('underline')) next.underline = true;
        if (td.includes('line-through')) next.strike = true;
        if (td === 'none') {
          next.underline = false;
          next.strike = false;
        }
      }
      if (st.color) {
        const hex = rgbToHex(st.color);
        if (hex) next.colorHex = hex;
      }
      if (st.fontSize) {
        const halfPt = parseInlineCssSizeToHalfPt(st.fontSize);
        if (halfPt) next.fontSizeHalfPt = halfPt;
      }
      if (st.fontFamily) {
        const fn = parsePrimaryFontName(st.fontFamily);
        if (fn) next.fontFamily = fn;
      }
    }

    const dataHl = el.getAttribute('data-hl');
    if (tag === 'mark' || dataHl) {
      const hlName = cssHighlightToWordName(st?.backgroundColor, dataHl);
      if (hlName) next.highlightName = hlName;
    }

    for (const ch of Array.from(el.childNodes)) {
      walk(ch, next);
    }
  };

  for (const ch of Array.from(editedEl.childNodes)) {
    walk(ch, {});
  }

  // Replace all children except <w:pPr>
  const pPr = findChild(pEl, 'pPr');
  for (const ch of Array.from(pEl.childNodes)) {
    if (ch !== pPr) pEl.removeChild(ch);
  }
  for (const n of emittedNodes) {
    pEl.appendChild(n);
  }

  // Keep in-memory model synchronized (strip transient search spans if any)
  const clone = editedEl.cloneNode(true) as HTMLElement;
  clone.querySelectorAll('.docx-list-marker').forEach((m) => m.remove());
  clone.querySelectorAll('mark[data-search-hl]').forEach((m) => {
    const parent = m.parentNode;
    if (!parent) return;
    while (m.firstChild) parent.insertBefore(m.firstChild, m);
    parent.removeChild(m);
  });

  const model = doc.paragraphModels.get(pId);
  if (model) {
    model.html = clone.innerHTML;
    model.plainText = (clone.textContent || '').trim();
  }
}

export function toggleCheckboxHtml(html: string, checkboxIdx: number): { html: string; plainText: string } {
  let count = 0;
  const div = document.createElement('div');
  div.innerHTML = html;
  const cbs = div.querySelectorAll('.docx-cb');
  cbs.forEach((cb) => {
    if (count === checkboxIdx) {
      const cur = cb.textContent === '☑';
      const next = cur ? '☐' : '☑';
      cb.textContent = next;
      cb.setAttribute('aria-checked', String(!cur));
    }
    count++;
  });
  return {
    html: div.innerHTML,
    plainText: (div.textContent || '').trim(),
  };
}

export function insertStudyNoteAfter(doc: DocxPackage, afterPId: string, noteText: string): string | null {
  const anchorP = doc.paragraphNodes.get(afterPId);
  if (!anchorP || !anchorP.parentElement) return null;

  const xmlDoc = doc.documentXml;
  const newP = createW(xmlDoc, 'p');

  const pPr = createW(xmlDoc, 'pPr');
  const spacing = createW(xmlDoc, 'spacing');
  spacing.setAttributeNS(W_NS, 'w:before', '80');
  spacing.setAttributeNS(W_NS, 'w:after', '100');
  spacing.setAttributeNS(W_NS, 'w:line', '276');
  spacing.setAttributeNS(W_NS, 'w:lineRule', 'auto');
  pPr.appendChild(spacing);

  const ind = createW(xmlDoc, 'ind');
  ind.setAttributeNS(W_NS, 'w:left', '140');
  ind.setAttributeNS(W_NS, 'w:right', '140');
  pPr.appendChild(ind);

  const pBdr = createW(xmlDoc, 'pBdr');
  const leftB = createW(xmlDoc, 'left');
  leftB.setAttributeNS(W_NS, 'w:val', 'single');
  leftB.setAttributeNS(W_NS, 'w:sz', '18');
  leftB.setAttributeNS(W_NS, 'w:space', '8');
  leftB.setAttributeNS(W_NS, 'w:color', 'D97706');
  pBdr.appendChild(leftB);
  pPr.appendChild(pBdr);

  const shd = createW(xmlDoc, 'shd');
  shd.setAttributeNS(W_NS, 'w:val', 'clear');
  shd.setAttributeNS(W_NS, 'w:color', 'auto');
  shd.setAttributeNS(W_NS, 'w:fill', 'FFFBEB');
  pPr.appendChild(shd);

  newP.appendChild(pPr);

  const makeNoteRun = (txt: string, colorHex: string, bold: boolean) => {
    const r = createW(xmlDoc, 'r');
    const rPr = createW(xmlDoc, 'rPr');
    const fonts = createW(xmlDoc, 'rFonts');
    fonts.setAttributeNS(W_NS, 'w:ascii', 'Calibri');
    fonts.setAttributeNS(W_NS, 'w:hAnsi', 'Calibri');
    fonts.setAttributeNS(W_NS, 'w:cs', 'Kohinoor Bangla');
    fonts.setAttributeNS(W_NS, 'w:eastAsia', 'Kohinoor Bangla');
    rPr.appendChild(fonts);
    if (bold) rPr.appendChild(createW(xmlDoc, 'b'));
    const c = createW(xmlDoc, 'color');
    c.setAttributeNS(W_NS, 'w:val', colorHex);
    rPr.appendChild(c);
    const sz = createW(xmlDoc, 'sz');
    sz.setAttributeNS(W_NS, 'w:val', '21');
    rPr.appendChild(sz);
    r.appendChild(rPr);
    const t = createW(xmlDoc, 't');
    t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    t.textContent = txt;
    r.appendChild(t);
    return r;
  };

  newP.appendChild(makeNoteRun('📝 নোট: ', '92400E', true));
  newP.appendChild(makeNoteRun(noteText, '1E293B', false));

  anchorP.parentElement.insertBefore(newP, anchorP.nextSibling);

  const newPId = `p-${doc.nextNodeCounter++}`;
  doc.paragraphNodes.set(newPId, newP);

  const esc = noteText.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const model: ParagraphModel = {
    kind: 'paragraph',
    pId: newPId,
    plainText: `📝 নোট: ${noteText}`,
    html: `<span style="color:#92400E;font-weight:700;font-size:10.5pt">📝 নোট: </span><span style="color:#1E293B;font-size:10.5pt">${esc}</span>`,
    cssStyle: {
      marginTop: '5.3px',
      marginBottom: '6.7px',
      lineHeight: '1.150',
      paddingLeft: '9.3px',
      paddingRight: '9.3px',
      paddingTop: '5px',
      paddingBottom: '5px',
      backgroundColor: '#FFFBEB',
      borderLeft: '3px solid #D97706',
      fontFamily: "'Calibri', 'Inter', 'Kohinoor Bangla', 'Hind Siliguri', 'Noto Sans Bengali', sans-serif",
      fontSize: '10.5pt',
      color: '#1E293B',
    },
    keepNext: false,
    keepLines: false,
    pageBreakBefore: false,
    hasPageBreakAfter: false,
    isListItem: false,
  };
  doc.paragraphModels.set(newPId, model);

  // Insert into bodyBlocks if anchor is top-level, else walk table cells
  const idx = doc.bodyBlocks.findIndex((b) => b.kind === 'paragraph' && b.pId === afterPId);
  if (idx !== -1) {
    doc.bodyBlocks.splice(idx + 1, 0, model);
  } else {
    for (const blk of doc.bodyBlocks) {
      if (blk.kind === 'table') {
        for (const row of blk.rows) {
          for (const cell of row.cells) {
            const cIdx = cell.blocks.findIndex((cb) => cb.kind === 'paragraph' && cb.pId === afterPId);
            if (cIdx !== -1) {
              cell.blocks.splice(cIdx + 1, 0, model);
            }
          }
        }
      }
    }
  }
  return newPId;
}

const SECT_AFTER_PGNUM = new Set([
  'cols',
  'formProt',
  'vAlign',
  'noEndnote',
  'titlePg',
  'textDirection',
  'bidi',
  'rtlGutter',
  'docGrid',
  'printerSettings',
  'sectPrChange',
]);

function updateCachedPageField(hfDoc: Document | undefined, pageVal: number, totalVal?: number): void {
  if (!hfDoc) return;
  const paragraphs = Array.from(hfDoc.documentElement.children).filter((c) => c.localName === 'p');
  for (const p of paragraphs) {
    let inField = false;
    let afterSep = false;
    let instr = '';
    for (const ch of Array.from(p.children)) {
      if (ch.localName === 'fldSimple') {
        const fi = (getAttr(ch, 'instr') || '').trim().toUpperCase();
        const r = findChild(ch, 'r');
        const t = findChild(r, 't');
        if (t && fi.startsWith('PAGE')) t.textContent = String(pageVal);
        if (t && totalVal !== undefined && (fi.startsWith('NUMPAGES') || fi.startsWith('SECTIONPAGES'))) {
          t.textContent = String(totalVal);
        }
        continue;
      }
      if (ch.localName !== 'r') continue;
      const fc = findChild(ch, 'fldChar');
      if (fc) {
        const ft = getAttr(fc, 'fldCharType');
        if (ft === 'begin') {
          inField = true;
          afterSep = false;
          instr = '';
        } else if (ft === 'separate') {
          afterSep = true;
        } else if (ft === 'end') {
          inField = false;
          afterSep = false;
          instr = '';
        }
        continue;
      }
      const it = findChild(ch, 'instrText');
      if (it && inField && !afterSep) {
        instr += it.textContent || '';
        continue;
      }
      if (inField && afterSep) {
        const t = findChild(ch, 't');
        if (t) {
          const up = instr.trim().toUpperCase();
          if (up.startsWith('PAGE')) t.textContent = String(pageVal);
          else if (totalVal !== undefined && (up.startsWith('NUMPAGES') || up.startsWith('SECTIONPAGES'))) {
            t.textContent = String(totalVal);
          }
        }
      }
    }
  }
}

export function setStartPageNumber(doc: DocxPackage, startPage: number, bookTotalPages?: number): void {
  const safeStart = Math.max(0, Math.floor(startPage));
  const bodyEl = findChild(doc.documentXml.documentElement, 'body');
  const sectPr = findChild(bodyEl, 'sectPr');
  if (sectPr) {
    let pgNumType = findChild(sectPr, 'pgNumType');
    if (!pgNumType) {
      pgNumType = createW(doc.documentXml, 'pgNumType');
      let insertBeforeNode: Element | null = null;
      for (const ch of Array.from(sectPr.children)) {
        if (SECT_AFTER_PGNUM.has(ch.localName)) {
          insertBeforeNode = ch;
          break;
        }
      }
      if (insertBeforeNode) sectPr.insertBefore(pgNumType, insertBeforeNode);
      else sectPr.appendChild(pgNumType);
    }
    pgNumType.setAttributeNS(W_NS, 'w:fmt', 'decimal');
    pgNumType.setAttributeNS(W_NS, 'w:start', String(safeStart));
  }

  // Keep cached header/footer field text aligned too
  if (doc.section.footerFirstTarget) {
    updateCachedPageField(doc.headerFooterDocs.get(doc.section.footerFirstTarget), safeStart, bookTotalPages);
  }
  if (doc.section.footerDefaultTarget) {
    const defNum = doc.section.titlePg ? safeStart + 1 : safeStart;
    updateCachedPageField(doc.headerFooterDocs.get(doc.section.footerDefaultTarget), defNum, bookTotalPages);
  }
  if (doc.section.headerFirstTarget) {
    updateCachedPageField(doc.headerFooterDocs.get(doc.section.headerFirstTarget), safeStart, bookTotalPages);
  }
  if (doc.section.headerDefaultTarget) {
    const defNum = doc.section.titlePg ? safeStart + 1 : safeStart;
    updateCachedPageField(doc.headerFooterDocs.get(doc.section.headerDefaultTarget), defNum, bookTotalPages);
  }

  // Ensure word/settings.xml marks updateFields=true
  if (doc.settingsXml) {
    const root = doc.settingsXml.documentElement;
    let uf = findChild(root, 'updateFields');
    if (!uf) {
      uf = createW(doc.settingsXml, 'updateFields');
      const beforeTags = new Set([
        'compat',
        'rsids',
        'mathPr',
        'themeFontLang',
        'clrSchemeMapping',
        'doNotAutoCompressPictures',
        'shapeDefaults',
        'decimalSymbol',
      ]);
      const anchor = Array.from(root.children).find((c) => beforeTags.has(c.localName)) || null;
      if (anchor) root.insertBefore(uf, anchor);
      else root.appendChild(uf);
    }
    uf.setAttributeNS(W_NS, 'w:val', 'true');
  }

  doc.section.startPage = safeStart;
}

function serializeXmlDoc(xmlDoc: Document): string {
  const raw = new XMLSerializer().serializeToString(xmlDoc);
  if (raw.startsWith('<?xml')) return raw;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${raw}`;
}

export type TextStyleKind = 'Normal' | 'Title' | 'Heading1' | 'Heading2' | 'Heading3';

const STYLE_PRESETS: Record<
  TextStyleKind,
  { fontSizePt: number; bold: boolean; color: string; outlineLvl?: number }
> = {
  Normal: { fontSizePt: 11, bold: false, color: '#1e293b' },
  Title: { fontSizePt: 20, bold: true, color: '#1b365d', outlineLvl: 0 },
  Heading1: { fontSizePt: 16, bold: true, color: '#1b365d', outlineLvl: 0 },
  Heading2: { fontSizePt: 13.5, bold: true, color: '#1e3a8a', outlineLvl: 1 },
  Heading3: { fontSizePt: 12, bold: true, color: '#0f766e', outlineLvl: 2 },
};

function ensurePPr(pEl: Element, xmlDoc: Document): Element {
  let pPr = findChild(pEl, 'pPr');
  if (!pPr) {
    pPr = createW(xmlDoc, 'pPr');
    pEl.insertBefore(pPr, pEl.firstChild);
  }
  return pPr;
}

export function applyParagraphStyle(doc: DocxPackage, pId: string, styleKind: TextStyleKind): void {
  const pEl = doc.paragraphNodes.get(pId);
  const model = doc.paragraphModels.get(pId);
  if (!pEl || !model) return;

  const xmlDoc = doc.documentXml;
  const pPr = ensurePPr(pEl, xmlDoc);
  const pStyle = upsertOrderedChild(pPr, xmlDoc, 'pStyle', PPR_ORDER);
  pStyle.setAttributeNS(W_NS, 'w:val', styleKind);

  const preset = STYLE_PRESETS[styleKind];
  if (preset.outlineLvl !== undefined) {
    const ol = upsertOrderedChild(pPr, xmlDoc, 'outlineLvl', PPR_ORDER);
    ol.setAttributeNS(W_NS, 'w:val', String(preset.outlineLvl));
  } else {
    const ol = findChild(pPr, 'outlineLvl');
    if (ol) pPr.removeChild(ol);
  }

  model.styleId = styleKind;
  model.outlineLevel = preset.outlineLvl;
  model.cssStyle = {
    ...model.cssStyle,
    fontSize: `${preset.fontSizePt}pt`,
    fontWeight: preset.bold ? '700' : '400',
    color: preset.color,
  };

  // Normalize text runs inside model.html so inline overrides don't mask the chosen text style
  const tmp = document.createElement('div');
  tmp.innerHTML = model.html;
  tmp.querySelectorAll('span[style]').forEach((sp) => {
    const h = sp as HTMLElement;
    h.style.fontSize = '';
    h.style.fontWeight = '';
    h.style.color = '';
  });
  patchParagraphElement(doc, pId, tmp);

  // Sync document outline headings list for top-level paragraphs
  const isTopLevel = doc.bodyBlocks.some((b) => b.kind === 'paragraph' && b.pId === pId);
  if (isTopLevel) {
    doc.headings = doc.headings.filter((h) => h.pId !== pId);
    if ((styleKind === 'Title' || styleKind === 'Heading1' || styleKind === 'Heading2') && model.plainText) {
      doc.headings.push({
        pId,
        text: model.plainText,
        level: styleKind === 'Heading2' ? 2 : 1,
      });
    }
  }
}

export function applyParagraphAlign(
  doc: DocxPackage,
  pId: string,
  align: 'left' | 'center' | 'right' | 'justify',
): void {
  const pEl = doc.paragraphNodes.get(pId);
  const model = doc.paragraphModels.get(pId);
  if (!pEl || !model) return;
  const pPr = ensurePPr(pEl, doc.documentXml);
  const jc = upsertOrderedChild(pPr, doc.documentXml, 'jc', PPR_ORDER);
  jc.setAttributeNS(W_NS, 'w:val', align === 'justify' ? 'both' : align);
  model.cssStyle = { ...model.cssStyle, textAlign: align };
}

export function applyParagraphLineSpacing(doc: DocxPackage, pId: string, lineMult: number): void {
  const pEl = doc.paragraphNodes.get(pId);
  const model = doc.paragraphModels.get(pId);
  if (!pEl || !model) return;
  const pPr = ensurePPr(pEl, doc.documentXml);
  const sp = upsertOrderedChild(pPr, doc.documentXml, 'spacing', PPR_ORDER);
  sp.setAttributeNS(W_NS, 'w:line', String(Math.round(lineMult * 240)));
  sp.setAttributeNS(W_NS, 'w:lineRule', 'auto');
  model.cssStyle = { ...model.cssStyle, lineHeight: String(lineMult) };
}

export function toggleParagraphList(
  doc: DocxPackage,
  pId: string,
  listType: 'checklist' | 'bullet' | 'number',
): void {
  const pEl = doc.paragraphNodes.get(pId);
  const model = doc.paragraphModels.get(pId);
  if (!pEl || !model) return;

  const tmp = document.createElement('div');
  tmp.innerHTML = model.html;

  // Strip any existing prefix markers cleanly
  const firstCb = tmp.querySelector('.docx-cb');
  const rawText = (tmp.textContent || '').trimStart();
  const hasChecklist = Boolean(firstCb) || rawText.startsWith('☐') || rawText.startsWith('☑');
  const hasBullet = rawText.startsWith('• ');
  const numMatch = rawText.match(/^(\d+)\.\s+/);
  const hasNumber = Boolean(numMatch);

  const removeLeadingChars = (count: number) => {
    let rem = count;
    const walker = document.createTreeWalker(tmp, NodeFilter.SHOW_TEXT);
    let node: Node | null;
    while (rem > 0 && (node = walker.nextNode())) {
      const val = node.nodeValue || '';
      if (!val.trim() && rem === count) {
        node.nodeValue = '';
        continue;
      }
      if (val.length <= rem) {
        rem -= val.length;
        node.nodeValue = '';
      } else {
        node.nodeValue = val.slice(rem);
        rem = 0;
      }
    }
  };

  if (hasChecklist) {
    if (firstCb) {
      firstCb.remove();
      // Remove leading space right after checkbox if present
      removeLeadingChars(1);
    } else {
      removeLeadingChars(rawText.startsWith('☐ ') || rawText.startsWith('☑ ') ? 2 : 1);
    }
  } else if (hasBullet) {
    removeLeadingChars(2);
  } else if (hasNumber && numMatch) {
    removeLeadingChars(numMatch[0].length);
  }

  const sameKind =
    (listType === 'checklist' && hasChecklist) ||
    (listType === 'bullet' && hasBullet) ||
    (listType === 'number' && hasNumber);

  if (!sameKind) {
    if (listType === 'checklist') {
      const cb = document.createElement('span');
      cb.className = 'docx-cb';
      cb.setAttribute('data-cb', '1');
      cb.setAttribute('role', 'checkbox');
      cb.setAttribute('aria-checked', 'false');
      cb.textContent = '☐';
      tmp.insertBefore(document.createTextNode(' '), tmp.firstChild);
      tmp.insertBefore(cb, tmp.firstChild);
    } else if (listType === 'bullet') {
      tmp.insertBefore(document.createTextNode('• '), tmp.firstChild);
    } else {
      tmp.insertBefore(document.createTextNode('1. '), tmp.firstChild);
    }
    const pPr = ensurePPr(pEl, doc.documentXml);
    const ind = upsertOrderedChild(pPr, doc.documentXml, 'ind', PPR_ORDER);
    ind.setAttributeNS(W_NS, 'w:left', '360');
    model.cssStyle = { ...model.cssStyle, paddingLeft: '24px' };
  } else {
    const pPr = findChild(pEl, 'pPr');
    const ind = findChild(pPr, 'ind');
    if (ind) pPr?.removeChild(ind);
    const nextCss = { ...model.cssStyle };
    delete nextCss.paddingLeft;
    model.cssStyle = nextCss;
  }

  patchParagraphElement(doc, pId, tmp);
}

export function clearParagraphOrSelectionFormatting(
  doc: DocxPackage,
  pId: string,
  pElDom: HTMLElement,
  range: Range | null,
): void {
  const model = doc.paragraphModels.get(pId);
  if (!model) return;

  if (range && !range.collapsed && pElDom.contains(range.commonAncestorContainer)) {
    const frag = range.extractContents();
    const cleanText = document.createTextNode(frag.textContent || '');
    range.insertNode(cleanText);
    window.getSelection()?.removeAllRanges();
    patchParagraphElement(doc, pId, pElDom);
    return;
  }

  // Clear entire paragraph inline formatting while preserving drawings and line breaks
  const tmp = document.createElement('div');
  tmp.innerHTML = model.html;
  const keepImgs: HTMLElement[] = [];
  tmp.querySelectorAll('.docx-img-wrap').forEach((w) => keepImgs.push(w.cloneNode(true) as HTMLElement));
  const plain = tmp.textContent || '';
  tmp.innerHTML = '';
  if (plain) tmp.appendChild(document.createTextNode(plain));
  for (const im of keepImgs) tmp.appendChild(im);
  applyParagraphStyle(doc, pId, 'Normal');
  patchParagraphElement(doc, pId, tmp);
}

function getImageDimensions(blobUrl: string): Promise<{ width: number; height: number }> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve({ width: img.naturalWidth || 400, height: img.naturalHeight || 260 });
    img.onerror = () => resolve({ width: 400, height: 260 });
    img.src = blobUrl;
  });
}

function ensureContentTypeForExt(doc: DocxPackage, ext: string, mime: string): void {
  if (!doc.contentTypesXml) return;
  const root = doc.contentTypesXml.documentElement;
  const ns = root.namespaceURI || 'http://schemas.openxmlformats.org/package/2006/content-types';
  const lowExt = ext.toLowerCase();
  for (const ch of Array.from(root.children)) {
    if (ch.localName === 'Default' && (ch.getAttribute('Extension') || '').toLowerCase() === lowExt) {
      return;
    }
  }
  const def = doc.contentTypesXml.createElementNS(ns, 'Default');
  def.setAttribute('Extension', lowExt);
  def.setAttribute('ContentType', mime);
  root.appendChild(def);
}

function registerImageRelationship(doc: DocxPackage, mediaTargetRelToWord: string): string {
  if (!doc.documentRelsXml) {
    const relDoc = new DOMParser().parseFromString(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
      'application/xml',
    );
    doc.documentRelsXml = relDoc;
  }
  const root = doc.documentRelsXml.documentElement;
  const ns = root.namespaceURI || 'http://schemas.openxmlformats.org/package/2006/relationships';
  let maxId = 1;
  for (const ch of Array.from(root.children)) {
    const id = ch.getAttribute('Id') || '';
    const m = id.match(/^rId(\d+)$/i);
    if (m) maxId = Math.max(maxId, parseInt(m[1], 10));
  }
  const newRid = `rId${maxId + 1}`;
  const rel = doc.documentRelsXml.createElementNS(ns, 'Relationship');
  rel.setAttribute('Id', newRid);
  rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image');
  rel.setAttribute('Target', mediaTargetRelToWord);
  root.appendChild(rel);
  doc.documentRels.set(newRid, mediaTargetRelToWord);
  return newRid;
}

export async function insertImageIntoDoc(
  doc: DocxPackage,
  afterPId: string | null,
  file: File,
): Promise<string | null> {
  const bodyEl = findChild(doc.documentXml.documentElement, 'body');
  if (!bodyEl) return null;

  const anchorP = afterPId ? doc.paragraphNodes.get(afterPId) || null : null;
  const parentContainer = anchorP?.parentElement || bodyEl;

  const buffer = await file.arrayBuffer();
  const extRaw = (file.name.split('.').pop() || 'png').toLowerCase();
  const ext = extRaw === 'jpeg' ? 'jpg' : ['png', 'jpg', 'gif', 'webp'].includes(extRaw) ? extRaw : 'png';
  const mime =
    ext === 'jpg'
      ? 'image/jpeg'
      : ext === 'gif'
        ? 'image/gif'
        : ext === 'webp'
          ? 'image/webp'
          : 'image/png';

  const imgIdx = doc.drawingRegistry.size + 1;
  const uniqueName = `user_img_${Date.now()}_${imgIdx}.${ext}`;
  const zipPath = `word/media/${uniqueName}`;
  const relTarget = `media/${uniqueName}`;

  doc.zip.file(zipPath, buffer);
  const blobUrl = URL.createObjectURL(new Blob([buffer], { type: mime }));
  doc.mediaUrls.set(zipPath, blobUrl);

  ensureContentTypeForExt(doc, ext, mime);
  const rId = registerImageRelationship(doc, relTarget);

  const dims = await getImageDimensions(blobUrl);
  const contentWidthPx = Math.max(240, doc.section.pageWidthPx - doc.section.marginLeftPx - doc.section.marginRightPx);
  const maxW = Math.round(contentWidthPx * 0.88);
  const fitW = Math.min(dims.width, maxW);
  const fitH = Math.max(20, Math.round((dims.height / Math.max(1, dims.width)) * fitW));
  const cx = Math.round(fitW * EMUS_PER_PX);
  const cy = Math.round(fitH * EMUS_PER_PX);

  const xmlDoc = doc.documentXml;
  const newP = createW(xmlDoc, 'p');
  const pPr = createW(xmlDoc, 'pPr');
  const spacing = createW(xmlDoc, 'spacing');
  spacing.setAttributeNS(W_NS, 'w:before', '100');
  spacing.setAttributeNS(W_NS, 'w:after', '100');
  pPr.appendChild(spacing);
  const jc = createW(xmlDoc, 'jc');
  jc.setAttributeNS(W_NS, 'w:val', 'center');
  pPr.appendChild(jc);
  newP.appendChild(pPr);

  const run = createW(xmlDoc, 'r');
  const drawing = createW(xmlDoc, 'drawing');
  const inline = xmlDoc.createElementNS(WP_NS, 'wp:inline');
  inline.setAttribute('distT', '0');
  inline.setAttribute('distB', '0');
  inline.setAttribute('distL', '0');
  inline.setAttribute('distR', '0');

  const extent = xmlDoc.createElementNS(WP_NS, 'wp:extent');
  extent.setAttribute('cx', String(cx));
  extent.setAttribute('cy', String(cy));
  inline.appendChild(extent);

  const eff = xmlDoc.createElementNS(WP_NS, 'wp:effectExtent');
  eff.setAttribute('l', '0');
  eff.setAttribute('t', '0');
  eff.setAttribute('r', '0');
  eff.setAttribute('b', '0');
  inline.appendChild(eff);

  const docPr = xmlDoc.createElementNS(WP_NS, 'wp:docPr');
  docPr.setAttribute('id', String(imgIdx + 100));
  docPr.setAttribute('name', file.name);
  inline.appendChild(docPr);

  const cNv = xmlDoc.createElementNS(WP_NS, 'wp:cNvGraphicFramePr');
  const locks = xmlDoc.createElementNS(A_NS, 'a:graphicFrameLocks');
  locks.setAttribute('noChangeAspect', '1');
  cNv.appendChild(locks);
  inline.appendChild(cNv);

  const graphic = xmlDoc.createElementNS(A_NS, 'a:graphic');
  const gData = xmlDoc.createElementNS(A_NS, 'a:graphicData');
  gData.setAttribute('uri', PIC_NS);

  const pic = xmlDoc.createElementNS(PIC_NS, 'pic:pic');
  const nvPicPr = xmlDoc.createElementNS(PIC_NS, 'pic:nvPicPr');
  const cNvPr = xmlDoc.createElementNS(PIC_NS, 'pic:cNvPr');
  cNvPr.setAttribute('id', '0');
  cNvPr.setAttribute('name', file.name);
  nvPicPr.appendChild(cNvPr);
  nvPicPr.appendChild(xmlDoc.createElementNS(PIC_NS, 'pic:cNvPicPr'));
  pic.appendChild(nvPicPr);

  const blipFill = xmlDoc.createElementNS(PIC_NS, 'pic:blipFill');
  const blip = xmlDoc.createElementNS(A_NS, 'a:blip');
  blip.setAttributeNS(R_NS, 'r:embed', rId);
  blipFill.appendChild(blip);
  const stretch = xmlDoc.createElementNS(A_NS, 'a:stretch');
  stretch.appendChild(xmlDoc.createElementNS(A_NS, 'a:fillRect'));
  blipFill.appendChild(stretch);
  pic.appendChild(blipFill);

  const spPr = xmlDoc.createElementNS(PIC_NS, 'pic:spPr');
  const xfrm = xmlDoc.createElementNS(A_NS, 'a:xfrm');
  const off = xmlDoc.createElementNS(A_NS, 'a:off');
  off.setAttribute('x', '0');
  off.setAttribute('y', '0');
  xfrm.appendChild(off);
  const extEl = xmlDoc.createElementNS(A_NS, 'a:ext');
  extEl.setAttribute('cx', String(cx));
  extEl.setAttribute('cy', String(cy));
  xfrm.appendChild(extEl);
  spPr.appendChild(xfrm);
  const prst = xmlDoc.createElementNS(A_NS, 'a:prstGeom');
  prst.setAttribute('prst', 'rect');
  prst.appendChild(xmlDoc.createElementNS(A_NS, 'a:avLst'));
  spPr.appendChild(prst);
  pic.appendChild(spPr);

  gData.appendChild(pic);
  graphic.appendChild(gData);
  inline.appendChild(graphic);
  drawing.appendChild(inline);
  run.appendChild(drawing);
  newP.appendChild(run);

  if (anchorP && anchorP.parentElement === parentContainer) {
    parentContainer.insertBefore(newP, anchorP.nextSibling);
  } else {
    const sectPr = findChild(bodyEl, 'sectPr');
    if (sectPr && parentContainer === bodyEl) parentContainer.insertBefore(newP, sectPr);
    else parentContainer.appendChild(newP);
  }

  const dId = `d-user-${imgIdx}`;
  doc.drawingRegistry.set(dId, run);

  const newPId = `p-${doc.nextNodeCounter++}`;
  doc.paragraphNodes.set(newPId, newP);

  const escName = file.name.replace(/&/g, '&amp;').replace(/"/g, '&quot;');
  const model: ParagraphModel = {
    kind: 'paragraph',
    pId: newPId,
    plainText: '',
    html: `<span class="docx-img-wrap" contenteditable="false" data-drawing-id="${dId}"><img src="${blobUrl}" alt="${escName}" style="width:${fitW}px;max-width:100%;height:auto;aspect-ratio:${fitW}/${fitH};" /></span>`,
    cssStyle: {
      textAlign: 'center',
      marginTop: '6.7px',
      marginBottom: '6.7px',
    },
    keepNext: false,
    keepLines: false,
    pageBreakBefore: false,
    hasPageBreakAfter: false,
    isListItem: false,
  };
  doc.paragraphModels.set(newPId, model);

  if (afterPId) {
    const idx = doc.bodyBlocks.findIndex((b) => b.kind === 'paragraph' && b.pId === afterPId);
    if (idx !== -1) {
      doc.bodyBlocks.splice(idx + 1, 0, model);
      return newPId;
    }
    for (const blk of doc.bodyBlocks) {
      if (blk.kind === 'table') {
        for (const row of blk.rows) {
          for (const cell of row.cells) {
            const cIdx = cell.blocks.findIndex((cb) => cb.kind === 'paragraph' && cb.pId === afterPId);
            if (cIdx !== -1) {
              cell.blocks.splice(cIdx + 1, 0, model);
              return newPId;
            }
          }
        }
      }
    }
  }
  doc.bodyBlocks.push(model);
  return newPId;
}

export interface ParagraphSnapshot {
  pId: string;
  xmlChildren: Node[];
  html: string;
  plainText: string;
  cssStyle: Record<string, string>;
  styleId?: string;
}

export function captureParagraphSnapshot(doc: DocxPackage, pId: string): ParagraphSnapshot | null {
  const pEl = doc.paragraphNodes.get(pId);
  const model = doc.paragraphModels.get(pId);
  if (!pEl || !model) return null;
  const xmlChildren = Array.from(pEl.childNodes).map((n) => n.cloneNode(true));
  return {
    pId,
    xmlChildren,
    html: model.html,
    plainText: model.plainText,
    cssStyle: { ...model.cssStyle },
    styleId: model.styleId,
  };
}

export function restoreParagraphSnapshot(doc: DocxPackage, snap: ParagraphSnapshot): void {
  const pEl = doc.paragraphNodes.get(snap.pId);
  const model = doc.paragraphModels.get(snap.pId);
  if (!pEl || !model) return;
  while (pEl.firstChild) pEl.removeChild(pEl.firstChild);
  for (const ch of snap.xmlChildren) {
    pEl.appendChild(ch.cloneNode(true));
  }
  model.html = snap.html;
  model.plainText = snap.plainText;
  model.cssStyle = { ...snap.cssStyle };
  model.styleId = snap.styleId;
}

export async function exportDocxBlob(doc: DocxPackage): Promise<Blob> {
  doc.zip.file('word/document.xml', serializeXmlDoc(doc.documentXml));
  if (doc.documentRelsXml) {
    doc.zip.file('word/_rels/document.xml.rels', serializeXmlDoc(doc.documentRelsXml));
  }
  if (doc.contentTypesXml) {
    doc.zip.file('[Content_Types].xml', serializeXmlDoc(doc.contentTypesXml));
  }
  for (const [path, hfDoc] of doc.headerFooterDocs.entries()) {
    doc.zip.file(path, serializeXmlDoc(hfDoc));
  }
  if (doc.settingsXml) {
    doc.zip.file('word/settings.xml', serializeXmlDoc(doc.settingsXml));
  }
  return await doc.zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}
