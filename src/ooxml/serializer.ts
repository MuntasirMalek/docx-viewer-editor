import { findChild, getAttr } from './parser';
import {
  CSS_TO_WORD_HIGHLIGHT,
  DocxPackage,
  ParagraphModel,
  R_NS,
  W_NS,
  WORD_HIGHLIGHT_MAP,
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

function buildRunFromState(
  xmlDoc: Document,
  text: string,
  state: InlineState,
  templateRPr: Element | null,
): Element {
  const r = createW(xmlDoc, 'r');
  const rPr = templateRPr ? (templateRPr.cloneNode(true) as Element) : createW(xmlDoc, 'rPr');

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
      rPr.appendChild(createW(xmlDoc, tag));
    } else {
      const el = createW(xmlDoc, tag);
      el.setAttributeNS(W_NS, 'w:val', '0');
      rPr.appendChild(el);
    }
  };

  setOrRemoveOnOff('b', state.bold);
  setOrRemoveOnOff('i', state.italic);
  setOrRemoveOnOff('strike', state.strike);

  if (state.underline !== undefined) {
    const existingU = findChild(rPr, 'u');
    if (state.underline) {
      if (existingU) existingU.setAttributeNS(W_NS, 'w:val', 'single');
      else {
        const uEl = createW(xmlDoc, 'u');
        uEl.setAttributeNS(W_NS, 'w:val', 'single');
        rPr.appendChild(uEl);
      }
    } else if (existingU) {
      existingU.setAttributeNS(W_NS, 'w:val', 'none');
    }
  }

  if (state.colorHex) {
    let colorEl = findChild(rPr, 'color');
    if (!colorEl) {
      colorEl = createW(xmlDoc, 'color');
      rPr.appendChild(colorEl);
    }
    colorEl.setAttributeNS(W_NS, 'w:val', state.colorHex);
  }

  if (state.fontSizeHalfPt) {
    let szEl = findChild(rPr, 'sz');
    if (!szEl) {
      szEl = createW(xmlDoc, 'sz');
      rPr.appendChild(szEl);
    }
    szEl.setAttributeNS(W_NS, 'w:val', String(state.fontSizeHalfPt));
  }

  if (state.highlightName) {
    let hlEl = findChild(rPr, 'highlight');
    if (!hlEl) {
      hlEl = createW(xmlDoc, 'highlight');
      rPr.appendChild(hlEl);
    }
    hlEl.setAttributeNS(W_NS, 'w:val', state.highlightName);
  } else {
    const hlEl = findChild(rPr, 'highlight');
    if (hlEl && state.highlightName === '') {
      hlEl.parentNode?.removeChild(hlEl);
    }
  }

  if (state.vertAlign) {
    let vaEl = findChild(rPr, 'vertAlign');
    if (!vaEl) {
      vaEl = createW(xmlDoc, 'vertAlign');
      rPr.appendChild(vaEl);
    }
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

export interface ParagraphSnapshot {
  pId: string;
  xmlChildren: Node[];
  html: string;
  plainText: string;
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
}

export async function exportDocxBlob(doc: DocxPackage): Promise<Blob> {
  doc.zip.file('word/document.xml', serializeXmlDoc(doc.documentXml));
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
