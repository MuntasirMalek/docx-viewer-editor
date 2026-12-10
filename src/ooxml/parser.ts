import JSZip from 'jszip';
import {
  BorderSpec,
  BordersSet,
  BodyBlock,
  DocxPackage,
  EMUS_PER_PX,
  HeadingItem,
  ParagraphModel,
  R_NS,
  ResolvedParaStyle,
  ResolvedRunStyle,
  SectionLayout,
  TWIPS_PER_PX,
  TableCellModel,
  TableModel,
  TableRowModel,
  WORD_HIGHLIGHT_MAP,
} from './types';

function localName(node: Node): string {
  return (node as Element).localName || node.nodeName.split(':').pop() || '';
}

export function findChild(parent: Element | null | undefined, name: string): Element | null {
  if (!parent) return null;
  for (let i = 0; i < parent.children.length; i++) {
    const ch = parent.children[i];
    if (localName(ch) === name) return ch;
  }
  return null;
}

export function childrenByName(parent: Element | null | undefined, name: string): Element[] {
  const out: Element[] = [];
  if (!parent) return out;
  for (let i = 0; i < parent.children.length; i++) {
    const ch = parent.children[i];
    if (localName(ch) === name) out.push(ch);
  }
  return out;
}

export function getAttr(el: Element | null | undefined, name: string): string | null {
  if (!el) return null;
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    if (a.localName === name || a.name.split(':').pop() === name) {
      return a.value;
    }
  }
  return null;
}

function parseOnOff(el: Element | null): boolean | undefined {
  if (!el) return undefined;
  const val = getAttr(el, 'val');
  if (val === null) return true;
  const low = val.toLowerCase();
  if (low === '0' || low === 'false' || low === 'off') return false;
  return true;
}

function parseUnderline(el: Element | null): boolean | undefined {
  if (!el) return undefined;
  const val = getAttr(el, 'val');
  if (val === null) return true;
  const low = val.toLowerCase();
  if (low === 'none' || low === '0' || low === 'false') return false;
  return true;
}

function parseIntAttr(el: Element | null, name: string): number | undefined {
  const s = getAttr(el, name);
  if (s === null) return undefined;
  const n = parseInt(s, 10);
  return Number.isFinite(n) ? n : undefined;
}

function resolveColor(val: string | null | undefined): string | undefined {
  if (!val) return undefined;
  const clean = val.trim();
  if (!clean || clean.toLowerCase() === 'auto' || clean.toLowerCase() === 'none' || clean.toLowerCase() === 'nil') {
    return undefined;
  }
  if (clean.startsWith('#')) return clean;
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean}`;
  if (/^[0-9a-fA-F]{3}$/.test(clean)) return `#${clean}`;
  return clean;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatTextWithCheckboxes(raw: string): string {
  const escaped = escapeHtml(raw);
  return escaped.replace(/[☐☑]/g, (m) => {
    const checked = m === '☑';
    return `<span class="docx-cb" data-cb="1" role="checkbox" aria-checked="${checked}" title="Click to toggle">${m}</span>`;
  });
}

function twipsToPx(twips: number): number {
  return twips / TWIPS_PER_PX;
}

function parseBorderEl(el: Element | null): BorderSpec | undefined {
  if (!el) return undefined;
  const val = (getAttr(el, 'val') || 'single').toLowerCase();
  if (val === 'none' || val === 'nil') {
    return { style: 'none', widthPx: 0, color: 'transparent' };
  }
  const sz = parseIntAttr(el, 'sz') ?? 4; // eighths of a point
  const widthPx = Math.max(0.75, (sz / 8) * (96 / 72));
  const color = resolveColor(getAttr(el, 'color')) || '#cbd5e1';
  let cssStyle = 'solid';
  if (val === 'dashed' || val === 'dashSmallGap') cssStyle = 'dashed';
  else if (val === 'dotted') cssStyle = 'dotted';
  else if (val === 'double') cssStyle = 'double';
  return { style: cssStyle, widthPx, color };
}

function parseBordersSet(el: Element | null): BordersSet | undefined {
  if (!el) return undefined;
  const set: BordersSet = {};
  const top = parseBorderEl(findChild(el, 'top'));
  const right = parseBorderEl(findChild(el, 'right'));
  const bottom = parseBorderEl(findChild(el, 'bottom'));
  const left = parseBorderEl(findChild(el, 'left'));
  const insideH = parseBorderEl(findChild(el, 'insideH'));
  const insideV = parseBorderEl(findChild(el, 'insideV'));
  if (top) set.top = top;
  if (right) set.right = right;
  if (bottom) set.bottom = bottom;
  if (left) set.left = left;
  if (insideH) set.insideH = insideH;
  if (insideV) set.insideV = insideV;
  return set;
}

function borderToCss(b: BorderSpec | undefined): string | undefined {
  if (!b) return undefined;
  if (b.style === 'none' || b.widthPx <= 0) return 'none';
  return `${b.widthPx.toFixed(2)}px ${b.style} ${b.color}`;
}

function buildFontStack(ascii?: string | null, cs?: string | null): string | undefined {
  const parts: string[] = [];
  if (ascii && !ascii.includes('Theme')) parts.push(`'${ascii.replace(/'/g, '')}'`);
  if (cs && !cs.includes('Theme') && cs !== ascii) parts.push(`'${cs.replace(/'/g, '')}'`);
  if (parts.length === 0) return undefined;
  parts.push("'Inter'", "'Hind Siliguri'", "'Noto Sans Bengali'", 'sans-serif');
  return parts.join(', ');
}

function parseRunStyle(rPr: Element | null): ResolvedRunStyle {
  const out: ResolvedRunStyle = {};
  if (!rPr) return out;
  const rFonts = findChild(rPr, 'rFonts');
  if (rFonts) {
    const ascii = getAttr(rFonts, 'ascii') || getAttr(rFonts, 'hAnsi');
    const cs = getAttr(rFonts, 'cs') || getAttr(rFonts, 'eastAsia');
    const stack = buildFontStack(ascii, cs);
    if (stack) out.fontFamily = stack;
  }
  const sz = parseIntAttr(findChild(rPr, 'sz'), 'val') ?? parseIntAttr(findChild(rPr, 'szCs'), 'val');
  if (sz !== undefined) out.fontSizePt = sz / 2;

  const color = resolveColor(getAttr(findChild(rPr, 'color'), 'val'));
  if (color) out.color = color;

  const b = parseOnOff(findChild(rPr, 'b'));
  if (b !== undefined) out.bold = b;

  const i = parseOnOff(findChild(rPr, 'i'));
  if (i !== undefined) out.italic = i;

  const u = parseUnderline(findChild(rPr, 'u'));
  if (u !== undefined) out.underline = u;

  const strike = parseOnOff(findChild(rPr, 'strike')) ?? parseOnOff(findChild(rPr, 'dstrike'));
  if (strike !== undefined) out.strike = strike;

  const hl = getAttr(findChild(rPr, 'highlight'), 'val');
  if (hl && hl !== 'none') {
    out.highlight = hl;
  }

  const shd = resolveColor(getAttr(findChild(rPr, 'shd'), 'fill'));
  if (shd) out.shading = shd;

  const va = getAttr(findChild(rPr, 'vertAlign'), 'val');
  if (va === 'superscript' || va === 'subscript' || va === 'baseline') {
    out.vertAlign = va;
  }
  return out;
}

function mergeRunStyle(base: ResolvedRunStyle, over: ResolvedRunStyle): ResolvedRunStyle {
  return {
    fontFamily: over.fontFamily ?? base.fontFamily,
    fontSizePt: over.fontSizePt ?? base.fontSizePt,
    color: over.color ?? base.color,
    bold: over.bold !== undefined ? over.bold : base.bold,
    italic: over.italic !== undefined ? over.italic : base.italic,
    underline: over.underline !== undefined ? over.underline : base.underline,
    strike: over.strike !== undefined ? over.strike : base.strike,
    highlight: over.highlight ?? base.highlight,
    shading: over.shading ?? base.shading,
    vertAlign: over.vertAlign ?? base.vertAlign,
  };
}

function parseParaStyle(pPr: Element | null): ResolvedParaStyle {
  const out: ResolvedParaStyle = {};
  if (!pPr) return out;

  const jc = getAttr(findChild(pPr, 'jc'), 'val');
  if (jc === 'left' || jc === 'start') out.align = 'left';
  else if (jc === 'center') out.align = 'center';
  else if (jc === 'right' || jc === 'end') out.align = 'right';
  else if (jc === 'both' || jc === 'distribute') out.align = 'justify';

  const spacing = findChild(pPr, 'spacing');
  if (spacing) {
    const before = parseIntAttr(spacing, 'before');
    const after = parseIntAttr(spacing, 'after');
    const line = parseIntAttr(spacing, 'line');
    const lineRule = getAttr(spacing, 'lineRule') || 'auto';
    if (before !== undefined) out.spaceBeforePx = twipsToPx(before);
    if (after !== undefined) out.spaceAfterPx = twipsToPx(after);
    if (line !== undefined) {
      if (lineRule === 'auto') {
        out.lineHeightCss = Math.max(1.0, line / 240).toFixed(3);
      } else {
        out.lineHeightCss = `${twipsToPx(line).toFixed(1)}px`;
      }
    }
  }

  const ind = findChild(pPr, 'ind');
  if (ind) {
    const left = parseIntAttr(ind, 'left') ?? parseIntAttr(ind, 'start');
    const right = parseIntAttr(ind, 'right') ?? parseIntAttr(ind, 'end');
    const firstLine = parseIntAttr(ind, 'firstLine');
    const hanging = parseIntAttr(ind, 'hanging');
    if (left !== undefined) out.indentLeftPx = twipsToPx(left);
    if (right !== undefined) out.indentRightPx = twipsToPx(right);
    if (firstLine !== undefined) out.firstLinePx = twipsToPx(firstLine);
    else if (hanging !== undefined) out.firstLinePx = -twipsToPx(hanging);
  }

  const shd = resolveColor(getAttr(findChild(pPr, 'shd'), 'fill'));
  if (shd) out.shading = shd;

  const pBdr = parseBordersSet(findChild(pPr, 'pBdr'));
  if (pBdr) out.borders = pBdr;

  const keepNext = parseOnOff(findChild(pPr, 'keepNext'));
  if (keepNext !== undefined) out.keepNext = keepNext;

  const keepLines = parseOnOff(findChild(pPr, 'keepLines'));
  if (keepLines !== undefined) out.keepLines = keepLines;

  const pbb = parseOnOff(findChild(pPr, 'pageBreakBefore'));
  if (pbb !== undefined) out.pageBreakBefore = pbb;

  const outlineLvl = parseIntAttr(findChild(pPr, 'outlineLvl'), 'val');
  if (outlineLvl !== undefined) out.outlineLevel = outlineLvl;

  const numPr = findChild(pPr, 'numPr');
  if (numPr) {
    const numId = getAttr(findChild(numPr, 'numId'), 'val');
    const ilvl = parseIntAttr(findChild(numPr, 'ilvl'), 'val');
    if (numId && numId !== '0') {
      out.numId = numId;
      out.ilvl = ilvl ?? 0;
    }
  }

  const rPr = findChild(pPr, 'rPr');
  if (rPr) out.defaultRun = parseRunStyle(rPr);

  return out;
}

function mergeParaStyle(base: ResolvedParaStyle, over: ResolvedParaStyle): ResolvedParaStyle {
  return {
    align: over.align ?? base.align,
    spaceBeforePx: over.spaceBeforePx ?? base.spaceBeforePx,
    spaceAfterPx: over.spaceAfterPx ?? base.spaceAfterPx,
    lineHeightCss: over.lineHeightCss ?? base.lineHeightCss,
    indentLeftPx: over.indentLeftPx ?? base.indentLeftPx,
    indentRightPx: over.indentRightPx ?? base.indentRightPx,
    firstLinePx: over.firstLinePx ?? base.firstLinePx,
    shading: over.shading ?? base.shading,
    borders: over.borders ? { ...(base.borders || {}), ...over.borders } : base.borders,
    keepNext: over.keepNext !== undefined ? over.keepNext : base.keepNext,
    keepLines: over.keepLines !== undefined ? over.keepLines : base.keepLines,
    pageBreakBefore: over.pageBreakBefore !== undefined ? over.pageBreakBefore : base.pageBreakBefore,
    outlineLevel: over.outlineLevel ?? base.outlineLevel,
    numId: over.numId ?? base.numId,
    ilvl: over.ilvl ?? base.ilvl,
    defaultRun: mergeRunStyle(base.defaultRun || {}, over.defaultRun || {}),
  };
}

interface StyleLibrary {
  docDefaultPara: ResolvedParaStyle;
  docDefaultRun: ResolvedRunStyle;
  paraStyles: Map<string, ResolvedParaStyle>;
  runStyles: Map<string, ResolvedRunStyle>;
  tableStyles: Map<string, { borders?: BordersSet; paraStyle?: ResolvedParaStyle }>;
}

function buildStyleLibrary(stylesXml: Document | null): StyleLibrary {
  const lib: StyleLibrary = {
    docDefaultPara: { spaceAfterPx: 100 / TWIPS_PER_PX, lineHeightCss: '1.25' },
    docDefaultRun: {
      fontFamily: "'Calibri', 'Inter', 'Kohinoor Bangla', 'Hind Siliguri', 'Noto Sans Bengali', sans-serif",
      fontSizePt: 11,
      color: '#1e293b',
    },
    paraStyles: new Map(),
    runStyles: new Map(),
    tableStyles: new Map(),
  };
  if (!stylesXml) return lib;

  const root = stylesXml.documentElement;
  const docDefaults = findChild(root, 'docDefaults');
  if (docDefaults) {
    const rPrDef = findChild(findChild(docDefaults, 'rPrDefault'), 'rPr');
    const pPrDef = findChild(findChild(docDefaults, 'pPrDefault'), 'pPr');
    if (rPrDef) lib.docDefaultRun = mergeRunStyle(lib.docDefaultRun, parseRunStyle(rPrDef));
    if (pPrDef) lib.docDefaultPara = mergeParaStyle(lib.docDefaultPara, parseParaStyle(pPrDef));
  }

  interface RawStyle {
    id: string;
    type: string;
    basedOn?: string | null;
    pStyle: ResolvedParaStyle;
    rStyle: ResolvedRunStyle;
    tblBorders?: BordersSet;
  }

  const rawMap = new Map<string, RawStyle>();
  for (const st of childrenByName(root, 'style')) {
    const id = getAttr(st, 'styleId');
    const type = getAttr(st, 'type') || 'paragraph';
    if (!id) continue;
    const basedOn = getAttr(findChild(st, 'basedOn'), 'val');
    const pPr = findChild(st, 'pPr');
    const rPr = findChild(st, 'rPr');
    const tblPr = findChild(st, 'tblPr');
    rawMap.set(id, {
      id,
      type,
      basedOn,
      pStyle: parseParaStyle(pPr),
      rStyle: parseRunStyle(rPr),
      tblBorders: parseBordersSet(findChild(tblPr, 'tblBorders')),
    });
  }

  const resolvePara = (id: string, seen = new Set<string>()): { p: ResolvedParaStyle; r: ResolvedRunStyle } => {
    if (seen.has(id)) return { p: lib.docDefaultPara, r: lib.docDefaultRun };
    seen.add(id);
    const raw = rawMap.get(id);
    if (!raw) return { p: lib.docDefaultPara, r: lib.docDefaultRun };
    const parent = raw.basedOn ? resolvePara(raw.basedOn, seen) : { p: lib.docDefaultPara, r: lib.docDefaultRun };
    const mergedP = mergeParaStyle(parent.p, raw.pStyle);
    const mergedR = mergeRunStyle(parent.r, raw.rStyle);
    return { p: mergedP, r: mergedR };
  };

  for (const [id, raw] of rawMap.entries()) {
    if (raw.type === 'paragraph') {
      const { p, r } = resolvePara(id);
      p.defaultRun = r;
      lib.paraStyles.set(id, p);
    } else if (raw.type === 'character') {
      const { r } = resolvePara(id);
      lib.runStyles.set(id, r);
    } else if (raw.type === 'table') {
      const { p } = resolvePara(id);
      lib.tableStyles.set(id, { borders: raw.tblBorders, paraStyle: p });
    }
  }
  return lib;
}

interface NumberingDef {
  abstractNums: Map<string, Map<number, { fmt: string; text: string }>>;
  nums: Map<string, string>; // numId -> abstractNumId
}

function buildNumberingDef(numberingXml: Document | null): NumberingDef {
  const def: NumberingDef = { abstractNums: new Map(), nums: new Map() };
  if (!numberingXml) return def;
  const root = numberingXml.documentElement;
  for (const abs of childrenByName(root, 'abstractNum')) {
    const aid = getAttr(abs, 'abstractNumId');
    if (!aid) continue;
    const lvls = new Map<number, { fmt: string; text: string }>();
    for (const lvl of childrenByName(abs, 'lvl')) {
      const ilvl = parseIntAttr(lvl, 'ilvl') ?? 0;
      const fmt = getAttr(findChild(lvl, 'numFmt'), 'val') || 'bullet';
      const text = getAttr(findChild(lvl, 'lvlText'), 'val') || '•';
      lvls.set(ilvl, { fmt, text });
    }
    def.abstractNums.set(aid, lvls);
  }
  for (const num of childrenByName(root, 'num')) {
    const nid = getAttr(num, 'numId');
    const aid = getAttr(findChild(num, 'abstractNumId'), 'val');
    if (nid && aid) def.nums.set(nid, aid);
  }
  return def;
}

function parseRelsMap(relsXmlStr: string | null): Map<string, string> {
  const map = new Map<string, string>();
  if (!relsXmlStr) return map;
  const doc = new DOMParser().parseFromString(relsXmlStr, 'application/xml');
  for (const rel of childrenByName(doc.documentElement, 'Relationship')) {
    const id = getAttr(rel, 'Id');
    const target = getAttr(rel, 'Target');
    if (id && target) {
      map.set(id, target);
    }
  }
  return map;
}

function normalizeWordTarget(target: string): string {
  let t = target.replace(/^\/+/, '');
  if (t.startsWith('../')) t = t.replace(/^\.\.\//, '');
  if (!t.startsWith('word/')) t = `word/${t}`;
  return t;
}

function guessMime(path: string): string {
  const low = path.toLowerCase();
  if (low.endsWith('.png')) return 'image/png';
  if (low.endsWith('.jpg') || low.endsWith('.jpeg')) return 'image/jpeg';
  if (low.endsWith('.gif')) return 'image/gif';
  if (low.endsWith('.webp')) return 'image/webp';
  if (low.endsWith('.svg')) return 'image/svg+xml';
  return 'application/octet-stream';
}

function runStyleToInlineCss(st: ResolvedRunStyle, baseRun: ResolvedRunStyle): string {
  const css: string[] = [];
  if (st.fontFamily && st.fontFamily !== baseRun.fontFamily) css.push(`font-family:${st.fontFamily}`);
  if (st.fontSizePt && st.fontSizePt !== baseRun.fontSizePt) css.push(`font-size:${st.fontSizePt}pt`);
  if (st.color && st.color !== baseRun.color) css.push(`color:${st.color}`);
  if (st.bold !== undefined && st.bold !== baseRun.bold) css.push(`font-weight:${st.bold ? 700 : 400}`);
  if (st.italic !== undefined && st.italic !== baseRun.italic) css.push(`font-style:${st.italic ? 'italic' : 'normal'}`);

  const decos: string[] = [];
  if (st.underline) decos.push('underline');
  if (st.strike) decos.push('line-through');
  if (decos.length > 0) css.push(`text-decoration:${decos.join(' ')}`);

  if (st.shading) css.push(`background-color:${st.shading}`);
  if (st.vertAlign === 'superscript') {
    css.push('vertical-align:super;font-size:0.78em');
  } else if (st.vertAlign === 'subscript') {
    css.push('vertical-align:sub;font-size:0.78em');
  }
  return css.join(';');
}

function paraStyleToCssRecord(p: ResolvedParaStyle, baseRun: ResolvedRunStyle): Record<string, string> {
  const css: Record<string, string> = {};
  if (p.align) css.textAlign = p.align;
  if (p.spaceBeforePx !== undefined) css.marginTop = `${p.spaceBeforePx.toFixed(1)}px`;
  if (p.spaceAfterPx !== undefined) css.marginBottom = `${p.spaceAfterPx.toFixed(1)}px`;
  if (p.lineHeightCss) css.lineHeight = p.lineHeightCss;
  if (p.indentLeftPx) css.paddingLeft = `${p.indentLeftPx.toFixed(1)}px`;
  if (p.indentRightPx) css.paddingRight = `${p.indentRightPx.toFixed(1)}px`;
  if (p.firstLinePx) css.textIndent = `${p.firstLinePx.toFixed(1)}px`;
  if (p.shading) {
    css.backgroundColor = p.shading;
    css.paddingTop = css.paddingTop || '4px';
    css.paddingBottom = css.paddingBottom || '4px';
    css.paddingLeft = css.paddingLeft || '8px';
    css.paddingRight = css.paddingRight || '8px';
  }
  if (p.borders) {
    const bt = borderToCss(p.borders.top);
    const br = borderToCss(p.borders.right);
    const bb = borderToCss(p.borders.bottom);
    const bl = borderToCss(p.borders.left);
    if (bt) css.borderTop = bt;
    if (br) css.borderRight = br;
    if (bb) css.borderBottom = bb;
    if (bl) css.borderLeft = bl;
    if (p.borders.bottom && p.borders.bottom.style !== 'none') css.paddingBottom = css.paddingBottom || '4px';
    if (p.borders.left && p.borders.left.style !== 'none') css.paddingLeft = css.paddingLeft || '8px';
  }
  if (baseRun.fontFamily) css.fontFamily = baseRun.fontFamily;
  if (baseRun.fontSizePt) css.fontSize = `${baseRun.fontSizePt}pt`;
  if (baseRun.color) css.color = baseRun.color;
  if (baseRun.bold) css.fontWeight = '700';
  if (baseRun.italic) css.fontStyle = 'italic';
  return css;
}

interface ParseContext {
  styles: StyleLibrary;
  numbering: NumberingDef;
  numCounters: Map<string, number>;
  relsMap: Map<string, string>;
  mediaUrls: Map<string, string>;
  paragraphNodes: Map<string, Element>;
  paragraphModels: Map<string, ParagraphModel>;
  drawingRegistry: Map<string, Element>;
  headings: HeadingItem[];
  pCounter: number;
  tCounter: number;
  dCounter: number;
}

function extractDrawingHtml(
  runEl: Element,
  drawingEl: Element,
  ctx: ParseContext,
): string | null {
  // Find a:blip inside drawing
  const blips = drawingEl.getElementsByTagName('*');
  let embedId: string | null = null;
  let extCx: number | undefined;
  let extCy: number | undefined;
  let altName = 'Diagram';

  for (let i = 0; i < blips.length; i++) {
    const node = blips[i];
    const ln = localName(node);
    if (ln === 'blip') {
      embedId = node.getAttributeNS(R_NS, 'embed') || getAttr(node, 'embed');
    } else if (ln === 'extent') {
      const cx = parseIntAttr(node, 'cx');
      const cy = parseIntAttr(node, 'cy');
      if (cx && !extCx) extCx = cx;
      if (cy && !extCy) extCy = cy;
    } else if (ln === 'docPr' || ln === 'cNvPr') {
      const nm = getAttr(node, 'name');
      if (nm) altName = nm;
    }
  }

  if (!embedId) return null;
  const rawTarget = ctx.relsMap.get(embedId);
  if (!rawTarget) return null;
  const normPath = normalizeWordTarget(rawTarget);
  const url = ctx.mediaUrls.get(normPath);
  if (!url) return null;

  const dId = `d-${ctx.dCounter++}`;
  ctx.drawingRegistry.set(dId, runEl);

  const wPx = extCx ? Math.round(extCx / EMUS_PER_PX) : undefined;
  const hPx = extCy ? Math.round(extCy / EMUS_PER_PX) : undefined;
  const styleAttr = wPx
    ? `width:${wPx}px;max-width:100%;height:auto;${hPx ? `aspect-ratio:${wPx}/${hPx};` : ''}`
    : 'max-width:100%;height:auto;';

  return `<span class="docx-img-wrap" contenteditable="false" data-drawing-id="${dId}"><img src="${url}" alt="${escapeHtml(altName)}" style="${styleAttr}" /></span>`;
}

function renderRunHtml(
  runEl: Element,
  baseRun: ResolvedRunStyle,
  ctx: ParseContext,
  allowPageBreakFlag: { value: boolean },
): { html: string; text: string } {
  const rPr = findChild(runEl, 'rPr');
  let runStyle = parseRunStyle(rPr);
  const rStyleId = getAttr(findChild(rPr, 'rStyle'), 'val');
  if (rStyleId && ctx.styles.runStyles.has(rStyleId)) {
    runStyle = mergeRunStyle(ctx.styles.runStyles.get(rStyleId)!, runStyle);
  }
  const merged = mergeRunStyle(baseRun, runStyle);
  const inlineCss = runStyleToInlineCss(merged, baseRun);

  let inner = '';
  let plain = '';

  for (let i = 0; i < runEl.children.length; i++) {
    const ch = runEl.children[i];
    const ln = localName(ch);
    if (ln === 'rPr') continue;
    if (ln === 't' || ln === 'delText') {
      const t = ch.textContent || '';
      plain += t;
      inner += formatTextWithCheckboxes(t);
    } else if (ln === 'tab') {
      plain += '\t';
      inner += '<span class="docx-tab">\t</span>';
    } else if (ln === 'br' || ln === 'cr') {
      const brType = getAttr(ch, 'type');
      if (brType === 'page') {
        allowPageBreakFlag.value = true;
      } else {
        plain += '\n';
        inner += '<br />';
      }
    } else if (ln === 'drawing') {
      const imgHtml = extractDrawingHtml(runEl, ch, ctx);
      if (imgHtml) inner += imgHtml;
    }
  }

  if (!inner) return { html: '', text: plain };

  // Avoid wrapping pure drawing span in extra style span unless needed
  const isOnlyImage = inner.startsWith('<span class="docx-img-wrap"') && plain === '';
  if (isOnlyImage) return { html: inner, text: '' };

  let wrapped = inner;
  if (inlineCss) {
    wrapped = `<span style="${escapeHtml(inlineCss)}">${wrapped}</span>`;
  }
  if (merged.highlight && merged.highlight !== 'none') {
    const bg = WORD_HIGHLIGHT_MAP[merged.highlight] || '#fef08a';
    wrapped = `<mark class="docx-hl" data-hl="${escapeHtml(merged.highlight)}" style="background-color:${bg}">${wrapped}</mark>`;
  }
  return { html: wrapped, text: plain };
}

function parseParagraph(
  pEl: Element,
  ctx: ParseContext,
  tableParaBase?: ResolvedParaStyle,
): ParagraphModel {
  const pId = `p-${ctx.pCounter++}`;
  ctx.paragraphNodes.set(pId, pEl);

  const pPr = findChild(pEl, 'pPr');
  const styleId = getAttr(findChild(pPr, 'pStyle'), 'val') || undefined;

  let resolvedP: ResolvedParaStyle = ctx.styles.docDefaultPara;
  if (tableParaBase) {
    resolvedP = mergeParaStyle(resolvedP, tableParaBase);
  }
  if (styleId && ctx.styles.paraStyles.has(styleId)) {
    resolvedP = mergeParaStyle(resolvedP, ctx.styles.paraStyles.get(styleId)!);
  }
  resolvedP = mergeParaStyle(resolvedP, parseParaStyle(pPr));

  const baseRun = mergeRunStyle(ctx.styles.docDefaultRun, resolvedP.defaultRun || {});
  const cssStyle = paraStyleToCssRecord(resolvedP, baseRun);

  let listMarker: string | undefined;
  let isListItem = false;
  if (resolvedP.numId) {
    isListItem = true;
    const aid = ctx.numbering.nums.get(resolvedP.numId);
    const lvlDef = aid ? ctx.numbering.abstractNums.get(aid)?.get(resolvedP.ilvl ?? 0) : undefined;
    const counterKey = `${resolvedP.numId}:${resolvedP.ilvl ?? 0}`;
    const n = (ctx.numCounters.get(counterKey) || 0) + 1;
    ctx.numCounters.set(counterKey, n);
    if (!lvlDef || lvlDef.fmt === 'bullet') {
      listMarker = '•';
    } else {
      listMarker = lvlDef.text.replace(/%\d+/, String(n)) || `${n}.`;
    }
  }

  let html = '';
  let plainText = '';
  const hasPageBreakAfter = { value: false };

  for (let i = 0; i < pEl.children.length; i++) {
    const ch = pEl.children[i];
    const ln = localName(ch);
    if (ln === 'r') {
      const res = renderRunHtml(ch, baseRun, ctx, hasPageBreakAfter);
      html += res.html;
      plainText += res.text;
    } else if (ln === 'hyperlink') {
      const rid = ch.getAttributeNS(R_NS, 'id') || getAttr(ch, 'id') || '';
      const target = rid ? ctx.relsMap.get(rid) || '#' : '#';
      let linkHtml = '';
      let linkText = '';
      for (const hr of childrenByName(ch, 'r')) {
        const res = renderRunHtml(hr, baseRun, ctx, hasPageBreakAfter);
        linkHtml += res.html;
        linkText += res.text;
      }
      if (linkHtml) {
        html += `<a class="docx-link" href="${escapeHtml(target)}" data-link-rid="${escapeHtml(rid)}" target="_blank" rel="noopener noreferrer">${linkHtml}</a>`;
        plainText += linkText;
      }
    }
  }

  const trimmed = plainText.trim();
  const isHeadingStyle = styleId === 'Heading1' || styleId === 'Heading2' || styleId === 'Title';
  const outlineLevel = resolvedP.outlineLevel ?? (styleId === 'Heading1' ? 0 : styleId === 'Heading2' ? 1 : undefined);
  if ((isHeadingStyle || outlineLevel === 0 || outlineLevel === 1) && trimmed.length > 0 && !tableParaBase) {
    ctx.headings.push({
      pId,
      text: trimmed,
      level: outlineLevel === 1 || styleId === 'Heading2' ? 2 : 1,
    });
  }

  const model: ParagraphModel = {
    kind: 'paragraph',
    pId,
    styleId,
    plainText: trimmed,
    html,
    cssStyle,
    outlineLevel,
    keepNext: Boolean(resolvedP.keepNext),
    keepLines: Boolean(resolvedP.keepLines),
    pageBreakBefore: Boolean(resolvedP.pageBreakBefore),
    hasPageBreakAfter: hasPageBreakAfter.value,
    isListItem,
    listMarker,
  };
  ctx.paragraphModels.set(pId, model);
  return model;
}

function parseTable(tblEl: Element, ctx: ParseContext, maxContentWidthPx: number): TableModel {
  const tId = `t-${ctx.tCounter++}`;
  const tblPr = findChild(tblEl, 'tblPr');
  const tblStyleId = getAttr(findChild(tblPr, 'tblStyle'), 'val');
  const styleInfo = tblStyleId ? ctx.styles.tableStyles.get(tblStyleId) : undefined;

  const jc = getAttr(findChild(tblPr, 'jc'), 'val');
  const align: 'left' | 'center' | 'right' | undefined =
    jc === 'center' ? 'center' : jc === 'right' ? 'right' : jc === 'left' ? 'left' : undefined;

  const tblBorders = parseBordersSet(findChild(tblPr, 'tblBorders')) || styleInfo?.borders;
  const tblShd = resolveColor(getAttr(findChild(tblPr, 'shd'), 'fill'));
  const tblCellMar = findChild(tblPr, 'tblCellMar');

  const tblGrid = findChild(tblEl, 'tblGrid');
  let colWidthsPx = childrenByName(tblGrid, 'gridCol')
    .map((gc) => twipsToPx(parseIntAttr(gc, 'w') ?? 1440));

  const trEls = childrenByName(tblEl, 'tr');
  if (colWidthsPx.length === 0 && trEls.length > 0) {
    const firstCells = childrenByName(trEls[0], 'tc');
    colWidthsPx = firstCells.map((tc) => {
      const tcW = parseIntAttr(findChild(findChild(tc, 'tcPr'), 'tcW'), 'w') ?? 1440;
      return twipsToPx(tcW);
    });
  }

  let totalWidthPx = colWidthsPx.reduce((a, b) => a + b, 0);
  if (totalWidthPx > maxContentWidthPx && totalWidthPx > 0) {
    const scale = maxContentWidthPx / totalWidthPx;
    colWidthsPx = colWidthsPx.map((w) => w * scale);
    totalWidthPx = maxContentWidthPx;
  }

  const defaultPad = {
    top: twipsToPx(parseIntAttr(findChild(tblCellMar, 'top'), 'w') ?? 60),
    right: twipsToPx(parseIntAttr(findChild(tblCellMar, 'right'), 'w') ?? 100),
    bottom: twipsToPx(parseIntAttr(findChild(tblCellMar, 'bottom'), 'w') ?? 60),
    left: twipsToPx(parseIntAttr(findChild(tblCellMar, 'left'), 'w') ?? 100),
  };

  const defaultTablePara: ResolvedParaStyle = styleInfo?.paraStyle || {
    spaceBeforePx: 0,
    spaceAfterPx: 1.5,
    lineHeightCss: '1.22',
  };

  const rows: TableRowModel[] = [];
  const totalRows = trEls.length;

  // Grid tracker for vMerge resolution
  const activeVMerge: Array<TableCellModel | null> = new Array(Math.max(1, colWidthsPx.length)).fill(null);

  trEls.forEach((trEl, rIdx) => {
    const trPr = findChild(trEl, 'trPr');
    const isHeader = parseOnOff(findChild(trPr, 'tblHeader')) === true;
    const cantSplit = parseOnOff(findChild(trPr, 'cantSplit')) === true;
    const trHeightVal = parseIntAttr(findChild(trPr, 'trHeight'), 'val');
    const minHeightPx = trHeightVal ? twipsToPx(trHeightVal) : undefined;

    const tcEls = childrenByName(trEl, 'tc');
    const cells: TableCellModel[] = [];
    let colCursor = 0;

    tcEls.forEach((tcEl, cIdx) => {
      const tcPr = findChild(tcEl, 'tcPr');
      const colspan = parseIntAttr(findChild(tcPr, 'gridSpan'), 'val') ?? 1;
      const vMergeEl = findChild(tcPr, 'vMerge');
      const vMergeVal = vMergeEl ? getAttr(vMergeEl, 'val') || 'continue' : null;

      let widthPx = 0;
      for (let k = 0; k < colspan; k++) {
        widthPx += colWidthsPx[colCursor + k] ?? 80;
      }

      const bg = resolveColor(getAttr(findChild(tcPr, 'shd'), 'fill')) || tblShd;
      const vaRaw = getAttr(findChild(tcPr, 'vAlign'), 'val');
      const vAlign: 'top' | 'middle' | 'bottom' | undefined =
        vaRaw === 'center' ? 'middle' : vaRaw === 'bottom' ? 'bottom' : vaRaw === 'top' ? 'top' : undefined;

      const tcMar = findChild(tcPr, 'tcMar');
      const pt = twipsToPx(parseIntAttr(findChild(tcMar, 'top'), 'w') ?? defaultPad.top * TWIPS_PER_PX);
      const pr = twipsToPx(parseIntAttr(findChild(tcMar, 'right'), 'w') ?? defaultPad.right * TWIPS_PER_PX);
      const pb = twipsToPx(parseIntAttr(findChild(tcMar, 'bottom'), 'w') ?? defaultPad.bottom * TWIPS_PER_PX);
      const pl = twipsToPx(parseIntAttr(findChild(tcMar, 'left'), 'w') ?? defaultPad.left * TWIPS_PER_PX);

      const tcBorders = parseBordersSet(findChild(tcPr, 'tcBorders'));
      const fallbackEdge: BorderSpec = { style: 'solid', widthPx: 0.75, color: '#cbd5e1' };

      const topSpec = tcBorders?.top || (rIdx === 0 ? tblBorders?.top : tblBorders?.insideH) || fallbackEdge;
      const bottomSpec =
        tcBorders?.bottom || (rIdx === totalRows - 1 ? tblBorders?.bottom : tblBorders?.insideH) || fallbackEdge;
      const leftSpec = tcBorders?.left || (cIdx === 0 ? tblBorders?.left : tblBorders?.insideV) || fallbackEdge;
      const rightSpec =
        tcBorders?.right || (cIdx === tcEls.length - 1 ? tblBorders?.right : tblBorders?.insideV) || fallbackEdge;

      const hiddenByVMerge = vMergeVal === 'continue' && activeVMerge[colCursor] !== null;

      const blocks: Array<ParagraphModel | TableModel> = [];
      if (!hiddenByVMerge) {
        for (let b = 0; b < tcEl.children.length; b++) {
          const child = tcEl.children[b];
          const ln = localName(child);
          if (ln === 'p') {
            blocks.push(parseParagraph(child, ctx, defaultTablePara));
          } else if (ln === 'tbl') {
            blocks.push(parseTable(child, ctx, Math.max(120, widthPx - pl - pr)));
          }
        }
      }

      const cellModel: TableCellModel = {
        colspan,
        rowspan: 1,
        hiddenByVMerge,
        widthPx,
        background: bg,
        vAlign,
        paddingCss: `${pt.toFixed(1)}px ${pr.toFixed(1)}px ${pb.toFixed(1)}px ${pl.toFixed(1)}px`,
        borderCss: {
          top: borderToCss(topSpec),
          right: borderToCss(rightSpec),
          bottom: borderToCss(bottomSpec),
          left: borderToCss(leftSpec),
        },
        blocks,
      };

      if (vMergeVal === 'restart') {
        activeVMerge[colCursor] = cellModel;
      } else if (vMergeVal === 'continue' && activeVMerge[colCursor]) {
        activeVMerge[colCursor]!.rowspan += 1;
        // Also ensure bottom border of merged cell comes from last merged row
        activeVMerge[colCursor]!.borderCss.bottom = cellModel.borderCss.bottom;
      } else {
        activeVMerge[colCursor] = null;
      }

      cells.push(cellModel);
      colCursor += colspan;
    });

    rows.push({
      rowIndex: rIdx,
      isHeader,
      cantSplit,
      minHeightPx,
      cells,
    });
  });

  return {
    kind: 'table',
    tId,
    align,
    colWidthsPx,
    totalWidthPx,
    rows,
  };
}

function parseSectionLayout(sectPr: Element | null, relsMap: Map<string, string>): SectionLayout {
  const pgSz = findChild(sectPr, 'pgSz');
  const pgMar = findChild(sectPr, 'pgMar');
  const pgNumType = findChild(sectPr, 'pgNumType');
  const titlePg = parseOnOff(findChild(sectPr, 'titlePg')) === true;

  const wTwips = parseIntAttr(pgSz, 'w') ?? 11909;
  const hTwips = parseIntAttr(pgSz, 'h') ?? 16834;
  const topTwips = parseIntAttr(pgMar, 'top') ?? 1080;
  const rightTwips = parseIntAttr(pgMar, 'right') ?? 1080;
  const bottomTwips = parseIntAttr(pgMar, 'bottom') ?? 1080;
  const leftTwips = parseIntAttr(pgMar, 'left') ?? 1080;
  const headerTwips = parseIntAttr(pgMar, 'header') ?? 504;
  const footerTwips = parseIntAttr(pgMar, 'footer') ?? 504;

  const startRaw = parseIntAttr(pgNumType, 'start');
  const startPage = startRaw !== undefined && startRaw >= 0 ? startRaw : 1;

  const layout: SectionLayout = {
    pageWidthPx: Math.round(twipsToPx(wTwips)),
    pageHeightPx: Math.round(twipsToPx(hTwips)),
    marginTopPx: Math.round(twipsToPx(topTwips)),
    marginRightPx: Math.round(twipsToPx(rightTwips)),
    marginBottomPx: Math.round(twipsToPx(bottomTwips)),
    marginLeftPx: Math.round(twipsToPx(leftTwips)),
    headerTopPx: Math.round(twipsToPx(headerTwips)),
    footerBottomPx: Math.round(twipsToPx(footerTwips)),
    startPage,
    titlePg,
  };

  for (const hr of childrenByName(sectPr, 'headerReference')) {
    const type = getAttr(hr, 'type') || 'default';
    const rid = hr.getAttributeNS(R_NS, 'id') || getAttr(hr, 'id');
    const rawTarget = rid ? relsMap.get(rid) : undefined;
    if (!rawTarget) continue;
    const norm = normalizeWordTarget(rawTarget);
    if (type === 'first') layout.headerFirstTarget = norm;
    else if (type === 'default') layout.headerDefaultTarget = norm;
  }

  for (const fr of childrenByName(sectPr, 'footerReference')) {
    const type = getAttr(fr, 'type') || 'default';
    const rid = fr.getAttributeNS(R_NS, 'id') || getAttr(fr, 'id');
    const rawTarget = rid ? relsMap.get(rid) : undefined;
    if (!rawTarget) continue;
    const norm = normalizeWordTarget(rawTarget);
    if (type === 'first') layout.footerFirstTarget = norm;
    else if (type === 'default') layout.footerDefaultTarget = norm;
  }

  return layout;
}

export async function parseDocxArrayBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  fileHandle?: FileSystemFileHandle,
): Promise<DocxPackage> {
  const zip = await JSZip.loadAsync(buffer);
  const parser = new DOMParser();

  const docXmlStr = await zip.file('word/document.xml')?.async('string');
  if (!docXmlStr) {
    throw new Error(`Invalid DOCX: missing word/document.xml in ${fileName}`);
  }
  const documentXml = parser.parseFromString(docXmlStr, 'application/xml');

  const relsStr = (await zip.file('word/_rels/document.xml.rels')?.async('string')) || null;
  const documentRelsXml = relsStr ? parser.parseFromString(relsStr, 'application/xml') : null;
  const documentRels = parseRelsMap(relsStr);

  const ctStr = (await zip.file('[Content_Types].xml')?.async('string')) || null;
  const contentTypesXml = ctStr ? parser.parseFromString(ctStr, 'application/xml') : null;

  const stylesStr = (await zip.file('word/styles.xml')?.async('string')) || null;
  const stylesXml = stylesStr ? parser.parseFromString(stylesStr, 'application/xml') : null;

  const numStr = (await zip.file('word/numbering.xml')?.async('string')) || null;
  const numberingXml = numStr ? parser.parseFromString(numStr, 'application/xml') : null;

  const settingsStr = (await zip.file('word/settings.xml')?.async('string')) || null;
  const settingsXml = settingsStr ? parser.parseFromString(settingsStr, 'application/xml') : null;

  const mediaUrls = new Map<string, string>();
  const mediaEntries = Object.keys(zip.files).filter((k) => k.startsWith('word/media/') && !zip.files[k].dir);
  await Promise.all(
    mediaEntries.map(async (path) => {
      const blobData = await zip.file(path)!.async('arraybuffer');
      const blob = new Blob([blobData], { type: guessMime(path) });
      mediaUrls.set(path, URL.createObjectURL(blob));
    }),
  );

  const bodyEl = findChild(documentXml.documentElement, 'body');
  if (!bodyEl) {
    throw new Error(`Invalid DOCX: missing w:body in ${fileName}`);
  }
  const sectPr = findChild(bodyEl, 'sectPr');
  const section = parseSectionLayout(sectPr, documentRels);

  const headerFooterDocs = new Map<string, Document>();
  const headerFooterRels = new Map<string, Map<string, string>>();
  const hfTargets = [
    section.headerDefaultTarget,
    section.headerFirstTarget,
    section.footerDefaultTarget,
    section.footerFirstTarget,
  ].filter((x): x is string => Boolean(x));

  for (const target of new Set(hfTargets)) {
    const xmlStr = await zip.file(target)?.async('string');
    if (xmlStr) {
      headerFooterDocs.set(target, parser.parseFromString(xmlStr, 'application/xml'));
      const baseName = target.split('/').pop()!;
      const relStr = await zip.file(`word/_rels/${baseName}.rels`)?.async('string');
      if (relStr) headerFooterRels.set(target, parseRelsMap(relStr));
    }
  }

  const ctx: ParseContext = {
    styles: buildStyleLibrary(stylesXml),
    numbering: buildNumberingDef(numberingXml),
    numCounters: new Map(),
    relsMap: documentRels,
    mediaUrls,
    paragraphNodes: new Map(),
    paragraphModels: new Map(),
    drawingRegistry: new Map(),
    headings: [],
    pCounter: 0,
    tCounter: 0,
    dCounter: 0,
  };

  const contentWidthPx = Math.max(300, section.pageWidthPx - section.marginLeftPx - section.marginRightPx);
  const bodyBlocks: BodyBlock[] = [];

  for (let i = 0; i < bodyEl.children.length; i++) {
    const ch = bodyEl.children[i];
    const ln = localName(ch);
    if (ln === 'p') {
      bodyBlocks.push(parseParagraph(ch, ctx));
    } else if (ln === 'tbl') {
      bodyBlocks.push(parseTable(ch, ctx, contentWidthPx));
    }
  }

  return {
    id: `${fileName}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    fileName,
    fileHandle,
    zip,
    documentXml,
    documentRelsXml,
    contentTypesXml,
    documentRels,
    stylesXml,
    numberingXml,
    settingsXml,
    headerFooterDocs,
    headerFooterRels,
    mediaUrls,
    paragraphNodes: ctx.paragraphNodes,
    paragraphModels: ctx.paragraphModels,
    drawingRegistry: ctx.drawingRegistry,
    section,
    bodyBlocks,
    headings: ctx.headings,
    nextNodeCounter: ctx.pCounter,
  };
}

export function disposeDocxPackage(doc: DocxPackage | null): void {
  if (!doc) return;
  for (const url of doc.mediaUrls.values()) {
    URL.revokeObjectURL(url);
  }
}

export function renderHeaderFooterHtml(
  hfDoc: Document | undefined,
  stylesXml: Document | null,
  displayPageNum: number,
  totalPages: number,
): string {
  if (!hfDoc) return '';
  const styles = buildStyleLibrary(stylesXml);
  const root = hfDoc.documentElement;
  const paragraphs = childrenByName(root, 'p');

  const evaluateField = (instr: string): string => {
    const upper = instr.trim().toUpperCase();
    if (upper.startsWith('PAGE')) return String(displayPageNum);
    if (upper.startsWith('NUMPAGES') || upper.startsWith('SECTIONPAGES')) return String(totalPages);
    return '';
  };

  const out: string[] = [];
  for (const p of paragraphs) {
    const pPr = findChild(p, 'pPr');
    const styleId = getAttr(findChild(pPr, 'pStyle'), 'val');
    let pStyle = styles.docDefaultPara;
    if (styleId && styles.paraStyles.has(styleId)) {
      pStyle = mergeParaStyle(pStyle, styles.paraStyles.get(styleId)!);
    }
    pStyle = mergeParaStyle(pStyle, parseParaStyle(pPr));
    const baseRun = mergeRunStyle(styles.docDefaultRun, pStyle.defaultRun || {});

    const align = pStyle.align || 'left';
    let inField = false;
    let afterSeparate = false;
    let instrBuf = '';
    let fieldCss = '';
    let pHtml = '';

    for (let i = 0; i < p.children.length; i++) {
      const ch = p.children[i];
      const ln = localName(ch);
      if (ln === 'fldSimple') {
        const instr = getAttr(ch, 'instr') || '';
        const val = evaluateField(instr);
        const firstRun = findChild(ch, 'r');
        const rStyle = mergeRunStyle(baseRun, parseRunStyle(findChild(firstRun, 'rPr')));
        const css = runStyleToInlineCss(rStyle, baseRun);
        pHtml += css ? `<span style="${escapeHtml(css)}">${escapeHtml(val)}</span>` : escapeHtml(val);
        continue;
      }
      if (ln !== 'r') continue;

      const rPr = findChild(ch, 'rPr');
      const rStyle = mergeRunStyle(baseRun, parseRunStyle(rPr));
      const css = runStyleToInlineCss(rStyle, baseRun);

      let handledFieldControl = false;
      for (const rc of Array.from(ch.children)) {
        const rln = localName(rc);
        if (rln === 'fldChar') {
          handledFieldControl = true;
          const ft = getAttr(rc, 'fldCharType');
          if (ft === 'begin') {
            inField = true;
            afterSeparate = false;
            instrBuf = '';
            fieldCss = css;
          } else if (ft === 'separate') {
            afterSeparate = true;
            fieldCss = css || fieldCss;
          } else if (ft === 'end') {
            const evaluated = evaluateField(instrBuf);
            if (evaluated) {
              pHtml += fieldCss
                ? `<span style="${escapeHtml(fieldCss)}">${escapeHtml(evaluated)}</span>`
                : escapeHtml(evaluated);
            }
            inField = false;
            afterSeparate = false;
            instrBuf = '';
          }
        } else if (rln === 'instrText' && inField && !afterSeparate) {
          handledFieldControl = true;
          instrBuf += rc.textContent || '';
        }
      }

      if (handledFieldControl) continue;
      if (inField && afterSeparate) {
        // Skip cached field value — we render evaluated value at 'end'
        continue;
      }

      // Regular static run inside header/footer
      let runTxt = '';
      for (const rc of Array.from(ch.children)) {
        const rln = localName(rc);
        if (rln === 't') runTxt += escapeHtml(rc.textContent || '');
        else if (rln === 'tab') runTxt += '<span class="docx-tab">\t</span>';
      }
      if (runTxt) {
        pHtml += css ? `<span style="${escapeHtml(css)}">${runTxt}</span>` : runTxt;
      }
    }

    const baseCss = `text-align:${align};font-size:${baseRun.fontSizePt ?? 9}pt;color:${baseRun.color ?? '#64748b'};font-family:${baseRun.fontFamily ?? 'inherit'};margin:0;`;
    out.push(`<div class="docx-hf-p" style="${escapeHtml(baseCss)}">${pHtml}</div>`);
  }

  return out.join('');
}
