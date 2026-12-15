import { paginateDocument, PaginationResult } from './paginator';
import { renderHeaderFooterHtml } from './parser';
import {
  DocxPackage,
  PaginatedPage,
  ParagraphModel,
  TableModel,
  TableRowModel,
} from './types';

const PRINT_ROOT_ID = 'docx-print-root';
const PRINT_STYLE_ID = 'docx-print-dynamic-page-style';

let activePrintCleanup: (() => void) | null = null;
let cachedEmbeddedFontsCss: string | null = null;

async function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onloadend = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });
}

async function fetchAsDataUrl(url: string): Promise<string | null> {
  try {
    const res = await fetch(url, { mode: 'cors', cache: 'force-cache' });
    if (!res.ok) return null;
    const blob = await res.blob();
    return await blobToDataUrl(blob);
  } catch {
    return null;
  }
}

function normalizeFontFamilyName(raw: string): string {
  return raw.trim().replace(/^['"]|['"]$/g, '').toLowerCase();
}

/**
 * Collects all loaded @font-face rules (including Google Fonts unicode-range subsets
 * for Bengali & Latin) and inlines their font URLs as base64 data URLs once so
 * SVG foreignObject renders identical typography and glyph metrics on every page.
 */
async function collectEmbeddedFontsCss(): Promise<string> {
  if (cachedEmbeddedFontsCss !== null) {
    return cachedEmbeddedFontsCss;
  }

  const loadedFamilies = new Set<string>();
  if (typeof document !== 'undefined' && document.fonts) {
    document.fonts.forEach((f) => {
      if (f.status === 'loaded') {
        loadedFamilies.add(normalizeFontFamilyName(f.family));
      }
    });
  }

  const rawFaceRules: Array<{ cssText: string; baseHref: string }> = [];

  for (const sheet of Array.from(document.styleSheets)) {
    const baseHref = sheet.href || document.baseURI;
    try {
      const rules = sheet.cssRules;
      for (const rule of Array.from(rules)) {
        if (rule.type === CSSRule.FONT_FACE_RULE) {
          rawFaceRules.push({ cssText: rule.cssText, baseHref });
        }
      }
    } catch {
      // Fallback for cross-origin stylesheet links (e.g. without crossorigin attribute)
      if (sheet.href) {
        try {
          const res = await fetch(sheet.href, { mode: 'cors', cache: 'force-cache' });
          if (res.ok) {
            const text = await res.text();
            const matches = text.match(/@font-face\s*\{[^}]*\}/gi) || [];
            for (const m of matches) {
              rawFaceRules.push({ cssText: m, baseHref: sheet.href });
            }
          }
        } catch {
          // Offline or blocked stylesheet — skip gracefully
        }
      }
    }
  }

  if (rawFaceRules.length === 0) {
    return '';
  }

  const fontUrlCache = new Map<string, Promise<string | null>>();
  const getFontDataUrl = (absUrl: string): Promise<string | null> => {
    if (!fontUrlCache.has(absUrl)) {
      fontUrlCache.set(absUrl, fetchAsDataUrl(absUrl));
    }
    return fontUrlCache.get(absUrl)!;
  };

  const inlinedRules = await Promise.all(
    rawFaceRules.map(async ({ cssText, baseHref }) => {
      const famMatch = cssText.match(/font-family\s*:\s*([^;]+)/i);
      if (famMatch && loadedFamilies.size > 0) {
        const fam = normalizeFontFamilyName(famMatch[1]);
        if (!loadedFamilies.has(fam)) {
          return '';
        }
      }

      const urlRegex = /url\(\s*(['"]?)([^'")]+)\1\s*\)/g;
      const replacements: Array<{ raw: string; absUrl: string }> = [];
      let match: RegExpExecArray | null;
      while ((match = urlRegex.exec(cssText)) !== null) {
        const target = match[2].trim();
        if (!target || target.startsWith('data:')) continue;
        try {
          const absUrl = new URL(target, baseHref).href;
          replacements.push({ raw: match[0], absUrl });
        } catch {
          // Ignore malformed URL
        }
      }

      if (replacements.length === 0) return cssText;

      let out = cssText;
      for (const rep of replacements) {
        const dataUrl = await getFontDataUrl(rep.absUrl);
        if (dataUrl) {
          out = out.replace(rep.raw, `url("${dataUrl}")`);
        }
      }
      return out;
    }),
  );

  const combined = inlinedRules.filter(Boolean).join('\n');
  if (combined) {
    cachedEmbeddedFontsCss = combined;
  }
  return combined;
}

export function getPdfBaseName(fileName: string): string {
  const clean = fileName.replace(/\.docx$/i, '').trim();
  return clean || 'document';
}

export function getPdfFileName(fileName: string): string {
  return `${getPdfBaseName(fileName)}.pdf`;
}

function cssRecordToString(rec: Record<string, string>): string {
  return Object.entries(rec)
    .map(([k, v]) => {
      const kebab = k.replace(/[A-Z]/g, (m) => `-${m.toLowerCase()}`);
      return `${kebab}:${v.replace(/"/g, '&quot;')}`;
    })
    .join(';');
}

function renderParagraphHtml(block: ParagraphModel): string {
  const st = cssRecordToString(block.cssStyle);
  const marker =
    block.isListItem && block.listMarker
      ? `<span class="docx-list-marker">${block.listMarker}</span>`
      : '';
  const content = block.html || '&nbsp;';
  return `<p class="docx-p" style="${st}">${marker}${content}</p>`;
}

function renderCellBlocksHtml(blocks: Array<ParagraphModel | TableModel>): string {
  return blocks
    .map((b) => (b.kind === 'paragraph' ? renderParagraphHtml(b) : renderTableSliceHtml(b, [], b.rows, false)))
    .join('');
}

function renderTableRowsHtml(rows: TableRowModel[], isClone: boolean): string {
  return rows
    .map((row) => {
      const cellsHtml = row.cells
        .filter((c) => !c.hiddenByVMerge)
        .map((cell) => {
          const styles: string[] = [`padding:${cell.paddingCss}`];
          if (cell.background) styles.push(`background-color:${cell.background}`);
          if (cell.vAlign) styles.push(`vertical-align:${cell.vAlign}`);
          if (cell.borderCss.top) styles.push(`border-top:${cell.borderCss.top}`);
          if (cell.borderCss.right) styles.push(`border-right:${cell.borderCss.right}`);
          if (cell.borderCss.bottom) styles.push(`border-bottom:${cell.borderCss.bottom}`);
          if (cell.borderCss.left) styles.push(`border-left:${cell.borderCss.left}`);
          const csAttr = cell.colspan > 1 ? ` colspan="${cell.colspan}"` : '';
          const rsAttr = cell.rowspan > 1 ? ` rowspan="${cell.rowspan}"` : '';
          return `<td${csAttr}${rsAttr} style="${styles.join(';')}">${renderCellBlocksHtml(cell.blocks)}</td>`;
        })
        .join('');
      const clsAttr = isClone ? ' class="is-header-clone"' : '';
      const hCss = row.minHeightPx ? ` style="min-height:${row.minHeightPx.toFixed(1)}px"` : '';
      return `<tr${clsAttr}${hCss}>${cellsHtml}</tr>`;
    })
    .join('');
}

function renderTableSliceHtml(
  table: TableModel,
  headerRows: TableRowModel[],
  bodyRows: TableRowModel[],
  isContinuation: boolean,
): string {
  const alignCss =
    table.align === 'center'
      ? 'margin-left:auto;margin-right:auto;'
      : table.align === 'right'
        ? 'margin-left:auto;'
        : '';
  const colgroup = `<colgroup>${table.colWidthsPx
    .map((w) => `<col style="width:${w.toFixed(1)}px" />`)
    .join('')}</colgroup>`;
  const hdrHtml = headerRows.length > 0 ? renderTableRowsHtml(headerRows, isContinuation) : '';
  const bodyHtml = bodyRows.length > 0 ? renderTableRowsHtml(bodyRows, false) : '';
  return `<table class="docx-tbl" style="width:${table.totalWidthPx.toFixed(1)}px;${alignCss}">${colgroup}<tbody>${hdrHtml}${bodyHtml}</tbody></table>`;
}

function buildCleanPagesHtml(doc: DocxPackage, pages: PaginatedPage[], pageClass: string): string[] {
  const { section } = doc;
  const totalPages = pages.length;
  const bodyW = section.pageWidthPx - section.marginLeftPx - section.marginRightPx;

  const headerFirstHtml =
    section.titlePg && section.headerFirstTarget
      ? renderHeaderFooterHtml(
          doc.headerFooterDocs.get(section.headerFirstTarget),
          doc.stylesXml,
          section.startPage,
          totalPages,
        )
      : '';
  const headerDefaultDoc = section.headerDefaultTarget
    ? doc.headerFooterDocs.get(section.headerDefaultTarget) || null
    : null;
  const footerFirstDoc = section.footerFirstTarget
    ? doc.headerFooterDocs.get(section.footerFirstTarget) || null
    : null;
  const footerDefaultDoc = section.footerDefaultTarget
    ? doc.headerFooterDocs.get(section.footerDefaultTarget) || null
    : null;

  return pages.map((page) => {
    const useFirstHf = page.isFirstPage && section.titlePg;
    const headerHtml = useFirstHf
      ? headerFirstHtml
      : headerDefaultDoc
        ? renderHeaderFooterHtml(headerDefaultDoc, doc.stylesXml, page.displayPageNum, totalPages)
        : '';
    const activeFooterDoc = useFirstHf ? footerFirstDoc : footerDefaultDoc;
    const footerHtml = activeFooterDoc
      ? renderHeaderFooterHtml(activeFooterDoc, doc.stylesXml, page.displayPageNum, totalPages)
      : '';

    const slicesHtml = page.slices
      .map((slice) =>
        slice.kind === 'paragraph'
          ? renderParagraphHtml(slice.block)
          : renderTableSliceHtml(slice.table, slice.headerRows, slice.bodyRows, slice.isContinuation),
      )
      .join('');

    const headerBlock = headerHtml
      ? `<div class="docx-page-header" style="top:${section.headerTopPx}px;padding-left:${section.marginLeftPx}px;padding-right:${section.marginRightPx}px;">${headerHtml}</div>`
      : '';
    const footerBlock = footerHtml
      ? `<div class="docx-page-footer" style="bottom:${section.footerBottomPx}px;padding-left:${section.marginLeftPx}px;padding-right:${section.marginRightPx}px;">${footerHtml}</div>`
      : '';

    return (
      `<div class="docx-page ${pageClass}" style="width:${section.pageWidthPx}px;height:${section.pageHeightPx}px;">` +
      `<div class="docx-page-inner" style="padding:${section.marginTopPx}px ${section.marginRightPx}px ${section.marginBottomPx}px ${section.marginLeftPx}px;">` +
      headerBlock +
      `<div class="docx-page-body" style="width:${bodyW}px;">${slicesHtml}</div>` +
      footerBlock +
      `</div>` +
      `</div>`
    );
  });
}

async function waitForFontsAndImages(root: HTMLElement): Promise<void> {
  if (document.fonts?.ready) {
    try {
      await document.fonts.ready;
    } catch {
      // Proceed even if a remote font failed offline
    }
  }

  const imgs = Array.from(root.querySelectorAll('img'));
  if (imgs.length === 0) return;

  await Promise.race([
    Promise.all(
      imgs.map(async (img) => {
        if (!img.complete) {
          await new Promise<void>((resolve) => {
            img.addEventListener('load', () => resolve(), { once: true });
            img.addEventListener('error', () => resolve(), { once: true });
          });
        }
        if (typeof img.decode === 'function') {
          try {
            await img.decode();
          } catch {
            // Ignore decode rejection for already-broken or SVG images
          }
        }
      }),
    ),
    new Promise<void>((resolve) => setTimeout(resolve, 4000)),
  ]);
}

function upsertDynamicPageSizeStyle(pageWidthPx: number, pageHeightPx: number): HTMLStyleElement {
  const widthPt = (pageWidthPx * 72) / 96;
  const heightPt = (pageHeightPx * 72) / 96;
  let styleEl = document.getElementById(PRINT_STYLE_ID) as HTMLStyleElement | null;
  if (!styleEl) {
    styleEl = document.createElement('style');
    styleEl.id = PRINT_STYLE_ID;
    document.head.appendChild(styleEl);
  }
  styleEl.textContent = `
@media print {
  @page {
    size: ${widthPt.toFixed(2)}pt ${heightPt.toFixed(2)}pt;
    margin: 0;
  }
}
`;
  return styleEl;
}

export function syncPrintPageSizeRule(doc: DocxPackage | null): void {
  if (typeof document === 'undefined') return;
  if (!doc) {
    document.getElementById(PRINT_STYLE_ID)?.remove();
    return;
  }
  upsertDynamicPageSizeStyle(doc.section.pageWidthPx, doc.section.pageHeightPx);
}

/**
 * Prepares an isolated, pristine light-mode vector print tree on document.body
 * and triggers browser Print / Save as PDF with exact page dimensions,
 * exact color/highlight reproduction, and clean PDF default filename.
 */
export async function exportPdfVector(
  doc: DocxPackage,
  onBeforePrint?: () => void,
): Promise<PaginationResult> {
  if (activePrintCleanup) {
    activePrintCleanup();
    activePrintCleanup = null;
  }

  const pagination = await paginateDocument(doc);
  const { section } = doc;
  const pagesHtml = buildCleanPagesHtml(doc, pagination.pages, 'docx-print-page');

  const printRoot = document.createElement('div');
  printRoot.id = PRINT_ROOT_ID;
  printRoot.innerHTML = pagesHtml.join('');
  document.body.appendChild(printRoot);

  upsertDynamicPageSizeStyle(section.pageWidthPx, section.pageHeightPx);
  document.body.classList.add('docx-printing');

  const prevTitle = document.title;
  document.title = getPdfBaseName(doc.fileName);

  // Clean up any transient search highlights that shouldn't leak
  const activeEl = document.activeElement as HTMLElement | null;
  if (activeEl && activeEl.isContentEditable) {
    activeEl.blur();
  }

  await waitForFontsAndImages(printRoot);
  await new Promise<void>((resolve) =>
    requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
  );

  let cleaned = false;
  let sawPrintMedia = false;
  const mediaQuery = window.matchMedia ? window.matchMedia('print') : null;

  const cleanup = () => {
    if (cleaned) return;
    cleaned = true;
    window.removeEventListener('afterprint', cleanup);
    if (mediaQuery?.removeEventListener) {
      mediaQuery.removeEventListener('change', onMediaChange);
    }
    document.body.classList.remove('docx-printing');
    printRoot.remove();
    document.title = prevTitle;
    if (activePrintCleanup === cleanup) {
      activePrintCleanup = null;
    }
  };

  const onMediaChange = (e: MediaQueryListEvent) => {
    if (e.matches) {
      sawPrintMedia = true;
    } else if (sawPrintMedia) {
      cleanup();
    }
  };

  activePrintCleanup = cleanup;
  window.addEventListener('afterprint', cleanup, { once: true });
  if (mediaQuery?.addEventListener) {
    mediaQuery.addEventListener('change', onMediaChange);
  }

  onBeforePrint?.();
  window.print();

  return pagination;
}

export function cleanupActivePrint(): void {
  if (activePrintCleanup) {
    activePrintCleanup();
    activePrintCleanup = null;
  }
}

export interface DirectPdfResult {
  blob: Blob;
  fileName: string;
  pageCount: number;
  pagination: PaginationResult;
}

/**
 * Generates a 1-click direct `.pdf` Blob matching the rendered pages 1:1
 * at high DPI (288 DPI) using the browser's own layout & complex-script
 * shaping engine (full Bengali/Indic support, exact colors/highlights/tables).
 */
export async function exportPdfDirect(
  doc: DocxPackage,
  onProgress?: (current: number, total: number) => void,
): Promise<DirectPdfResult> {
  const pagination = await paginateDocument(doc);
  const { pages } = pagination;
  const { section } = doc;

  const [{ jsPDF }, { domToPng }, embeddedFontsCss] = await Promise.all([
    import('jspdf'),
    import('modern-screenshot'),
    collectEmbeddedFontsCss(),
  ]);

  const pagesHtml = buildCleanPagesHtml(doc, pages, 'docx-direct-pdf-page');

  // Mount off-viewport directly on document.body (outside dark-mode shell)
  const stage = document.createElement('div');
  stage.className = 'docx-pdf-stage';
  stage.style.cssText = [
    'position:fixed',
    'left:-20000px',
    'top:0',
    `width:${section.pageWidthPx}px`,
    'margin:0',
    'padding:0',
    'pointer-events:none',
    'z-index:-1',
    'background:#ffffff',
  ].join(';');
  document.body.appendChild(stage);

  // Cache blob:/image fetches across all pages so embedded media is read once
  const assetDataUrlCache = new Map<string, Promise<string>>();
  const cachedFetchFn = (url: string): Promise<string | false> => {
    if (!assetDataUrlCache.has(url)) {
      assetDataUrlCache.set(
        url,
        fetch(url)
          .then((res) => {
            if (!res.ok) throw new Error(`Failed to load ${url}`);
            return res.blob();
          })
          .then(blobToDataUrl),
      );
    }
    return assetDataUrlCache.get(url)!.catch(() => false);
  };

  try {
    const widthPt = (section.pageWidthPx * 72) / 96;
    const heightPt = (section.pageHeightPx * 72) / 96;
    const orientation: 'portrait' | 'landscape' = widthPt > heightPt ? 'landscape' : 'portrait';
    const scale = pages.length > 35 ? 2.25 : pages.length > 20 ? 2.5 : 3;

    const pdf = new jsPDF({
      orientation,
      unit: 'pt',
      format: [widthPt, heightPt],
      compress: true,
    });

    const baseName = getPdfBaseName(doc.fileName);
    pdf.setProperties({
      title: baseName,
      creator: 'DOCX Reader & Editor',
    });

    for (let i = 0; i < pagesHtml.length; i++) {
      onProgress?.(i + 1, pagesHtml.length);

      stage.innerHTML = pagesHtml[i];
      const pageEl = stage.firstElementChild as HTMLElement;

      await waitForFontsAndImages(pageEl);
      // Let layout settle & keep progress banner responsive
      await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));

      const pngDataUrl = await domToPng(pageEl, {
        scale,
        width: section.pageWidthPx,
        height: section.pageHeightPx,
        backgroundColor: '#ffffff',
        fetchFn: cachedFetchFn,
        font: embeddedFontsCss
          ? { cssText: embeddedFontsCss }
          : { preferredFormat: 'woff2' },
        features: {
          copyScrollbar: false,
          fixSvgXmlDecode: true,
        },
      });

      if (i > 0) {
        pdf.addPage([widthPt, heightPt], orientation);
      }
      pdf.addImage(pngDataUrl, 'PNG', 0, 0, widthPt, heightPt, undefined, 'FAST');
    }

    const blob = pdf.output('blob');
    return {
      blob,
      fileName: getPdfFileName(doc.fileName),
      pageCount: pages.length,
      pagination,
    };
  } finally {
    stage.remove();
  }
}
