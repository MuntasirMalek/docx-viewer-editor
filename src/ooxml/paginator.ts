import {
  BodyBlock,
  DocxPackage,
  PaginatedPage,
  PageSlice,
  ParagraphModel,
  TableModel,
  TableRowModel,
} from './types';

function cssRecordToString(rec: Record<string, string>): string {
  return Object.entries(rec)
    .map(([k, v]) => {
      const kebab = k.replace(/[A-Z]/g, (m) => `-${m.toLowerCase()}`);
      return `${kebab}:${v}`;
    })
    .join(';');
}

function renderCellBlocksHtml(blocks: Array<ParagraphModel | TableModel>): string {
  return blocks
    .map((b) => {
      if (b.kind === 'paragraph') {
        const st = cssRecordToString(b.cssStyle);
        const marker = b.isListItem && b.listMarker ? `<span class="docx-list-marker">${b.listMarker}</span>` : '';
        const content = b.html || '&nbsp;';
        return `<p class="docx-p" style="${st}">${marker}${content}</p>`;
      }
      return renderTableHtmlForMeasure(b);
    })
    .join('');
}

function renderTableHtmlForMeasure(tbl: TableModel): string {
  const alignCss =
    tbl.align === 'center' ? 'margin-left:auto;margin-right:auto;' : tbl.align === 'right' ? 'margin-left:auto;' : '';
  const colgroup = `<colgroup>${tbl.colWidthsPx.map((w) => `<col style="width:${w.toFixed(1)}px" />`).join('')}</colgroup>`;
  const rowsHtml = tbl.rows
    .map((row, idx) => {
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
      const hCss = row.minHeightPx ? ` style="min-height:${row.minHeightPx.toFixed(1)}px"` : '';
      return `<tr data-row-idx="${idx}"${hCss}>${cellsHtml}</tr>`;
    })
    .join('');
  return `<table class="docx-tbl" style="width:${tbl.totalWidthPx.toFixed(1)}px;${alignCss}">${colgroup}<tbody>${rowsHtml}</tbody></table>`;
}

function renderBlockHtmlForMeasure(block: BodyBlock, idx: number): string {
  if (block.kind === 'paragraph') {
    const st = cssRecordToString(block.cssStyle);
    const marker =
      block.isListItem && block.listMarker ? `<span class="docx-list-marker">${block.listMarker}</span>` : '';
    const inner = block.html || '&nbsp;';
    return `<div class="m-block" data-block-idx="${idx}"><p class="docx-p" style="${st}">${marker}${inner}</p></div>`;
  }
  return `<div class="m-block m-tbl-wrap" data-block-idx="${idx}">${renderTableHtmlForMeasure(block)}</div>`;
}

export interface PaginationResult {
  pages: PaginatedPage[];
  headingPageMap: Map<string, number>;
}

export async function paginateDocument(
  doc: DocxPackage,
  overrideStartPage?: number,
): Promise<PaginationResult> {
  if (typeof document !== 'undefined' && document.fonts?.ready) {
    await document.fonts.ready;
  }

  const startPage = overrideStartPage ?? doc.section.startPage;
  const contentWidthPx = Math.max(
    200,
    doc.section.pageWidthPx - doc.section.marginLeftPx - doc.section.marginRightPx,
  );
  const contentHeightPx = Math.max(
    240,
    doc.section.pageHeightPx - doc.section.marginTopPx - doc.section.marginBottomPx,
  );

  // Offscreen batch measurement container (inherits exact .docx-page typography)
  const host = document.createElement('div');
  host.className = 'docx-page-body docx-measure-host';
  host.style.cssText = [
    'position:fixed',
    'left:-99999px',
    'top:0',
    `width:${contentWidthPx}px`,
    'visibility:hidden',
    'pointer-events:none',
    'box-sizing:border-box',
    'margin:0',
    'padding:0',
    "font-family:'Calibri','Inter','Kohinoor Bangla','Hind Siliguri','Noto Sans Bengali',sans-serif",
    'color:#1e293b',
  ].join(';');

  host.innerHTML = doc.bodyBlocks.map((b, idx) => renderBlockHtmlForMeasure(b, idx)).join('');
  document.body.appendChild(host);

  try {
    // Trigger unicode-range webfont downloads (e.g. Bengali subsets) for newly inserted text
    void host.offsetHeight;
    if (typeof document !== 'undefined' && document.fonts?.ready) {
      await Promise.race([
        document.fonts.ready,
        new Promise<void>((res) => setTimeout(res, 2500)),
      ]);
    }
    // Wait briefly for any images that did not specify explicit dimensions
    const imgs = Array.from(host.querySelectorAll('img'));
    const pendingImgs = imgs.filter((img) => !img.complete && !img.style.aspectRatio);
    if (pendingImgs.length > 0) {
      await Promise.race([
        Promise.all(
          pendingImgs.map(
            (img) =>
              new Promise<void>((res) => {
                img.onload = () => res();
                img.onerror = () => res();
              }),
          ),
        ),
        new Promise<void>((res) => setTimeout(res, 800)),
      ]);
    }

    // Batch-read all block heights & row heights in one pass (no layout thrashing)
    interface MeasuredBlock {
      height: number;
      marginTop: number;
      marginBottom: number;
      rowHeights?: number[];
    }

    const measured: MeasuredBlock[] = [];
    const blockEls = host.children;
    for (let i = 0; i < blockEls.length; i++) {
      const wrap = blockEls[i] as HTMLElement;
      const block = doc.bodyBlocks[i];
      if (block.kind === 'paragraph') {
        const pEl = wrap.firstElementChild as HTMLElement;
        const rect = pEl.getBoundingClientRect();
        const cs = getComputedStyle(pEl);
        measured.push({
          height: rect.height,
          marginTop: parseFloat(cs.marginTop) || 0,
          marginBottom: parseFloat(cs.marginBottom) || 0,
        });
      } else {
        const tblEl = wrap.firstElementChild as HTMLElement;
        const rect = tblEl.getBoundingClientRect();
        const trEls = tblEl.querySelectorAll(':scope > tbody > tr');
        const rowHeights: number[] = [];
        for (let r = 0; r < trEls.length; r++) {
          rowHeights.push((trEls[r] as HTMLElement).getBoundingClientRect().height);
        }
        measured.push({
          height: rect.height,
          marginTop: 4,
          marginBottom: 6,
          rowHeights,
        });
      }
    }

    // Greedy page packing with keepNext, explicit breaks, and repeating-header table splitting
    const pages: PaginatedPage[] = [];
    let currentSlices: PageSlice[] = [];
    let curY = 0;
    let prevMb = 0;

    const flushPage = () => {
      const pageIndex = pages.length;
      pages.push({
        pageIndex,
        displayPageNum: startPage + pageIndex,
        isFirstPage: pageIndex === 0,
        slices: currentSlices,
      });
      currentSlices = [];
      curY = 0;
      prevMb = 0;
    };

    const blocks = doc.bodyBlocks;
    for (let i = 0; i < blocks.length; i++) {
      const block = blocks[i];
      const m = measured[i];

      if (block.kind === 'paragraph') {
        if (block.pageBreakBefore && curY > 0) {
          flushPage();
        }

        const effectiveTop = currentSlices.length === 0 ? 0 : Math.max(0, m.marginTop - prevMb);
        let needed = effectiveTop + m.height + m.marginBottom;

        // keepNext: keep heading attached to at least first part of next block
        if (block.keepNext && i + 1 < blocks.length && currentSlices.length > 0) {
          const nextBlock = blocks[i + 1];
          const nextM = measured[i + 1];
          const nextMinH =
            nextBlock.kind === 'table' && nextM.rowHeights && nextM.rowHeights.length > 0
              ? nextM.rowHeights.slice(0, Math.min(2, nextM.rowHeights.length)).reduce((a, b) => a + b, 0)
              : Math.min(nextM.height, 80);
          if (curY + needed + nextMinH > contentHeightPx) {
            flushPage();
            needed = m.height + m.marginBottom;
          }
        }

        if (currentSlices.length > 0 && curY + needed > contentHeightPx) {
          flushPage();
          needed = m.height + m.marginBottom;
        }

        // Ignore trailing completely empty paragraph if it would create an empty trailing page
        const isEmptyTrailing =
          i === blocks.length - 1 &&
          !block.plainText &&
          !block.html.includes('<img') &&
          currentSlices.length === 0 &&
          pages.length > 0;
        if (!isEmptyTrailing) {
          currentSlices.push({ kind: 'paragraph', block });
          curY += currentSlices.length === 1 ? m.height + m.marginBottom : Math.max(0, m.marginTop - prevMb) + m.height + m.marginBottom;
          prevMb = m.marginBottom;
        }

        if (block.hasPageBreakAfter && i < blocks.length - 1) {
          flushPage();
        }
        continue;
      }

      // Table block
      const rowHeights = m.rowHeights || [];
      const tblMarginTop = currentSlices.length === 0 ? 0 : Math.max(0, m.marginTop - prevMb);
      const totalNeeded = tblMarginTop + m.height + m.marginBottom;

      if (currentSlices.length > 0 && curY + totalNeeded <= contentHeightPx) {
        currentSlices.push({
          kind: 'table-slice',
          table: block,
          headerRows: [],
          bodyRows: block.rows,
          isContinuation: false,
        });
        curY += totalNeeded;
        prevMb = m.marginBottom;
        continue;
      }

      // Split table across pages
      let headerEndIdx = 0;
      while (headerEndIdx < block.rows.length && block.rows[headerEndIdx].isHeader) {
        headerEndIdx++;
      }
      // Don't treat ALL rows as header if every row was marked header
      if (headerEndIdx >= block.rows.length) {
        headerEndIdx = 0;
      }
      const headerRows = block.rows.slice(0, headerEndIdx);
      const bodyRows = block.rows.slice(headerEndIdx);

      const headerHeight = headerRows.reduce((acc, r) => acc + (rowHeights[r.rowIndex] ?? 24), 0);
      const firstBodyH = bodyRows.length > 0 ? (rowHeights[bodyRows[0].rowIndex] ?? 24) : 0;

      // If table cannot fit its header + first body row on current page, start fresh page
      if (currentSlices.length > 0 && curY + tblMarginTop + headerHeight + firstBodyH > contentHeightPx) {
        flushPage();
      }

      // Compute rowspan group end indices so we don't slice through a vertical merge if avoidable
      const groupEndRow = new Map<number, number>();
      for (let rIdx = 0; rIdx < bodyRows.length; rIdx++) {
        const row = bodyRows[rIdx];
        let maxSpan = 1;
        for (const c of row.cells) {
          if (!c.hiddenByVMerge && c.rowspan > maxSpan) maxSpan = c.rowspan;
        }
        groupEndRow.set(rIdx, Math.min(bodyRows.length - 1, rIdx + maxSpan - 1));
      }

      let cursor = 0;
      let isCont = false;
      while (cursor < bodyRows.length) {
        const topOffset = currentSlices.length === 0 ? 0 : Math.max(0, m.marginTop - prevMb);
        const avail = contentHeightPx - curY - topOffset - 4;

        // First slice already includes headerRows via bodyRows? No — include headerRows in slice headerRows!
        const sliceRows: TableRowModel[] = [];
        let used = headerHeight;

        while (cursor < bodyRows.length) {
          const endGroup = groupEndRow.get(cursor) ?? cursor;
          let groupH = 0;
          for (let g = cursor; g <= endGroup; g++) {
            groupH += rowHeights[bodyRows[g].rowIndex] ?? 24;
          }

          if (sliceRows.length === 0) {
            // Always place at least one row (or group) on a fresh page so we never infinite loop
            if (used + groupH <= avail || currentSlices.length === 0) {
              if (used + groupH > contentHeightPx && endGroup > cursor) {
                // Group itself exceeds full page: place row-by-row
                sliceRows.push(bodyRows[cursor]);
                used += rowHeights[bodyRows[cursor].rowIndex] ?? 24;
                cursor += 1;
              } else {
                for (let g = cursor; g <= endGroup; g++) {
                  sliceRows.push(bodyRows[g]);
                }
                used += groupH;
                cursor = endGroup + 1;
              }
            } else {
              break;
            }
          } else if (used + groupH <= avail) {
            for (let g = cursor; g <= endGroup; g++) {
              sliceRows.push(bodyRows[g]);
            }
            used += groupH;
            cursor = endGroup + 1;
          } else {
            break;
          }
        }

        if (sliceRows.length === 0) {
          flushPage();
          continue;
        }

        currentSlices.push({
          kind: 'table-slice',
          table: block,
          headerRows,
          bodyRows: sliceRows,
          isContinuation: isCont,
        });
        curY += topOffset + used + m.marginBottom;
        prevMb = m.marginBottom;

        if (cursor < bodyRows.length) {
          isCont = true;
          flushPage();
        }
      }
    }

    if (currentSlices.length > 0 || pages.length === 0) {
      flushPage();
    }

    // Build heading -> displayPageNum map
    const headingPageMap = new Map<string, number>();
    for (const pg of pages) {
      for (const sl of pg.slices) {
        if (sl.kind === 'paragraph') {
          if (!headingPageMap.has(sl.block.pId)) {
            headingPageMap.set(sl.block.pId, pg.displayPageNum);
          }
        }
      }
    }

    return { pages, headingPageMap };
  } finally {
    host.remove();
  }
}
