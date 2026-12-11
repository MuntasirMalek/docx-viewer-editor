import React, { memo, useEffect, useLayoutEffect, useMemo, useRef } from 'react';
import { renderHeaderFooterHtml } from '../ooxml/parser';
import {
  DocxPackage,
  PaginatedPage,
  ParagraphModel,
  TableModel,
  TableRowModel,
} from '../ooxml/types';

interface DocParagraphProps {
  block: ParagraphModel;
  editable: boolean;
  docVersion: number;
  onFocusParagraph: (pId: string, el: HTMLElement) => void;
  onBeginParagraphSnapshot: (pId: string) => void;
  onInputParagraph: (pId: string, el: HTMLElement) => void;
  onToggleCheckbox: (pId: string, cbIdx: number) => void;
}

const DocParagraph = memo<DocParagraphProps>(
  ({
    block,
    editable,
    docVersion,
    onFocusParagraph,
    onBeginParagraphSnapshot,
    onInputParagraph,
    onToggleCheckbox,
  }) => {
    const pRef = useRef<HTMLParagraphElement>(null);

    useLayoutEffect(() => {
      const el = pRef.current;
      if (!el) return;
      const marker =
        block.isListItem && block.listMarker
          ? `<span class="docx-list-marker" contenteditable="false">${block.listMarker}</span>`
          : '';
      const targetHtml = `${marker}${block.html || (editable ? '' : '&nbsp;')}`;
      if (document.activeElement !== el) {
        el.innerHTML = targetHtml;
      } else {
        // Still update on explicit structural/undo/checkbox sync
        el.innerHTML = targetHtml;
      }
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [block.pId, docVersion, editable]);

    const handleClick = (e: React.MouseEvent<HTMLParagraphElement>) => {
      const target = e.target as HTMLElement;
      const cb = target.closest('.docx-cb');
      if (cb && pRef.current) {
        e.preventDefault();
        e.stopPropagation();
        const allCbs = Array.from(pRef.current.querySelectorAll('.docx-cb'));
        const idx = allCbs.indexOf(cb);
        if (idx >= 0) {
          onToggleCheckbox(block.pId, idx);
        }
      }
    };

    const handlePaste = (e: React.ClipboardEvent<HTMLParagraphElement>) => {
      if (!editable) return;
      e.preventDefault();
      const text = e.clipboardData.getData('text/plain');
      if (text) {
        document.execCommand('insertText', false, text);
      }
    };

    return (
      <p
        ref={pRef}
        className="docx-p"
        data-pid={block.pId}
        style={block.cssStyle as React.CSSProperties}
        contentEditable={editable}
        suppressContentEditableWarning
        onFocus={(e) => {
          onFocusParagraph(block.pId, e.currentTarget);
          onBeginParagraphSnapshot(block.pId);
        }}
        onInput={(e) => {
          onInputParagraph(block.pId, e.currentTarget);
        }}
        onPaste={handlePaste}
        onClick={handleClick}
      />
    );
  },
);

DocParagraph.displayName = 'DocParagraph';

interface DocTableSliceProps {
  table: TableModel;
  headerRows: TableRowModel[];
  bodyRows: TableRowModel[];
  isContinuation: boolean;
  editable: boolean;
  docVersion: number;
  onFocusParagraph: (pId: string, el: HTMLElement) => void;
  onBeginParagraphSnapshot: (pId: string) => void;
  onInputParagraph: (pId: string, el: HTMLElement) => void;
  onToggleCheckbox: (pId: string, cbIdx: number) => void;
}

const DocTableSlice: React.FC<DocTableSliceProps> = ({
  table,
  headerRows,
  bodyRows,
  isContinuation,
  editable,
  docVersion,
  onFocusParagraph,
  onBeginParagraphSnapshot,
  onInputParagraph,
  onToggleCheckbox,
}) => {
  const alignStyle: React.CSSProperties = {
    width: `${table.totalWidthPx.toFixed(1)}px`,
    ...(table.align === 'center'
      ? { marginLeft: 'auto', marginRight: 'auto' }
      : table.align === 'right'
        ? { marginLeft: 'auto' }
        : {}),
  };

  const renderRow = (row: TableRowModel, isClone: boolean, keyPrefix: string) => (
    <tr
      key={`${keyPrefix}-${row.rowIndex}`}
      className={isClone ? 'is-header-clone' : undefined}
      style={row.minHeightPx ? { minHeight: `${row.minHeightPx.toFixed(1)}px` } : undefined}
    >
      {row.cells
        .filter((c) => !c.hiddenByVMerge)
        .map((cell, cIdx) => {
          const tdStyle: React.CSSProperties = {
            padding: cell.paddingCss,
            backgroundColor: cell.background,
            verticalAlign: cell.vAlign,
            borderTop: cell.borderCss.top,
            borderRight: cell.borderCss.right,
            borderBottom: cell.borderCss.bottom,
            borderLeft: cell.borderCss.left,
          };
          return (
            <td
              key={cIdx}
              colSpan={cell.colspan > 1 ? cell.colspan : undefined}
              rowSpan={cell.rowspan > 1 ? cell.rowspan : undefined}
              style={tdStyle}
            >
              {cell.blocks.map((blk, bIdx) =>
                blk.kind === 'paragraph' ? (
                  <DocParagraph
                    key={`${blk.pId}-${isClone ? 'clone' : 'real'}`}
                    block={blk}
                    editable={editable && !isClone}
                    docVersion={docVersion}
                    onFocusParagraph={onFocusParagraph}
                    onBeginParagraphSnapshot={onBeginParagraphSnapshot}
                    onInputParagraph={onInputParagraph}
                    onToggleCheckbox={onToggleCheckbox}
                  />
                ) : (
                  <DocTableSlice
                    key={`${blk.tId}-${bIdx}`}
                    table={blk}
                    headerRows={[]}
                    bodyRows={blk.rows}
                    isContinuation={false}
                    editable={editable && !isClone}
                    docVersion={docVersion}
                    onFocusParagraph={onFocusParagraph}
                    onBeginParagraphSnapshot={onBeginParagraphSnapshot}
                    onInputParagraph={onInputParagraph}
                    onToggleCheckbox={onToggleCheckbox}
                  />
                ),
              )}
            </td>
          );
        })}
    </tr>
  );

  return (
    <table className="docx-tbl" style={alignStyle}>
      <colgroup>
        {table.colWidthsPx.map((w, i) => (
          <col key={i} style={{ width: `${w.toFixed(1)}px` }} />
        ))}
      </colgroup>
      <tbody>
        {headerRows.map((hr) => renderRow(hr, isContinuation, 'hdr'))}
        {bodyRows.map((br) => renderRow(br, false, 'body'))}
      </tbody>
    </table>
  );
};

interface PageCanvasProps {
  doc: DocxPackage;
  pages: PaginatedPage[];
  zoom: number;
  layoutMode: 'book' | 'scroll';
  activePageNum: number;
  editable: boolean;
  docVersion: number;
  viewportRef: React.RefObject<HTMLDivElement>;
  onVisiblePageChange: (displayPageNum: number) => void;
  onFocusParagraph: (pId: string, el: HTMLElement) => void;
  onBeginParagraphSnapshot: (pId: string) => void;
  onInputParagraph: (pId: string, el: HTMLElement) => void;
  onToggleCheckbox: (pId: string, cbIdx: number) => void;
  onSelectionMouseUp: () => void;
}

export const PageCanvas: React.FC<PageCanvasProps> = ({
  doc,
  pages,
  zoom,
  layoutMode,
  activePageNum,
  editable,
  docVersion,
  viewportRef,
  onVisiblePageChange,
  onFocusParagraph,
  onBeginParagraphSnapshot,
  onInputParagraph,
  onToggleCheckbox,
  onSelectionMouseUp,
}) => {
  const { section } = doc;
  const totalPages = pages.length;

  useEffect(() => {
    if (layoutMode !== 'scroll') return;
    const root = viewportRef.current;
    if (!root || pages.length === 0) return;

    const ratios = new Map<number, number>();
    const io = new IntersectionObserver(
      (entries) => {
        for (const ent of entries) {
          const pg = parseInt((ent.target as HTMLElement).dataset.pageNum || '', 10);
          if (Number.isFinite(pg)) {
            ratios.set(pg, ent.intersectionRatio);
          }
        }
        let bestPage = pages[0].displayPageNum;
        let bestRatio = -1;
        for (const [pg, r] of ratios.entries()) {
          if (r > bestRatio) {
            bestRatio = r;
            bestPage = pg;
          }
        }
        if (bestRatio > 0) {
          onVisiblePageChange(bestPage);
        }
      },
      { root, threshold: [0.05, 0.25, 0.5, 0.75] },
    );

    const slots = root.querySelectorAll('.docx-page-slot');
    slots.forEach((s) => io.observe(s));
    return () => io.disconnect();
  }, [layoutMode, pages, viewportRef, onVisiblePageChange]);

  const headerFirstHtml = useMemo(() => {
    if (!section.titlePg || !section.headerFirstTarget) return '';
    return renderHeaderFooterHtml(
      doc.headerFooterDocs.get(section.headerFirstTarget),
      doc.stylesXml,
      section.startPage,
      totalPages,
    );
  }, [doc, section, totalPages]);

  const headerDefaultBase = useMemo(() => {
    if (!section.headerDefaultTarget) return null;
    return doc.headerFooterDocs.get(section.headerDefaultTarget) || null;
  }, [doc, section]);

  const footerFirstDoc = useMemo(() => {
    if (!section.footerFirstTarget) return null;
    return doc.headerFooterDocs.get(section.footerFirstTarget) || null;
  }, [doc, section]);

  const footerDefaultDoc = useMemo(() => {
    if (!section.footerDefaultTarget) return null;
    return doc.headerFooterDocs.get(section.footerDefaultTarget) || null;
  }, [doc, section]);

  const slotW = Math.round(section.pageWidthPx * zoom);
  const slotH = Math.round(section.pageHeightPx * zoom);
  const bodyW = section.pageWidthPx - section.marginLeftPx - section.marginRightPx;

  return (
    <div
      className={layoutMode === 'book' ? 'book-mode' : 'scroll-mode'}
      onMouseUp={onSelectionMouseUp}
      style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '20px' }}
    >
      {pages.map((page) => {
        const useFirstHf = page.isFirstPage && section.titlePg;
        const headerHtml = useFirstHf
          ? headerFirstHtml
          : headerDefaultBase
            ? renderHeaderFooterHtml(headerDefaultBase, doc.stylesXml, page.displayPageNum, totalPages)
            : '';

        const activeFooterDoc = useFirstHf ? footerFirstDoc : footerDefaultDoc;
        const footerHtml = activeFooterDoc
          ? renderHeaderFooterHtml(activeFooterDoc, doc.stylesXml, page.displayPageNum, totalPages)
          : '';

        const isActiveBookPage = layoutMode === 'book' && page.displayPageNum === activePageNum;

        return (
          <div
            key={`${doc.id}-p-${page.pageIndex}`}
            className={`docx-page-slot${isActiveBookPage ? ' is-active-page' : ''}`}
            data-page-num={page.displayPageNum}
            style={{ width: `${slotW}px`, height: `${slotH}px` }}
          >
            <div
              className="docx-page"
              style={{
                width: `${section.pageWidthPx}px`,
                height: `${section.pageHeightPx}px`,
                transform: `scale(${zoom})`,
              }}
            >
              <div
                className="docx-page-inner"
                style={{
                  paddingTop: `${section.marginTopPx}px`,
                  paddingRight: `${section.marginRightPx}px`,
                  paddingBottom: `${section.marginBottomPx}px`,
                  paddingLeft: `${section.marginLeftPx}px`,
                }}
              >
                {headerHtml && (
                  <div
                    className="docx-page-header"
                    style={{
                      top: `${section.headerTopPx}px`,
                      paddingLeft: `${section.marginLeftPx}px`,
                      paddingRight: `${section.marginRightPx}px`,
                    }}
                    dangerouslySetInnerHTML={{ __html: headerHtml }}
                  />
                )}

                <div className="docx-page-body" style={{ width: `${bodyW}px` }}>
                  {page.slices.map((slice, sIdx) =>
                    slice.kind === 'paragraph' ? (
                      <DocParagraph
                        key={slice.block.pId}
                        block={slice.block}
                        editable={editable}
                        docVersion={docVersion}
                        onFocusParagraph={onFocusParagraph}
                        onBeginParagraphSnapshot={onBeginParagraphSnapshot}
                        onInputParagraph={onInputParagraph}
                        onToggleCheckbox={onToggleCheckbox}
                      />
                    ) : (
                      <DocTableSlice
                        key={`${slice.table.tId}-s-${sIdx}`}
                        table={slice.table}
                        headerRows={slice.headerRows}
                        bodyRows={slice.bodyRows}
                        isContinuation={slice.isContinuation}
                        editable={editable}
                        docVersion={docVersion}
                        onFocusParagraph={onFocusParagraph}
                        onBeginParagraphSnapshot={onBeginParagraphSnapshot}
                        onInputParagraph={onInputParagraph}
                        onToggleCheckbox={onToggleCheckbox}
                      />
                    ),
                  )}
                </div>

                {footerHtml && (
                  <div
                    className="docx-page-footer"
                    style={{
                      bottom: `${section.footerBottomPx}px`,
                      paddingLeft: `${section.marginLeftPx}px`,
                      paddingRight: `${section.marginRightPx}px`,
                    }}
                    dangerouslySetInnerHTML={{ __html: footerHtml }}
                  />
                )}
              </div>
            </div>
          </div>
        );
      })}
    </div>
  );
};
