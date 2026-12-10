import type JSZip from 'jszip';

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
export const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
export const XML_NS = 'http://www.w3.org/XML/1998/namespace';

export const TWIPS_PER_PX = 15; // 1440 twips/in / 96 px/in = 15
export const EMUS_PER_PX = 9525; // 914400 EMU/in / 96 px/in = 9525

export type WordHighlightName =
  | 'yellow'
  | 'green'
  | 'magenta'
  | 'cyan'
  | 'darkYellow'
  | 'lightGray'
  | 'red'
  | 'blue'
  | 'none';

export const WORD_HIGHLIGHT_MAP: Record<string, string> = {
  yellow: '#fef08a',
  green: '#bbf7d0',
  magenta: '#fbcfe8',
  cyan: '#bae6fd',
  darkYellow: '#fde68a',
  lightGray: '#e2e8f0',
  red: '#fecaca',
  blue: '#bfdbfe',
};

export const CSS_TO_WORD_HIGHLIGHT: Record<string, WordHighlightName> = {
  yellow: 'yellow',
  green: 'green',
  pink: 'magenta',
  magenta: 'magenta',
  blue: 'cyan',
  cyan: 'cyan',
  orange: 'darkYellow',
  darkYellow: 'darkYellow',
  gray: 'lightGray',
  lightGray: 'lightGray',
};

export interface BorderSpec {
  style: string;
  widthPx: number;
  color: string;
}

export interface BordersSet {
  top?: BorderSpec;
  right?: BorderSpec;
  bottom?: BorderSpec;
  left?: BorderSpec;
  insideH?: BorderSpec;
  insideV?: BorderSpec;
}

export interface ResolvedRunStyle {
  fontFamily?: string;
  fontSizePt?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  highlight?: string;
  shading?: string;
  vertAlign?: 'superscript' | 'subscript' | 'baseline';
}

export interface ResolvedParaStyle {
  align?: 'left' | 'center' | 'right' | 'justify';
  spaceBeforePx?: number;
  spaceAfterPx?: number;
  lineHeightCss?: string;
  indentLeftPx?: number;
  indentRightPx?: number;
  firstLinePx?: number;
  shading?: string;
  borders?: BordersSet;
  keepNext?: boolean;
  keepLines?: boolean;
  pageBreakBefore?: boolean;
  outlineLevel?: number;
  numId?: string;
  ilvl?: number;
  defaultRun?: ResolvedRunStyle;
}

export interface SectionLayout {
  pageWidthPx: number;
  pageHeightPx: number;
  marginTopPx: number;
  marginRightPx: number;
  marginBottomPx: number;
  marginLeftPx: number;
  headerTopPx: number;
  footerBottomPx: number;
  startPage: number;
  titlePg: boolean;
  headerDefaultTarget?: string;
  headerFirstTarget?: string;
  footerDefaultTarget?: string;
  footerFirstTarget?: string;
}

export interface ParagraphModel {
  kind: 'paragraph';
  pId: string;
  styleId?: string;
  plainText: string;
  html: string;
  cssStyle: Record<string, string>;
  outlineLevel?: number;
  keepNext: boolean;
  keepLines: boolean;
  pageBreakBefore: boolean;
  hasPageBreakAfter: boolean;
  isListItem: boolean;
  listMarker?: string;
}

export interface TableCellModel {
  colspan: number;
  rowspan: number;
  hiddenByVMerge: boolean;
  widthPx?: number;
  background?: string;
  vAlign?: 'top' | 'middle' | 'bottom';
  paddingCss: string;
  borderCss: {
    top?: string;
    right?: string;
    bottom?: string;
    left?: string;
  };
  blocks: Array<ParagraphModel | TableModel>;
}

export interface TableRowModel {
  rowIndex: number;
  isHeader: boolean;
  cantSplit: boolean;
  minHeightPx?: number;
  cells: TableCellModel[];
}

export interface TableModel {
  kind: 'table';
  tId: string;
  align?: 'left' | 'center' | 'right';
  colWidthsPx: number[];
  totalWidthPx: number;
  rows: TableRowModel[];
}

export type BodyBlock = ParagraphModel | TableModel;

export interface HeadingItem {
  pId: string;
  text: string;
  level: number;
}

export type PageSlice =
  | { kind: 'paragraph'; block: ParagraphModel }
  | {
      kind: 'table-slice';
      table: TableModel;
      headerRows: TableRowModel[];
      bodyRows: TableRowModel[];
      isContinuation: boolean;
    };

export interface PaginatedPage {
  pageIndex: number; // 0-based inside this file
  displayPageNum: number; // startPage + pageIndex
  isFirstPage: boolean;
  slices: PageSlice[];
}

export interface DocxPackage {
  id: string;
  fileName: string;
  fileHandle?: FileSystemFileHandle;
  zip: JSZip;
  documentXml: Document;
  documentRelsXml: Document | null;
  contentTypesXml: Document | null;
  documentRels: Map<string, string>;
  stylesXml: Document | null;
  numberingXml: Document | null;
  settingsXml: Document | null;
  headerFooterDocs: Map<string, Document>; // e.g. "word/footer1.xml" -> XMLDocument
  headerFooterRels: Map<string, Map<string, string>>;
  mediaUrls: Map<string, string>; // e.g. "word/media/image1.png" -> blob URL
  paragraphNodes: Map<string, Element>; // pId -> live <w:p> in documentXml
  paragraphModels: Map<string, ParagraphModel>; // pId -> latest ParagraphModel
  drawingRegistry: Map<string, Element>; // dId -> original <w:r> containing <w:drawing>
  section: SectionLayout;
  bodyBlocks: BodyBlock[];
  headings: HeadingItem[];
  nextNodeCounter: number;
}

export interface BookChapterSummary {
  id: string;
  fileName: string;
  fileHandle?: FileSystemFileHandle;
  file?: File;
  startPage: number;
  pageCount: number | null;
  dirty: boolean;
}
