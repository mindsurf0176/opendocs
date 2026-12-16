export type DocumentFormat =
  | 'markdown'
  | 'text'
  | 'code'
  | 'json'
  | 'yaml'
  | 'docx'
  | 'hwpx'
  | 'hwp'
  | 'xlsx'
  | 'xls'
  | 'csv'
  | 'pptx'
  | 'pdf';

export type EditorKind = 'text' | 'rich' | 'spreadsheet' | 'presentation' | 'pdf';

export interface FormatMetadata {
  format: DocumentFormat;
  label: string;
  shortLabel: string;
  editorKind: EditorKind;
  extensions: string[];
  mimeTypes: string[];
  accentHex: string;
  saveExtension: string;
  /** True if saving natively writes a different target format (e.g. legacy .xls -> .xlsx). */
  saveNotice?: string;
}

// --- Spreadsheet model ---
export type CellNumberFormat =
  | 'general'
  | 'number'
  | 'currency_krw'
  | 'currency_usd'
  | 'percent';

export interface SheetCellStyle {
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
  color?: string;
  bg?: string;
  numFmt?: CellNumberFormat;
}

export interface SheetCell {
  /** Raw input: string, number, or formula starting with '=' */
  raw: string;
  style?: SheetCellStyle;
}

export interface SheetMerge {
  sRow: number;
  sCol: number;
  eRow: number;
  eCol: number;
}

export interface SheetData {
  id: string;
  name: string;
  /** Sparse map keyed by `${row}:${col}` (0-indexed) */
  cells: Record<string, SheetCell>;
  rowCount: number;
  colCount: number;
  colWidths?: Record<number, number>;
  merges?: SheetMerge[];
  freezeTopRow?: boolean;
}

export interface SheetBaselineSnapshot {
  name: string;
  freezeTopRow?: boolean;
  cells: Record<string, { raw: string; styleKey: string }>;
  colWidthsKey: string;
  mergesKey: string;
}

export interface WorkbookModel {
  layoutLocked?: boolean;
  sheets: SheetData[];
  activeSheetIndex: number;
  delimiter?: ',' | '\t';
  /** Original .xlsx bytes retained for lossless in-place XML cell patching */
  originalBytes?: Uint8Array;
  /** Snapshot of parsed workbook state at open/last-save time for surgical cell diffing */
  originalBaseline?: SheetBaselineSnapshot[];
  /** Original OOXML features that model-rebuild cannot preserve */
  preservedFeatures?: string[];
}

// --- Presentation model ---
export type SlideElementType = 'text' | 'shape' | 'image' | 'table';

export interface SlideElement {
  id: string;
  /** Local p:cNvPr/@id on the original slide. Shape and table IDs can overlap. */
  shapeId?: string;
  type: SlideElementType;
  /** Percentages (0..100) relative to slide width/height */
  x: number;
  y: number;
  w: number;
  h: number;
  text?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
  color?: string;
  fill?: string;
  borderColor?: string;
  shapeKind?: 'rect' | 'roundRect' | 'ellipse';
  imageDataUrl?: string;
  tableRows?: string[][];
}

export interface SlideData {
  id: string;
  sourcePath?: string;
  background: string;
  elements: SlideElement[];
  notes: string;
}

export interface PresentationModel {
  layoutLocked?: boolean;
  aspectRatio: '16:9' | '4:3';
  originalAspectRatio?: '16:9' | '4:3';
  originalSlides?: SlideData[];
  /** Addressed edits since the original snapshot. Range offsets are UTF-16, end exclusive. */
  slideTextEdits?: Array<{
    sourcePath: string; shapeId: string; row?: number; col?: number;
    range: { start: number; end: number }; expectedText: string; text: string;
  }>;
  slides: SlideData[];
  activeSlideIndex: number;
  /** Original .pptx bytes retained for lossless in-place XML patching */
  originalBytes?: Uint8Array;
  /** True when originalBytes already holds the latest lossless in-place XML edits */
  inPlaceLayoutPatched?: boolean;
  /** Original OOXML features that model-rebuild cannot preserve */
  preservedFeatures?: string[];
}

// --- PDF model ---
export type PdfAnnotationType = 'text' | 'highlight' | 'draw' | 'note' | 'whiteout' | 'signature';

export interface PdfAnnotation {
  id: string;
  pageId: string;
  type: PdfAnnotationType;
  /** Normalized coordinates 0..1 relative to page width/height */
  x: number;
  y: number;
  w?: number;
  h?: number;
  text?: string;
  fontSize?: number;
  color: string;
  /** Freehand stroke points in normalized 0..1 coordinates */
  points?: Array<{ x: number; y: number }>;
  strokeWidth?: number;
  /** Base64 PNG/JPEG dataURL for signature / stamp annotations */
  imageDataUrl?: string;
}

export interface PdfPageItem {
  id: string;
  /** 0-based index in `sourceBytes` (`-1` means newly inserted blank page) */
  sourceIndex: number;
  /** Additional rotation in degrees (0, 90, 180, 270) */
  rotation: number;
  /** If merged from another PDF, stores its own source bytes */
  externalPdfBytes?: Uint8Array;
}

export interface PdfModel {
  layoutLocked?: boolean;
  original?: ReturnType<typeof import('../formats/pdfOriginal').inspectPdfOriginal>;
  replacements?: Record<string,string>;
  sourceBytes: Uint8Array;
  /** Last saved PDF, separate from the base used by ongoing page/annotation edits. */
  savedPrintBytes?: Uint8Array;
  pages: PdfPageItem[];
  annotations: PdfAnnotation[];
}

// --- Rich document model (DOCX / HWPX / HWP) ---
export interface RichBaselineSnapshot {
  html: string;
  headerText?: string;
  footerText?: string;
}

export interface RichDocumentModel {
  /** Source addresses and ordered operations. HTML is a projection for input and export. */
  native?: import('../formats/nativeRich').NativeRich;
  formMode?: boolean;
  /** Preserve layout on input files. formMode further restricts editing to cells. */
  layoutLocked?: boolean;
  html: string;
  headerText?: string;
  footerText?: string;
  warnings: string[];
  originalFormat: 'docx' | 'hwpx' | 'hwp';
  /** Original archive bytes retained for source-preserving patch saves */
  originalBytes?: Uint8Array;
  /** Snapshot of parsed rich document state at open/last-save time for surgical XML diffing */
  originalBaseline?: RichBaselineSnapshot;
  /** Original OOXML/OWPML features that model-rebuild cannot fully preserve */
  preservedFeatures?: string[];
}

// --- Text/Code/Markdown model ---
export interface TextDocumentModel {
  content: string;
  language: string;
}

export type DocumentPayload =
  | { kind: 'text'; data: TextDocumentModel }
  | { kind: 'rich'; data: RichDocumentModel }
  | { kind: 'spreadsheet'; data: WorkbookModel }
  | { kind: 'presentation'; data: PresentationModel }
  | { kind: 'pdf'; data: PdfModel };

export interface OpenDocument {
  id: string;
  name: string;
  format: DocumentFormat;
  payload: DocumentPayload;
  dirty: boolean;
  updatedAt: number;
  fileSize: number;
  /** Browser FileSystemFileHandle or Tauri native path when available */
  nativeHandle?: unknown;
  nativePath?: string;
  /** Protect an opened original formatted DOCX/HWPX/PPTX from silent model-rebuild overwrite */
  protectOriginalOverwrite?: boolean;
}
