/**
 * Unified OpenDocs Layout & Editing Engine Contract
 *
 * Inspired by single-pipeline WYSIWYG engines (canvas-word, Univer, @rhwp/editor, @pptx-editor.dev):
 * ONE coordinate system drives measurement, line-breaking, pagination, hit-testing, caret/selection,
 * IME composition proxy placement, and canvas rendering — zero DOM contentEditable overlay mismatch.
 */

export type EngineTextAlign = 'left' | 'center' | 'right' | 'justify';

export interface EngineTextStyle {
  fontFamily: string;
  /** Font size in CSS pixels at zoom = 1 */
  fontSize: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  backgroundColor?: string;
}

export interface EngineRun {
  id: string;
  text: string;
  style: EngineTextStyle;
}

export interface EngineParagraphBlock {
  kind: 'paragraph';
  id: string;
  headingLevel?: 1 | 2 | 3 | 4;
  align: EngineTextAlign;
  lineHeight: number;
  spaceBefore?: number;
  spaceAfter?: number;
  runs: EngineRun[];
}

export interface EngineTableCell {
  id: string;
  colSpan?: number;
  rowSpan?: number;
  backgroundColor?: string;
  borderColor?: string;
  blocks: EngineParagraphBlock[];
}

export interface EngineTableBlock {
  kind: 'table';
  id: string;
  colWidthsRatio: number[];
  rows: EngineTableCell[][];
}

export type EngineBlock = EngineParagraphBlock | EngineTableBlock;

export interface EnginePageConfig {
  /** Logical page width in px at zoom = 1 (e.g. A4 = 793.7) */
  width: number;
  /** Logical page height in px at zoom = 1 (e.g. A4 = 1122.5) */
  height: number;
  marginTop: number;
  marginRight: number;
  marginBottom: number;
  marginLeft: number;
}

export interface EngineDocument {
  id: string;
  title: string;
  page: EnginePageConfig;
  headerText?: string;
  footerText?: string;
  blocks: EngineBlock[];
}

export interface EngineCaret {
  /** Block ID (paragraph ID, including paragraphs inside table cells) */
  blockId: string;
  /** Character offset in the flattened plain text of that paragraph */
  offset: number;
  /** Hint for line-boundary disambiguation (e.g. Home/End or soft-wrap edge) */
  affinity?: 'upstream' | 'downstream';
}

export interface EngineSelection {
  anchor: EngineCaret;
  focus: EngineCaret;
}

export interface EngineRect {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface LayoutGlyphRun {
  blockId: string;
  runId: string;
  /** Start char offset inside the flattened paragraph text */
  startOffset: number;
  /** End char offset (exclusive) */
  endOffset: number;
  text: string;
  style: EngineTextStyle;
  x: number;
  y: number;
  w: number;
  h: number;
  baselineY: number;
}

export interface LayoutLineBox {
  blockId: string;
  lineIndex: number;
  startOffset: number;
  endOffset: number;
  x: number;
  y: number;
  w: number;
  h: number;
  baselineY: number;
  runs: LayoutGlyphRun[];
}

export interface LayoutTableBorder {
  x: number;
  y: number;
  w: number;
  h: number;
  color: string;
  fill?: string;
}

export interface LayoutPageBox {
  pageIndex: number;
  width: number;
  height: number;
  lines: LayoutLineBox[];
  tableBoxes: LayoutTableBorder[];
  headerText?: string;
  footerText?: string;
}

export interface EngineLayoutResult {
  pages: LayoutPageBox[];
  /** Lookup paragraph plain text by blockId for fast hit-testing & editing */
  paragraphTexts: Record<string, string>;
  /** Ordered list of editable paragraph IDs in document flow */
  paragraphOrder: string[];
}

export type TextMeasureFn = (text: string, style: EngineTextStyle) => number;
