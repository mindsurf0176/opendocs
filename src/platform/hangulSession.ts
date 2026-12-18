import type { HwpDocument } from '@rhwp/core';
import { sourceOrdinal } from '../formats/nativeText';

type CellStep = { controlIndex: number; cellIndex: number; cellParaIndex: number };

/** A position in the section XML. paragraphIndex always identifies a direct child
 * of the section, even when the text is in a nested table. charOffset uses DOM UTF-16. */
export interface HangulSource {
  sectionIndex: number;
  paragraphIndex: number;
  cellPath: CellStep[];
  charOffset: number;
}

interface Bounds { x: number; y: number; width: number; height: number }
export interface HangulRun extends Bounds {
  text: string;
  source: HangulSource;
  fontFamily?: string;
  fontSize?: number;
  color?: string;
  cell?: Bounds & { row: number; col: number };
}

interface CursorRect {
  pageIndex: number;
  x: number;
  y: number;
  height: number;
  cellOverflowed?: boolean;
}

export function sourceKey({ sectionIndex, paragraphIndex, cellPath }: HangulSource): string {
  return [sectionIndex, paragraphIndex, ...cellPath.flatMap((step) =>
    [step.controlIndex, step.cellIndex, step.cellParaIndex])].join('/');
}

function paragraphIndex(p: Element): number {
  return sourceOrdinal(p, ['p']);
}

/** Index controls in the same scope as rhwp. A leading secPr or colPr changes
 * the table's index. Never guess past an unknown wrapper or drawing. */
function tableControlIndex(p: Element, table: Element): number | undefined {
  let index = 0;
  for (const run of Array.from(p.children)) {
    if (run.localName !== 'run') continue;
    for (const node of Array.from(run.children)) {
      if (node === table) return index;
      if (node.localName === 't') continue;
      if (node.localName === 'ctrl') index += node.childElementCount;
      else if (['secPr', 'tbl', 'pic', 'equation', 'ole', 'line', 'rect', 'ellipse', 'container'].includes(node.localName)) index++;
      else return undefined;
    }
  }
  return undefined;
}

/** Resolve only body paragraphs and table-cell paragraphs, excluding captions,
 * headers, notes, etc. Identical text and empty paragraphs remain distinct. */
export function hangulKey(p: Element, sectionIndex: number): string | undefined {
  const cellPath: CellStep[] = [];
  while (p.localName === 'p' && p.parentElement) {
    const parent = p.parentElement;
    if (parent.localName === 'sec') {
      return sourceKey({ sectionIndex, paragraphIndex: paragraphIndex(p), cellPath, charOffset: 0 });
    }
    const tc = parent.localName === 'subList' ? parent.parentElement : parent;
    const tr = tc?.parentElement;
    const table = tr?.parentElement;
    const host = table?.parentElement?.parentElement;
    if (tc?.localName !== 'tc' || tr?.localName !== 'tr' || table?.localName !== 'tbl' || host?.localName !== 'p') return;
    const controlIndex = tableControlIndex(host, table);
    if (controlIndex == null) return;
    // The engine numbers physical cells, not grid coordinates (merged cells count once).
    let cellIndex = 0;
    for (let row = tr.previousElementSibling; row; row = row.previousElementSibling) {
      if (row.localName === 'tr') cellIndex += Array.from(row.children).filter((c) => c.localName === 'tc').length;
    }
    for (let c = tc.previousElementSibling; c; c = c.previousElementSibling) {
      if (c.localName === 'tc') cellIndex++;
    }
    cellPath.unshift({ controlIndex, cellIndex, cellParaIndex: paragraphIndex(p) });
    p = host;
  }
  return undefined;
}

interface LayoutPosition {
  secIdx: number; paraIdx: number; parentParaIdx?: number; cellPath?: CellStep[];
}
interface PaintedText extends LayoutPosition {
  text: string; x: number; y: number; w: number; h: number; charStart: number;
  fontSize: number; fontFamily: string; textColor: string;
}
interface PaintedControl extends LayoutPosition {
  type: string; controlIdx: number;
  cells?: { cellIdx: number; row: number; col: number; x: number; y: number; w: number; h: number }[];
}

function fromLayout(pos: LayoutPosition, charOffset = 0): HangulSource {
  return { sectionIndex: pos.secIdx, paragraphIndex: pos.parentParaIdx ?? pos.paraIdx,
    cellPath: pos.cellPath ?? [], charOffset };
}

function cellKey(source: HangulSource): string {
  // Strip only the leaf paragraph number. Parent paragraph numbers are part of the path.
  const key = sourceKey(source);
  return key.slice(0, key.lastIndexOf('/'));
}

/** Each rendered revision owns a single WASM document. The SVG, text positions,
 * cursor metrics and table bounds all come from that exact instance. */
export class HangulSession {
  private readonly pages = new Map<number, HangulRun[]>();
  private readonly texts = new Map<string, { text: string; astral: boolean }>();
  private readonly release = () => this.dispose();

  constructor(private doc: HwpDocument | null, private readonly signal?: AbortSignal) {
    if (signal?.aborted) this.dispose();
    else signal?.addEventListener('abort', this.release, { once: true });
  }

  get disposed() { return this.doc === null; }

  dispose() {
    this.signal?.removeEventListener('abort', this.release);
    this.doc?.free();
    this.doc = null;
    this.texts.clear();
    this.pages.clear();
  }

  private paragraph(source: HangulSource) {
    const key = sourceKey(source);
    const cached = this.texts.get(key);
    if (cached !== undefined) return cached;
    const doc = this.doc!;
    const { sectionIndex: sec, paragraphIndex: p, cellPath } = source;
    const path = JSON.stringify(cellPath);
    const text = cellPath.length
      ? doc.getTextInCellByPath(sec, p, path, 0, doc.getCellParagraphLengthByPath(sec, p, path))
      : doc.getTextRange(sec, p, 0, doc.getParagraphLength(sec, p));
    const info = { text, astral: /[\u{10000}-\u{10FFFF}]/u.test(text) };
    // Reconstruct from the live document instead of retaining every visited paragraph.
    if (this.texts.size >= 512) this.texts.delete(this.texts.keys().next().value!);
    this.texts.set(key, info);
    return info;
  }

  /** rhwp counts Unicode scalar values. Browser Range and ProseMirror use UTF-16. */
  private domSource(source: HangulSource): HangulSource {
    if (!source.charOffset) return source;
    const { text, astral } = this.paragraph(source);
    if (!astral) return source;
    let end = source.charOffset;
    for (let i = 0; i < end && i < text.length; i++) {
      if (text.codePointAt(i)! > 0xffff) { end++; i++; }
    }
    return { ...source, charOffset: end };
  }

  hitTest(pageIndex: number, x: number, y: number): HangulSource | null {
    const doc = this.doc;
    if (!doc || !Number.isInteger(pageIndex) || pageIndex < 0 || pageIndex >= doc.pageCount() ||
        !Number.isFinite(x) || !Number.isFinite(y)) return null;
    try {
      const raw = JSON.parse(doc.hitTest(pageIndex, x, y)) as HangulSource & { parentParaIndex?: number };
      const p = raw.parentParaIndex ?? raw.paragraphIndex;
      if (!Number.isInteger(raw.sectionIndex) || !Number.isInteger(p) || p < 0 ||
          p >= doc.getParagraphCount(raw.sectionIndex) || !Number.isInteger(raw.charOffset)) return null;
      return this.domSource({ sectionIndex: raw.sectionIndex, paragraphIndex: p,
        cellPath: raw.cellPath ?? [], charOffset: raw.charOffset });
    } catch { return null; }
  }

  cursorRect(source: HangulSource, pageHint?: number): CursorRect | null {
    if (!this.doc) return null;
    try {
      const { sectionIndex: sec, paragraphIndex: p, cellPath, charOffset } = source;
      const { text, astral } = this.paragraph(source);
      if (!Number.isInteger(charOffset) || charOffset < 0 || charOffset > text.length ||
          (charOffset > 0 && text.codePointAt(charOffset - 1)! > 0xffff)) return null;
      const offset = astral ? Array.from(text.slice(0, charOffset)).length : charOffset;
      const raw = !cellPath.length ? this.doc.getCursorRect(sec, p, offset)
        : pageHint == null ? this.doc.getCursorRectByPath(sec, p, JSON.stringify(cellPath), offset)
          : this.doc.getCursorRectByPathNear(sec, p, JSON.stringify(cellPath), offset, pageHint);
      const rect = JSON.parse(raw) as CursorRect;
      return [rect.pageIndex, rect.x, rect.y, rect.height].every(Number.isFinite) ? rect : null;
    } catch { return null; }
  }

  pageRuns(pageIndex: number): HangulRun[] {
    const doc = this.doc;
    if (!doc || !Number.isInteger(pageIndex) || pageIndex < 0 || pageIndex >= doc.pageCount()) return [];
    const cached = this.pages.get(pageIndex);
    if (cached) return cached;
    const result: HangulRun[] = [];
    try {
      const { controls } = JSON.parse(doc.getPageControlLayout(pageIndex)) as { controls: PaintedControl[] };
      const cells = new Map<string, HangulRun['cell']>();
      for (const control of controls) {
        if (control.type !== 'table') continue;
        const parent = fromLayout(control);
        for (const c of control.cells ?? []) {
          const cellPath = [...parent.cellPath, { controlIndex: control.controlIdx, cellIndex: c.cellIdx, cellParaIndex: 0 }];
          cells.set(cellKey({ ...parent, cellPath }),
            { row: c.row, col: c.col, x: c.x, y: c.y, width: c.w, height: c.h });
        }
      }
      const { runs } = JSON.parse(doc.getPageTextLayout(pageIndex)) as { runs: PaintedText[] };
      for (const run of runs) {
        // 0xffffffff is used for page decorations such as repeated headers.
        if (run.paraIdx === 0xffffffff || run.parentParaIdx === 0xffffffff ||
            (run.parentParaIdx != null && !run.cellPath?.length)) continue;
        const source = this.domSource(fromLayout(run, run.charStart));
        const cell = source.cellPath.length ? cells.get(cellKey(source)) : undefined;
        // Empty editable cells have a text run with an empty string. Keep its
        // insertion line, but don't expose zero-width table host anchors.
        if (!run.text && run.w <= 0) continue;
        result.push({ text: run.text, x: run.x, y: run.y, width: run.w, height: run.h,
          fontSize: run.fontSize, fontFamily: run.fontFamily, color: run.textColor, source, cell });
      }
      if (this.pages.size >= 4) this.pages.delete(this.pages.keys().next().value!);
      this.pages.set(pageIndex, result);
    } catch {
      // A renderer missing source metadata can still display its SVG. Never
      // treat an incomplete set of addresses as a valid editing target.
      return [];
    }
    return result;
  }
}
