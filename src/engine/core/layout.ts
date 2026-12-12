import type { EngineDocument, EngineLayoutResult, EngineParagraphBlock, EngineTextStyle, LayoutLineBox, LayoutPageBox, TextMeasureFn } from '../types';

export function createDefaultTextMeasure(): TextMeasureFn {
  let context: OffscreenCanvasRenderingContext2D | CanvasRenderingContext2D | null = null;
  try {
    if (typeof OffscreenCanvas !== 'undefined') context = new OffscreenCanvas(1, 1).getContext('2d');
    else if (typeof document !== 'undefined' && !/jsdom/i.test(globalThis.navigator?.userAgent ?? '')) context = document.createElement('canvas').getContext('2d');
  } catch { /* Headless environments use deterministic metrics. */ }
  return (text, style) => {
    if (context) {
      context.font = `${style.italic ? 'italic ' : ''}${style.bold ? 'bold ' : ''}${style.fontSize}px ${style.fontFamily}`;
      return context.measureText(text).width;
    }
    return Array.from(text).reduce((w, ch) => w + style.fontSize * (/\s/u.test(ch) ? 0.3 : /[\u1100-\u11ff\u2e80-\ua4cf\uac00-\ud7af\uf900-\ufaff\uff01-\uff60]|\p{Extended_Pictographic}/u.test(ch) ? 0.96 : 0.56), 0);
  };
}

const fallbackStyle: EngineTextStyle = { fontFamily: 'sans-serif', fontSize: 16 };

/** Offsets are UTF-16 offsets, matching JS string slicing and editor commands. */
function paragraphLines(p: EngineParagraphBlock, x: number, width: number, measure: TextMeasureFn): LayoutLineBox[] {
  const text = p.runs.map(r => r.text).join('');
  const spans = p.runs.map((run, index) => ({ run, start: p.runs.slice(0, index).reduce((n, r) => n + r.text.length, 0) }));
  const styleAt = (offset: number) => spans.find(s => offset >= s.start && offset < s.start + s.run.text.length)?.run.style ?? p.runs.at(-1)?.style ?? fallbackStyle;
  const widthOf = (start: number, end: number) => spans.reduce((n, { run, start: rs }) => n + measure(text.slice(Math.max(start, rs), Math.min(end, rs + run.text.length)), run.style) * (Math.min(end, rs + run.text.length) > Math.max(start, rs) ? 1 : 0), 0);
  const lines: LayoutLineBox[] = [];
  let start = 0;
  do {
    let end = start;
    let wordBreak = start;
    while (end < text.length && text[end] !== '\n') {
      const ch = String.fromCodePoint(text.codePointAt(end)!);
      const next = end + ch.length;
      if (widthOf(start, next) > width && end > start) {
        if (wordBreak > start && /[A-Za-z0-9]/.test(ch)) end = wordBreak;
        break;
      }
      end = next;
      if (/\s|[^\x00-\x7f]/u.test(ch)) wordBreak = end;
    }
    const fontSize = Math.max(styleAt(start).fontSize, ...spans.filter(s => s.start < end && s.start + s.run.text.length > start).map(s => s.run.style.fontSize));
    const h = Math.max(fontSize, fontSize * (p.lineHeight > 0 ? p.lineHeight : 1.4));
    const w = widthOf(start, end);
    const lx = x + (p.align === 'center' ? (width - w) / 2 : p.align === 'right' ? width - w : 0);
    const line: LayoutLineBox = { blockId: p.id, lineIndex: lines.length, startOffset: start, endOffset: end, x: lx, y: 0, w, h, baselineY: fontSize, runs: [] };
    let rx = lx;
    for (const { run, start: rs } of spans) {
      const a = Math.max(start, rs), b = Math.min(end, rs + run.text.length);
      if (b <= a) continue;
      const part = text.slice(a, b), rw = measure(part, run.style);
      line.runs.push({ blockId: p.id, runId: run.id, startOffset: a, endOffset: b, text: part, style: run.style, x: rx, y: 0, w: rw, h, baselineY: fontSize });
      rx += rw;
    }
    lines.push(line);
    start = end + (text[end] === '\n' ? 1 : 0);
    if (end === text.length) break;
  } while (start <= text.length);
  return lines;
}

export function layoutDocument(doc: EngineDocument, measure = createDefaultTextMeasure()): EngineLayoutResult {
  const { width, height, marginTop, marginBottom, marginLeft, marginRight } = doc.page;
  const contentWidth = width - marginLeft - marginRight, bottom = height - marginBottom;
  if (contentWidth <= 0 || bottom <= marginTop) throw new RangeError('Page margins must leave a positive content area');
  const result: EngineLayoutResult = { pages: [], paragraphTexts: {}, paragraphOrder: [] };
  let page!: LayoutPageBox;
  let y = marginTop;
  const newPage = () => {
    page = { pageIndex: result.pages.length, width, height, lines: [], tableBoxes: [], headerText: doc.headerText, footerText: doc.footerText };
    result.pages.push(page); y = marginTop;
  };
  newPage();
  const register = (p: EngineParagraphBlock) => { result.paragraphOrder.push(p.id); result.paragraphTexts[p.id] = p.runs.map(r => r.text).join(''); };
  const place = (line: LayoutLineBox, at: number) => {
    line.y = at; line.baselineY += at;
    line.runs.forEach(r => { r.y = at; r.baselineY += at; });
    page.lines.push(line);
  };
  for (const block of doc.blocks) {
    if (block.kind === 'paragraph') {
      register(block); y += Math.max(0, block.spaceBefore ?? 0);
      for (const line of paragraphLines(block, marginLeft, contentWidth, measure)) {
        if (line.h > bottom - marginTop) throw new RangeError('A text line is taller than the page content area');
        if (y + line.h > bottom) newPage();
        place(line, y); y += line.h;
      }
      y += Math.max(0, block.spaceAfter ?? 0);
    } else {
      const ratios = block.colWidthsRatio.length ? block.colWidthsRatio : Array.from({ length: Math.max(1, ...block.rows.map(row => row.reduce((n, c) => n + (c.colSpan ?? 1), 0))) }, () => 1);
      const total = ratios.reduce((n, r) => n + Math.max(0, r), 0) || ratios.length;
      const widths = ratios.map(r => contentWidth * (total === ratios.length && ratios.every(v => v <= 0) ? 1 : Math.max(0, r)) / total);
      const padding = Math.min(6, contentWidth / (ratios.length * 8));
      for (const row of block.rows) {
        let col = 0;
        const cells = row.map(cell => {
          const x = marginLeft + widths.slice(0, col).reduce((a, b) => a + b, 0);
          const span = Math.max(1, cell.colSpan ?? 1);
          const w = widths.slice(col, col + span).reduce((a, b) => a + b, 0); col += span;
          const lines = cell.blocks.flatMap(p => { register(p); return paragraphLines(p, x + padding, Math.max(1, w - padding * 2), measure); });
          return { cell, x, w, lines, next: 0 };
        });
        const rowHeight = Math.max(padding * 2, ...cells.map(c => c.lines.reduce((n, l) => n + l.h, padding * 2)));
        if (rowHeight <= bottom - marginTop && y + rowHeight > bottom) newPage();
        do {
          if (bottom - y < padding * 2 + Math.max(0, ...cells.map(c => c.lines[c.next]?.h ?? 0))) {
            if (y === marginTop) throw new RangeError('A table line is taller than the page content area');
            newPage();
          }
          const top = y;
          let used = padding * 2;
          for (const c of cells) {
            let cy = top + padding;
            while (c.next < c.lines.length && cy + c.lines[c.next].h + padding <= bottom) {
              const line = c.lines[c.next++]; place(line, cy); cy += line.h;
            }
            used = Math.max(used, cy - top + padding);
          }
          for (const c of cells) page.tableBoxes.push({ x: c.x, y: top, w: c.w, h: used, color: c.cell.borderColor ?? '#000000', fill: c.cell.backgroundColor });
          y += used;
          if (cells.some(c => c.next < c.lines.length)) newPage();
        } while (cells.some(c => c.next < c.lines.length));
      }
    }
  }
  return result;
}
