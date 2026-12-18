const segmenter = typeof Intl.Segmenter === 'function' ? new Intl.Segmenter(undefined, { granularity: 'grapheme' }) : null;
/** Browser caret offsets and renderer offsets are UTF-16; user-visible letters
 * can span several code units (Hangul jamo, emoji and combining accents). */
export function letterEdges(text: string): number[] {
  if (segmenter) return [...Array.from(segmenter.segment(text), part => part.index), text.length];
  // Older WebViews. Keep decomposed Hangul and common emoji sequences together.
  const groups = /\p{Regional_Indicator}{2}|(?:[\u1100-\u115f]+[\u1160-\u11a7]+[\u11a8-\u11ff]*|.)(?:\p{Mark}|\p{Emoji_Modifier}|\u200d.)*/gsu;
  return [...Array.from(text.matchAll(groups), match => match.index!), text.length];
}

export function nearestLetterEdge(text: string, offset: number) {
  return letterEdges(text).reduce((best, edge) =>
    Math.abs(edge - offset) < Math.abs(best - offset) ? edge : best, 0);
}

let canvas: HTMLCanvasElement | undefined;
/** Native advances include proportional Latin glyphs and Hangul clusters. Use
 * renderer width to account for document tracking, retaining grapheme edges. */
export function measuredPaintEdges(run: { text: string; width: number; fontSize?: number; fontFamily?: string;
  fontWeight?: string; fontStyle?: string }) {
  if (!run.text || !run.fontSize || !(run.width > 0) || typeof CanvasRenderingContext2D === 'undefined') return;
  canvas ??= document.createElement('canvas');
  const context = canvas.getContext('2d');
  if (!context) return;
  // Invalid or unavailable author declarations must not inherit the previous run.
  context.font = run.fontSize + 'px sans-serif';
  context.font = [run.fontStyle, run.fontWeight, run.fontSize + 'px', run.fontFamily || 'sans-serif'].filter(Boolean).join(' ');
  const measured = context.measureText(run.text).width;
  if (!measured) return;
  const edges = letterEdges(run.text);
  const tracking = (run.width - measured) / Math.max(1, edges.length - 1);
  // A different font or synthetic bold cannot be repaired with huge tracking.
  if (Math.abs(tracking) > run.fontSize * 0.3) return;
  // Bound shaping work on long lines while retaining kerning in each fragment.
  // Negative tracking must never reverse the order of two logical edges.
  let start = 0, base = 0, previous = 0;
  const positions = edges.map((offset, i) => {
    const x = base + context.measureText(run.text.slice(start, offset)).width;
    if (i && i % 64 === 0) { base = x; start = offset; }
    return { offset, x };
  });
  const total = positions[positions.length - 1].x;
  if (!total) return;
  positions.forEach((edge, i) => {
    previous = edge.x = Math.max(previous, Math.min(run.width, edge.x * measured / total + i * tracking));
  });
  positions[positions.length - 1].x = run.width;
  return { tracking, edges: positions };
}

/** Use the distance between painted baselines rather than glyph box height.
 * Mixed-font fragments on the same line must not create a tiny line height. */
export function paintedLineMetrics(runs: readonly { y: number; height: number; x: number; width: number }[]) {
  const lines: { y: number; height: number; right: number }[] = [];
  for (const run of [...runs].sort((a, b) => a.y - b.y)) {
    const line = lines.find(line => Math.abs(line.y - run.y) < Math.min(line.height, run.height) * 0.45);
    if (line) {
      line.height = Math.max(line.height, run.height);
      line.right = Math.max(line.right, run.x + run.width);
    } else lines.push({ y: run.y, height: run.height, right: run.x + run.width });
  }
  const gaps = lines.slice(1).map((line, i) => line.y - lines[i].y).filter(gap => gap > 0).sort((a, b) => a - b);
  return { count: lines.length, lineHeight: gaps.length ? gaps[Math.floor(gaps.length / 2)] : lines[0]?.height,
    right: Math.max(0, ...lines.map(line => line.right)) };
}

export function readLayoutText(node: Node): string {
  if (node.nodeType === Node.TEXT_NODE) return node.textContent ?? '';
  if (node.nodeName === 'BR') return (node as HTMLElement).dataset.layoutFiller ? '' : '\n';
  if (/^(DIV|P)$/.test(node.nodeName) && node.childNodes.length === 1 && node.firstChild?.nodeName === 'BR') return '';
  // Mobile WebKit uses DIV/P wrappers for insertParagraph. Soft line wrappers
  // are spans, so these breaks describe actual user input only.
  return Array.from(node.childNodes).map((child, index) => {
    const block = /^(DIV|P)$/.test(child.nodeName);
    const previous = node.childNodes[index - 1];
    const separator = index > 0 && (block || /^(DIV|P)$/.test(previous.nodeName)) ? '\n' : '';
    return separator + readLayoutText(child);
  }).join('');
}

/** Range.toString() omits BR and WebKit block boundaries. */
export function layoutTextOffset(element: HTMLElement, node: Node, end: number) {
  const range = document.createRange();
  range.selectNodeContents(element);
  range.setEnd(node, end);
  return readLayoutText(range.cloneContents()).length;
}
