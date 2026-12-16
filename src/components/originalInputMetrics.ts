/** Browser caret offsets and renderer offsets are UTF-16; user-visible letters
 * can span several code units (Hangul jamo, emoji and combining accents). */
export function letterEdges(text: string): number[] {
  const segmenter = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
  return [...Array.from(segmenter.segment(text), part => part.index), text.length];
}

export function nearestLetterEdge(text: string, offset: number) {
  return letterEdges(text).reduce((best, edge) =>
    Math.abs(edge - offset) < Math.abs(best - offset) ? edge : best, 0);
}

let canvas: HTMLCanvasElement | undefined;
/** Native advances include proportional Latin glyphs and Hangul clusters. Use
 * renderer width to account for document tracking, retaining grapheme edges. */
export function measuredPaintEdges(run: { text: string; width: number; fontSize?: number; fontFamily?: string }) {
  if (!run.text || !run.fontSize || typeof CanvasRenderingContext2D === 'undefined') return;
  canvas ??= document.createElement('canvas');
  const context = canvas.getContext('2d');
  if (!context) return;
  context.font = `${run.fontSize}px ${run.fontFamily || 'sans-serif'}`;
  const measured = context.measureText(run.text).width;
  if (!measured) return;
  const edges = letterEdges(run.text);
  const tracking = (run.width - measured) / Math.max(1, edges.length - 1);
  // A different font or synthetic bold cannot be repaired with huge tracking.
  if (Math.abs(tracking) > run.fontSize * 0.3) return;
  return { tracking, edges: edges.map((offset, index) => ({ offset,
    x: context.measureText(run.text.slice(0, offset)).width + index * tracking })) };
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
