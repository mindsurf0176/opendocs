// Offsets refer to the original strings joined with one space, including the
// separators PDF.js inserts between words or even individual glyphs.
export interface PdfHit { start: number; end: number }

const graphemes = typeof Intl.Segmenter === 'function'
  ? new Intl.Segmenter(undefined, { granularity: 'grapheme' }) : undefined;

function* clusters(text: string) {
  if (graphemes) {
    for (const item of graphemes.segment(text)) yield item.segment;
  } else {
    for (const [part] of text.matchAll(/(?:[\u1100-\u1112][\u1161-\u1175][\u11a8-\u11c2]?|[가-힣][\u11a8-\u11c2]|.)\p{M}*/gu)) yield part;
  }
}

export function findPdfHits(text: string, query: string): PdfHit[] {
  const fold = (s: string) => s.normalize('NFKC').toLowerCase().replace(/\s+/gu, '');
  const needle = fold(query.replace(/\s+/gu, ''));
  if (!needle) return [];
  // PDF.js may separate even the jamo of one syllable with spaces. Compose
  // after joining, retaining both ends of each original cluster for painting.
  const joined = text.replace(/\s+/gu, '');
  const compact = fold(joined);
  if (!compact.includes(needle)) return [];
  const offsets = new Uint32Array(joined.length);
  let cursor = 0;
  for (const run of text.matchAll(/\S+/gu)) {
    for (let i = 0; i < run[0].length; i++) offsets[cursor++] = run.index! + i;
  }
  let starts = offsets, ends = offsets;
  if (joined.normalize('NFKC') !== joined || compact.length !== joined.length || /\p{M}|\u200d/u.test(joined)) {
    starts = new Uint32Array(compact.length);
    ends = new Uint32Array(compact.length);
    cursor = 0;
    let dest = 0;
    for (const cluster of clusters(joined)) {
      const length = fold(cluster).length;
      starts.fill(offsets[cursor], dest, dest + length);
      ends.fill(offsets[cursor + cluster.length - 1], dest, dest + length);
      cursor += cluster.length;
      dest += length;
    }
  }
  const hits: PdfHit[] = [];
  for (let i = compact.indexOf(needle); i >= 0; i = compact.indexOf(needle, i + needle.length)) {
    const start = starts[i], end = ends[i + needle.length - 1] + 1;
    if (!hits.length || hits[hits.length - 1].end <= start) hits.push({ start, end });
  }
  return hits;
}

export interface SpanHighlightOptions {
  rtl?: boolean | ((index: number) => boolean);
}

export function spanHighlights(
  strings: string[],
  hits: PdfHit[],
  measure?: (index: number, text: string) => number,
  options?: SpanHighlightOptions,
) {
  let offset = 0, next = 0;
  return strings.map((str, index) => {
    const parts: { index: number; left: number; width: number }[] = [];
    const end = offset + str.length;
    while (next < hits.length && hits[next].end <= offset) next++;
    for (let i = next; i < hits.length && hits[i].start < end; i++) {
      const start = Math.max(offset, hits[i].start);
      const length = Math.min(end, hits[i].end) - start;
      if (length && str.trim()) parts.push({ index: i, left: (start-offset)/str.length, width: length/str.length });
    }
    // Calibrate the substring against the PDF run width. Bound prefix work
    // for unusually long runs and dense single-character queries.
    if (measure && parts.length && parts.length * str.length <= 16384) {
      const full = measure(index, str);
      if (full > 0) for (const part of parts) {
        const from = Math.round(part.left * str.length);
        const to = Math.min(str.length, from + Math.round(part.width * str.length));
        const rawLeft = from ? measure(index, str.slice(0, from)) / full : 0;
        const rawRight = to === str.length ? 1 : measure(index, str.slice(0, to)) / full;
        const left = Math.max(0, Math.min(1, rawLeft));
        const right = Math.max(left, Math.min(1, rawRight));
        if (right > left) {
          part.left = left;
          part.width = right - left;
        }
      }
    }
    const isRtl = typeof options?.rtl === 'function' ? options.rtl(index) : Boolean(options?.rtl);
    if (isRtl) {
      for (const part of parts) {
        const right = Math.max(0, Math.min(1, part.left + part.width));
        part.left = Math.max(0, 1 - right);
      }
    }
    offset = end + 1;
    return parts;
  });
}
