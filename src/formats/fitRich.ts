import type { RichDocumentModel } from '../types/document';
import { dispatchNative, type NativeRich } from './nativeRich';
import { htmlBlocks, inlineContent } from './nativeProjection';

interface Segment {
  target: string;
  start: number;
  end: number;
  text: string;
  fontSize: number;
  letterSpacing: number;
}

// Map only newly typed characters forward through later changes. Adjacent
// labels, pre-existing characters and explicit size choices are never shrunk.
export function fitSegments(model: RichDocumentModel): Segment[] {
  const native = model.native;
  if (!native) return [];
  const edits = new Map<string, Array<[number, number]>>();
  for (const cmd of native.commands) {
    if (!('start' in cmd)) return [];
    if (
      cmd.op === 'format_range' &&
      cmd.style.fontSize === undefined &&
      cmd.style.letterSpacing === undefined
    )
      continue;
    const ranges: Array<[number, number]> = [];
    const inserted = cmd.op === 'replace_range' ? cmd.text.length : 0;
    const delta = cmd.op === 'replace_range' ? inserted - (cmd.end - cmd.start) : 0;
    for (const [a, b] of edits.get(cmd.target) ?? []) {
      if (a < cmd.start) ranges.push([a, Math.min(b, cmd.start)]);
      if (b > cmd.end) ranges.push([Math.max(a, cmd.end) + delta, b + delta]);
    }
    if (inserted) ranges.push([cmd.start, cmd.start + inserted]);
    ranges.sort((a, b) => a[0] - b[0]);
    const merged: typeof ranges = [];
    for (const item of ranges) {
      const previous = merged.at(-1);
      if (previous && item[0] === previous[1]) previous[1] = item[1];
      else merged.push(item);
    }
    edits.set(cmd.target, merged);
  }
  const { blocks } = htmlBlocks(model.html);
  if (blocks.length !== native.paragraphs.length) return [];
  const segments: Segment[] = [];
  for (const [id, ranges] of edits) {
    if (!ranges.length) continue;
    const index = native.paragraphs.findIndex((p) => p.id === id);
    const p = native.paragraphs[index];
    if (!p || blocks[index].textContent !== p.text) return [];
    let cursor = 0;
    let runs;
    try {
      runs = inlineContent(blocks[index]);
    } catch {
      return [];
    }
    for (const run of runs) {
      const stop = cursor + run.text.length;
      for (const [a, b] of ranges) {
        const start = Math.max(a, cursor),
          end = Math.min(b, stop);
        if (start >= end) continue;
        const text = p.text.slice(start, end);
        const fontSize = run.style.fontSize ?? (model.originalFormat === 'docx' ? 11 : 10);
        const letterSpacing = run.style.letterSpacing ?? 0;
        if (fontSize < 7.5 || !text.trim()) continue;
        segments.push({ target: id, start, end, text, fontSize, letterSpacing });
      }
      cursor = stop;
    }
  }
  return segments;
}

// Keep the model/history unmodified. Each attempt is replayed on the same
// input, and only the version that passes a fresh layout check may be saved.
export function* fitCandidates(native: NativeRich, segments: Segment[]) {
  if (!segments.length) return;
  for (const fraction of [1, 0.95, 0.9, 0.8]) {
    let next = native;
    for (const s of segments) {
      const size = Math.max(7.5, Math.floor(s.fontSize * fraction * 2) / 2);
      const spacing = Math.min(s.letterSpacing, -Math.min(1, Math.round(size * 0.05 * 20) / 20));
      const style = {
        ...(size < s.fontSize && fraction < 1 ? { fontSize: size } : {}),
        ...(spacing < s.letterSpacing ? { letterSpacing: spacing } : {}),
      };
      if (!Object.keys(style).length) continue;
      next = dispatchNative(next, {
        op: 'format_range',
        target: s.target,
        start: s.start,
        end: s.end,
        expectedText: s.text,
        revision: next.revision,
        style,
      });
    }
    if (next !== native)
      yield {
        native: next,
        fraction,
        note: fraction === 1 ? '입력 글자 자간 맞춤' : '입력 글자 크기·자간 맞춤',
      };
  }
}
