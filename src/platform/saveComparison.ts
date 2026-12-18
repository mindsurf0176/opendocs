import { getFormatMeta } from '../formats/registry';
import { t } from '../i18n';
import type { DocumentFormat } from '../types/document';
import type { Issue, Progress } from './proofDocument';
import type { PageResult } from './proofLayout';

export type FileSnapshot = { name: string; format: DocumentFormat; bytes: Uint8Array };
export type ProofTarget = { page?: number; sourceId?: string; sheet?: number; cell?: string; slide?: number; query?: string };
export type SaveChange = { location: string; before?: string; after?: string; target?: ProofTarget };
export type ComparisonResult =
  | { state: 'missing' | 'limit' | 'unsupported' | 'failed' | 'identical' | 'cancelled' }
  | { state: 'compared'; changes: SaveChange[]; count: number; structure?: { changes: SaveChange[]; count: number };
      pages?: PageResult[]; issues?: Issue[]; hasBaseline?: boolean; identical?: boolean };

// Compatibility threshold: larger inputs are checked incrementally.
export const MAX_COMPARE_BYTES = 8 * 1024 * 1024;
export const MAX_SNAPSHOT_BYTES = 64 * 1024 * 1024;
const pause = () => new Promise(resolve => setTimeout(resolve, 0));

async function sameBytes(a: Uint8Array, b: Uint8Array, signal: AbortSignal) {
  if (a.length !== b.length) return false;
  if (a === b) return true;
  for (let i = 0; i < a.length; i++) {
    if (i && !(i % 1048576)) { await pause(); signal.throwIfAborted(); }
    if (a[i] !== b[i]) return false;
  }
  return true;
}

function* lines(bytes: Uint8Array) {
  let start = 0;
  for (let i = 0; i < bytes.length; i++) {
    if (bytes[i] !== 10 && bytes[i] !== 13) continue;
    yield bytes.subarray(start, i);
    if (bytes[i] === 13 && bytes[i + 1] === 10) i++;
    start = i + 1;
  }
  yield bytes.subarray(start);
}

async function compareLines(a: Uint8Array, b: Uint8Array, signal: AbortSignal): Promise<ComparisonResult> {
  const left = lines(a), right = lines(b);
  const decoder = new TextDecoder();
  const changes: SaveChange[] = [];
  let count = 0, line = 0, retained = 0;
  while (true) {
    if (++line % 4096 === 0) { await pause(); signal.throwIfAborted(); }
    const x = left.next().value, y = right.next().value;
    if (!x && !y) break;
    if (x && y && await sameBytes(x, y, signal)) continue;
    count++;
    if (changes.length >= 80) continue;
    retained += (x?.length ?? 0) + (y?.length ?? 0);
    if (retained > 2_000_000) {
      if (x?.includes(0) || y?.includes(0)) return { state: 'limit' };
      let i = 0;
      while (x && y && i < x.length && x[i] === y[i]) i++;
      const sample = (v: Uint8Array | void) => v ? decoder.decode(v.subarray(Math.max(i - 60, 0), i + 180)) : undefined;
      changes.push({ location: t('줄 ', 'Line ') + line + t(' · 일부만 표시', ' · excerpt'), before: sample(x), after: sample(y) });
    } else {
      const after = y ? decoder.decode(y) : undefined;
      changes.push({ location: t('줄 ', 'Line ') + line, before: x ? decoder.decode(x) : undefined, after, target: after ? { query: after.slice(0, 60) } : undefined });
    }
  }
  return { state: 'compared', changes, count };
}

export async function compareSaveBytes(before: FileSnapshot | undefined, after: FileSnapshot, signal = new AbortController().signal,
  progress: Progress = () => {}, inspectCurrent = false): Promise<ComparisonResult> {
  if (!before && !inspectCurrent) return { state: 'missing' };
  if (before && getFormatMeta(before.format).editorKind !== getFormatMeta(after.format).editorKind) return { state: 'unsupported' };
  try {
    signal.throwIfAborted();
    progress(t('파일 바이트 대조', 'Comparing bytes'));
    const identical = !!before && await sameBytes(before.bytes, after.bytes, signal);
    if (identical && !inspectCurrent) return { state: 'identical' };
    if (getFormatMeta(after.format).editorKind === 'text') {
      if (!before) return { state: 'missing' };
      if (identical) return { state: 'identical' };
      return await compareLines(before.bytes, after.bytes, signal);
    }
    const { proofDocument } = await import('./proofDocument');
    signal.throwIfAborted();
    const result = await proofDocument(before, after, signal, progress, identical);
    signal.throwIfAborted();
    if (result.pages.length && !identical && before) {
      const { layoutWarnings } = await import('./layoutSignals');
      result.issues.unshift(...layoutWarnings(result.pages));
    }
    return result;
  } catch (error) {
    if (signal.aborted) return { state: 'cancelled' };
    const { TooLarge } = await import('./proofPackage');
    return { state: error instanceof TooLarge ? 'limit' : 'failed' };
  }
}

// Show context around the actual edit even when it is deep in a long paragraph.
export function highlightChange({ before = '', after = '' }: SaveChange) {
  let start = 0;
  let end = 0;
  while (start < before.length && before[start] === after[start]) start++;
  while (end < Math.min(before.length, after.length) - start && before.at(-1 - end) === after.at(-1 - end)) end++;
  if (/[\uD800-\uDBFF]/.test(before[start - 1] ?? '')) start--;
  if (end && /[\uDC00-\uDFFF]/.test(before.at(-end) ?? '')) end--;
  const part = (value: string) => {
    const stop = value.length - end;
    const delta = value.slice(start, stop);
    return {
      prefix: (start > 55 ? '…' : '') + value.slice(Math.max(0, start - 55), start),
      delta: delta.length > 240 ? delta.slice(0, 120) + '…' + delta.slice(-120) : delta,
      suffix: value.slice(stop, stop + 55) + (end > 55 ? '…' : ''),
    };
  };
  return [part(before), part(after)];
}
