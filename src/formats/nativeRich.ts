import type { RichDocumentModel } from '../types/document';
import { hangulKey } from '../platform/hangulSession';
import { protectedSource, sourceOrdinal, validOffset } from './nativeText';
import { getDirectParagraphTextNodes } from './inPlaceXml';

export interface RunStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  highlight?: boolean;
  color?: string | null;
  fontSize?: number | null;
  letterSpacing?: number | null;
}
export interface ParagraphAnchor {
  id: string;
  part: string;
  path: number[];
  layoutKey?: string;
  paragraphId?: string;
  text: string;
  cell?: { widthPt?: number; heightPt?: number; row: number; col: number };
  locked?: boolean;
}
export type NativeCommand = {
  target: string;
  revision: string;
  start: number;
  end: number;
  expectedText: string;
} & ({ op: 'replace_range'; text: string } | { op: 'format_range'; style: RunStyle });

export interface BoundaryCommand {
  op: 'split_paragraph' | 'join_paragraph';
  target: string;
  right: string;
  expectedText: string;
  offset: number;
  revision: string;
}
export type SourceOperation = NativeCommand | BoundaryCommand;

export interface NativeRich {
  baseRevision: string;
  revision: string;
  paragraphs: ParagraphAnchor[];
  commands: SourceOperation[];
  originalParagraphs?: ParagraphAnchor[];
  /** Only adapters update this snapshot. An untracked change must never be silently ignored. */
  projection: string;
  unsupported?: string;
}

function hash(seed: number, value: string | Uint8Array) {
  let h = seed;
  for (let i = 0; i < value.length; i++) {
    h = Math.imul(h ^ (typeof value === 'string' ? value.charCodeAt(i) : value[i]), 16777619);
  }
  return (h >>> 0).toString(16).padStart(8, '0');
}

export function revisionOf(bytes: Uint8Array) {
  return bytes.length.toString(36) + '-' + hash(2166136261, bytes);
}

export function nativeDocument(
  bytes: Uint8Array,
  paragraphs: ParagraphAnchor[],
  projection: string,
): NativeRich {
  const revision = revisionOf(bytes);
  return { revision, baseRevision: revision, paragraphs, commands: [], projection };
}

function attr(el: Element | undefined, name: string) {
  return el && Array.from(el.attributes).find((a) => a.localName === name)?.value;
}
function child(el: Element | undefined, name: string) {
  return el && Array.from(el.children).find((c) => c.localName === name);
}
function docxKey(p: Element) {
  const parts: number[] = [];
  for (let el: Element | null = p; el && el.localName !== 'body'; el = el.parentElement) {
    if (['p', 'tbl'].includes(el.localName)) parts.unshift(sourceOrdinal(el, ['p', 'tbl']));
    else if (['tc', 'tr'].includes(el.localName)) parts.unshift(sourceOrdinal(el, [el.localName]));
    else return;
  }
  return parts.join('/');
}

function cellGeometry(tc: Element, docx: boolean) {
  const row = tc.parentElement!;
  const w = child(child(tc, 'tcPr'), 'tcW');
  const size = child(tc, 'cellSz');
  const h = child(child(row, 'trPr'), 'trHeight');
  const widthPt = docx
    ? attr(w, 'type') === 'dxa'
      ? Number(attr(w, 'w')) / 20
      : 0
    : Number(attr(size, 'width')) / 100;
  const heightPt = docx ? Number(attr(h, 'val')) / 20 : Number(attr(size, 'height')) / 100;
  return {
    widthPt: widthPt > 0 ? widthPt : undefined,
    heightPt: heightPt > 0 ? heightPt : undefined,
    row: sourceOrdinal(row, ['tr']),
    col: sourceOrdinal(tc, ['tc']),
  };
}

/** XML paths count element children only. Render paths are separate (no property elements). */
export function anchorParagraph(p: Element, part: string, sectionIndex?: number): ParagraphAnchor {
  const path: number[] = [];
  const docx = sectionIndex === undefined;
  let cell: ParagraphAnchor['cell'];
  for (let el = p; el.parentElement; el = el.parentElement) {
    path.unshift(sourceOrdinal(el));
    if (el.localName === 'tc' && !cell) cell = cellGeometry(el, docx);
  }
  const nodes = getDirectParagraphTextNodes(p, docx ? 'docx' : 'hwpx');
  const locked =
    protectedSource(p) ||
    nodes.some((n) => n.childElementCount > 0) ||
    Array.from(p.children).some(
      (el) =>
        ['r', 'run'].includes(el.localName) &&
        Array.from(el.children).some((c) =>
          ['instrText', 'fldChar', 'tab', 'br', 'cr', 'drawing', 'pic', 'pict', 'tbl'].includes(
            c.localName,
          ),
        ),
    );
  return {
    id: part + '#' + path.join('.'),
    part,
    path,
    cell,
    locked,
    paragraphId: docx ? attr(p, 'paraId') : undefined,
    layoutKey: docx ? docxKey(p) : hangulKey(p, sectionIndex),
    text: nodes.map((n) => n.textContent ?? '').join(''),
  };
}

export function checkStyle(style: RunStyle) {
  if (!style || !Object.keys(style).length) throw Error('서식을 지정하세요.');
  for (const [key, value] of Object.entries(style)) {
    if (key === 'color' && (value === null || (typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value))))
      continue;
    if (key === 'letterSpacing' && (value === null || (typeof value === 'number' && value >= -2 && value <= 10))) continue;
    if (key === 'fontSize' && (value === null || (typeof value === 'number' && value >= 1 && value <= 400)))
      continue;
    if (['bold', 'italic', 'underline', 'strike', 'highlight'].includes(key) && typeof value === 'boolean')
      continue;
    throw Error('지원하지 않는 글자 서식: ' + key);
  }
}

export function checkRange(before: string, command: NativeCommand) {
  const { start, end, expectedText } = command;
  if (
    !validOffset(before, start) ||
    !validOffset(before, end) ||
    end < start ||
    before.slice(start, end) !== expectedText
  )
    throw Error('원문 또는 선택 범위가 다릅니다. 다시 조회하세요.');
  if (command.op === 'format_range') {
    checkStyle(command.style);
    if (start === end) throw Error('서식을 적용할 글자를 선택하세요.');
  } else if (
    typeof command.text !== 'string' ||
    Array.from(command.text).some((c) => c.charCodeAt(0) < 32 || /[\uD800-\uDFFF\uFFFE\uFFFF]/u.test(c))
  ) {
    throw Error('글자 범위에 줄바꿈이나 제어 문자를 넣을 수 없습니다.');
  }
}

export function advanceRevision(revision: string, command: SourceOperation) {
  return hash(2166136261, revision + JSON.stringify(command));
}

/** All UI, CLI, Live Bridge and MCP range operations pass through this guard. */
export function dispatchNative(native: NativeRich, command: NativeCommand, formMode = false): NativeRich {
  if (native.unsupported || command.revision !== native.revision)
    throw Error('문서 버전이 다릅니다. 다시 조회하세요.');
  const index = native.paragraphs.findIndex((p) => p.id === command.target);
  const p = native.paragraphs[index];
  if (!p || p.locked) throw Error('편집할 수 없는 원본 위치입니다.');
  if (formMode && !p.cell) throw Error('양식 작성 중에는 표의 입력 칸만 변경할 수 있습니다.');
  checkRange(p.text, command);
  const paragraphs = native.paragraphs.slice();
  if (command.op === 'replace_range') {
    paragraphs[index] = {
      ...p,
      text: p.text.slice(0, command.start) + command.text + p.text.slice(command.end),
    };
  }
  return {
    ...native,
    paragraphs,
    commands: [...native.commands, command],
    revision: advanceRevision(native.revision, command),
  };
}

export function ensureNative(model: RichDocumentModel) {
  if (!model.native || model.native.projection !== model.html || model.native.unsupported) {
    throw Error('원본과 연결된 문단을 다시 조회하세요.');
  }
  return model.native;
}

/** Splitting a body paragraph shifts subsequent display paths, but never rewrites the source addresses. */
export function changeBoundary(native: NativeRich, cmd: BoundaryCommand): NativeRich {
  const index = native.paragraphs.findIndex((p) => p.id === cmd.target);
  const left = native.paragraphs[index];
  const right = native.paragraphs[index + 1];
  const split = cmd.op === 'split_paragraph';
  if (
    !left?.layoutKey ||
    left.locked ||
    left.cell ||
    cmd.revision !== native.revision ||
    !validOffset(cmd.expectedText, cmd.offset) ||
    (split
      ? left.text !== cmd.expectedText || native.paragraphs.some((p) => p.id === cmd.right)
      : right?.id !== cmd.right ||
        right.locked ||
        right.cell ||
        left.part !== right.part ||
        left.text.length !== cmd.offset ||
        left.text + right.text !== cmd.expectedText)
  ) {
    throw Error('원본 문단 경계를 확인할 수 없습니다.');
  }
  const path = left.layoutKey.split('/');
  const level = path.length - 1;
  const position = Number(path[level]);
  const paragraphs = native.paragraphs.map((p, i) => {
    if (i <= index || p.part !== left.part || !p.layoutKey) return p;
    const steps = p.layoutKey.split('/');
    if (Number(steps[level]) <= position) return p;
    steps[level] = String(Number(steps[level]) + (split ? 1 : -1));
    return { ...p, layoutKey: steps.join('/') };
  });
  paragraphs[index] = { ...left, text: split ? left.text.slice(0, cmd.offset) : cmd.expectedText };
  if (split) {
    path[level] = String(position + 1);
    paragraphs.splice(index + 1, 0, {
      ...left,
      id: cmd.right,
      text: left.text.slice(cmd.offset),
      layoutKey: path.join('/'),
      paragraphId: undefined,
    });
  } else paragraphs.splice(index + 1, 1);
  return {
    ...native,
    paragraphs,
    originalParagraphs: native.originalParagraphs ?? native.paragraphs,
    commands: [...native.commands, cmd],
    revision: advanceRevision(native.revision, cmd),
  };
}
