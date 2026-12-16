import type { RichDocumentModel } from '../types/document';
import {
  dispatchNative,
  ensureNative,
  type NativeCommand,
  type NativeRich,
  type RunStyle,
} from './nativeRich';
import { textChange } from './nativeText';

export interface Inline {
  text: string;
  style: RunStyle;
}
export const selector = 'p,h1,h2,h3,h4,h5,h6,pre,blockquote:not(:has(p))';
export function htmlBlocks(html: string) {
  const dom = new DOMParser().parseFromString(html, 'text/html');
  const blocks = Array.from(dom.body.querySelectorAll(selector));
  return { dom, blocks };
}

export function colorHex(color: string) {
  if (color.startsWith('#')) return color.toUpperCase();
  const rgb = color.match(/^rgb\((\d+),\s*(\d+),\s*(\d+)\)$/);
  if (rgb)
    return (
      '#' +
      rgb
        .slice(1)
        .map((n) => Number(n).toString(16).padStart(2, '0'))
        .join('')
        .toUpperCase()
    );
  throw Error('지원하지 않는 색상입니다.');
}
export function sizePt(val: string) {
  const n = parseFloat(val);
  if (val.endsWith('px')) return n * 0.75;
  if (val.endsWith('pt')) return n;
  throw Error('지원하지 않는 글자 크기입니다.');
}

export function inlineContent(el: Element, style: RunStyle = {}): Inline[] {
  const pieces: Inline[] = [];
  for (const node of el.childNodes) {
    if (node.nodeType === 3) {
      pieces.push({ text: node.textContent ?? '', style });
      continue;
    }
    if (node.nodeType !== 1) continue;
    const tag = node as HTMLElement;
    const next = { ...style };
    switch (tag.localName) {
      case 'b':
      case 'strong':
        next.bold = true;
        break;
      case 'i':
      case 'em':
        next.italic = true;
        break;
      case 'u':
        next.underline = true;
        break;
      case 'strike':
      case 's':
        next.strike = true;
        break;
      case 'mark':
        next.highlight = true;
        break;
      case 'span':
        if (tag.style.color) next.color = colorHex(tag.style.color);
        if (tag.style.letterSpacing && tag.style.letterSpacing !== 'normal') next.letterSpacing = sizePt(tag.style.letterSpacing);
        if (tag.style.fontSize) next.fontSize = sizePt(tag.style.fontSize);
        break;
      default:
        throw Error('지원하지 않는 문단 요소입니다.');
    }
    pieces.push(...inlineContent(tag, next));
  }
  return pieces;
}

function slice(runs: Inline[], start: number, end = Infinity): Inline[] {
  let cursor = 0;
  const result: Inline[] = [];
  for (const run of runs) {
    const from = cursor;
    cursor += run.text.length;
    if (cursor <= start || from >= end) continue;
    const text = run.text.slice(Math.max(0, start - from), end - from);
    if (text) result.push({ text, style: run.style });
  }
  return result;
}

function applyInline(runs: Inline[], cmd: NativeCommand) {
  const left = slice(runs, 0, cmd.start),
    right = slice(runs, cmd.end);
  const middle = slice(runs, cmd.start, cmd.end);
  if (cmd.op === 'format_range') {
    return [...left, ...middle.map((r) => ({ ...r, style: { ...r.style, ...cmd.style } })), ...right];
  }
  const style = middle[0]?.style ?? left.at(-1)?.style ?? right[0]?.style ?? {};
  return [...left, ...(cmd.text ? [{ text: cmd.text, style }] : []), ...right];
}

function toDom(el: Element, runs: Inline[]) {
  const doc = el.ownerDocument;
  el.replaceChildren();
  for (const { text, style } of runs) {
    let node: Node = doc.createTextNode(text);
    const wrap = (tag: string) => {
      const parent = doc.createElement(tag);
      parent.append(node);
      node = parent;
      return parent;
    };
    if (style.color || style.fontSize || style.letterSpacing) {
      const span = wrap('span');
      if (style.color) span.style.color = style.color;
      if (style.letterSpacing) span.style.letterSpacing = style.letterSpacing + 'pt';
      if (style.fontSize) span.style.fontSize = style.fontSize + 'pt';
    }
    if (style.highlight) wrap('mark');
    if (style.strike) wrap('s');
    if (style.underline) wrap('u');
    if (style.italic) wrap('em');
    if (style.bold) wrap('strong');
    el.append(node);
  }
}

/** Update the input projection for non-GUI edits. No HTML goes into the XML writer. */
export function applyRange(model: RichDocumentModel, cmd: NativeCommand): RichDocumentModel {
  const current = ensureNative(model);
  const next = dispatchNative(current, cmd, model.formMode);
  const index = current.paragraphs.findIndex((p) => p.id === cmd.target);
  const { dom, blocks } = htmlBlocks(model.html);
  const el = blocks[index];
  if (blocks.length !== current.paragraphs.length || el?.textContent !== current.paragraphs[index].text) {
    throw Error('문단과 원본 주소가 일치하지 않습니다.');
  }
  toDom(el, applyInline(inlineContent(el), cmd));
  const html = dom.body.innerHTML;
  return { ...model, native: { ...next, projection: html }, html };
}

const keys = ['bold', 'italic', 'underline', 'strike', 'highlight', 'color', 'fontSize','letterSpacing'] as const;
export function recordParagraph(
  native: NativeRich,
  index: number,
  before: Inline[],
  after: Inline[],
  formMode = false,
  exact?: { start: number; end: number; text: string },
): NativeRich {
  const p = native.paragraphs[index];
  const text = before.map((r) => r.text).join('');
  const value = after.map((r) => r.text).join('');
  if (!p || text !== p.text) throw Error('표시한 문단과 원문이 다릅니다.');
  if (text !== value) {
    const change = exact ?? textChange(text, value);
    if (text.slice(0, change.start) + change.text + text.slice(change.end) !== value)
      throw Error('입력 범위가 달라졌습니다.');
    const op: NativeCommand = {
      op: 'replace_range',
      target: p.id,
      revision: native.revision,
      ...change,
      expectedText: text.slice(change.start, change.end),
    };
    native = dispatchNative(native, op, formMode);
    before = applyInline(before, op);
  }
  let start = 0,
    i = 0,
    j = 0,
    a = 0,
    b = 0;
  while (start < value.length) {
    const prev = before[i],
      curr = after[j];
    const end = start + Math.min(prev.text.length - a, curr.text.length - b);
    const style: RunStyle = {};
    for (const key of keys) {
      const off = key === 'fontSize' || key === 'letterSpacing' || key === 'color' ? null : false;
      if ((prev.style[key] ?? off) !== (curr.style[key] ?? off))
        Object.assign(style, { [key]: curr.style[key] ?? off });
    }
    if (Object.keys(style).length)
      native = dispatchNative(
        native,
        {
          op: 'format_range',
          target: p.id,
          revision: native.revision,
          start,
          end,
          expectedText: value.slice(start, end),
          style,
        },
        formMode,
      );
    a += end - start;
    b += end - start;
    if (a === prev.text.length) {
      i++;
      a = 0;
    }
    if (b === curr.text.length) {
      j++;
      b = 0;
    }
    start = end;
  }
  return native;
}

/** Compatibility adapter for callers that still submit a whole HTML projection. */
export function importProjection(model: RichDocumentModel): NativeRich | null {
  let native = model.native!;
  const before = htmlBlocks(native.projection),
    after = htmlBlocks(model.html);
  if (before.blocks.length !== after.blocks.length || after.blocks.length !== native.paragraphs.length)
    return null;
  if (after.dom.querySelector('br')) return null;
  for (let i = 0; i < before.blocks.length; i++) {
    const a = before.blocks[i],
      b = after.blocks[i];
    if (!a.isEqualNode(b))
      native = recordParagraph(native, i, inlineContent(a), inlineContent(b), model.formMode);
    a.replaceChildren();
    b.replaceChildren();
  }
  if (!before.dom.body.isEqualNode(after.dom.body)) return null;
  return { ...native, projection: model.html };
}

export function applyNamedEdit(
  model: RichDocumentModel,
  op:
    | { op: 'replace_text'; find: string; replace: string; all?: boolean }
    | { op: 'set_table_cell'; tableIndex: number; row: number; col: number; text: string },
): RichDocumentModel | null {
  if (!model.native || model.native.unsupported || model.native.projection !== model.html) return null;
  const original = model.native;
  if (op.op === 'set_table_cell') {
    const { dom, blocks } = htmlBlocks(model.html);
    const table = dom.querySelectorAll('table')[op.tableIndex];
    const cell = table?.rows[op.row]?.cells[op.col];
    if (!cell) throw Error('표 셀을 찾을 수 없습니다.');
    if (cell.querySelector('table')) throw Error('중첩 표는 내부 문단 주소를 지정하세요.');
    const ps = cell.querySelectorAll(selector);
    if (ps.length !== 1 || /[\r\n]/.test(op.text)) return null;
    const p = original.paragraphs[blocks.indexOf(ps[0])];
    if (!p?.cell || p.locked) throw Error('해당 셀은 원본 위치를 확인할 수 없습니다.');
    const change = textChange(p.text, op.text);
    return applyRange(model, {
      op: 'replace_range',
      target: p.id,
      revision: original.revision,
      ...change,
      expectedText: p.text.slice(change.start, change.end),
    });
  }
  if (!op.find) throw Error('찾을 문자열이 비어 있습니다.');
  let next = model;
  for (const p of original.paragraphs) {
    if (!p.text.includes(op.find)) continue;
    let start = 0;
    while ((start = p.text.indexOf(op.find, start)) >= 0) {
      const delta = next.native!.paragraphs[original.paragraphs.indexOf(p)].text.length - p.text.length;
      next = applyRange(next, {
        op: 'replace_range',
        target: p.id,
        revision: next.native!.revision,
        start: start + delta,
        end: start + delta + op.find.length,
        expectedText: op.find,
        text: op.replace,
      });
      if (op.all === false) return next;
      start += op.find.length;
    }
  }
  return next;
}
