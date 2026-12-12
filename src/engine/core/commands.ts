import type { EngineBlock, EngineCaret, EngineDocument, EngineParagraphBlock, EngineRun, EngineSelection, EngineTextAlign, EngineTextStyle } from '../types';

export function findParagraph(doc: EngineDocument, blockId: string): EngineParagraphBlock | undefined {
  for (const block of doc.blocks) {
    if (block.kind === 'paragraph' && block.id === blockId) return block;
    if (block.kind === 'table') for (const row of block.rows) for (const cell of row) {
      const p = cell.blocks.find(p => p.id === blockId); if (p) return p;
    }
  }
  return undefined;
}

export function getParagraphText(paragraph: EngineParagraphBlock): string;
export function getParagraphText(doc: EngineDocument, blockId: string): string;
export function getParagraphText(source: EngineDocument | EngineParagraphBlock, blockId?: string): string {
  const p = 'kind' in source ? source : findParagraph(source, blockId!);
  return p?.runs.map(r => r.text).join('') ?? '';
}

function paragraphs(doc: EngineDocument): EngineParagraphBlock[] {
  return doc.blocks.flatMap(b => b.kind === 'paragraph' ? [b] : b.rows.flatMap(row => row.flatMap(c => c.blocks)));
}

function mapParagraphs(doc: EngineDocument, fn: (p: EngineParagraphBlock) => EngineParagraphBlock[]): EngineDocument {
  return { ...doc, blocks: doc.blocks.flatMap((b): EngineBlock[] => b.kind === 'paragraph' ? fn(b) : [{ ...b, rows: b.rows.map(row => row.map(c => ({ ...c, blocks: c.blocks.flatMap(fn) }))) }]) };
}

function range(doc: EngineDocument, selection: EngineSelection) {
  const order = paragraphs(doc);
  let a = selection.anchor, b = selection.focus;
  let ai = order.findIndex(p => p.id === a.blockId), bi = order.findIndex(p => p.id === b.blockId);
  if (ai < 0 || bi < 0) throw new RangeError('Selection references an unknown paragraph');
  if (ai > bi || (ai === bi && a.offset > b.offset)) { [a, b] = [b, a]; [ai, bi] = [bi, ai]; }
  a = { ...a, offset: Math.max(0, Math.min(getParagraphText(order[ai]).length, a.offset)) };
  b = { ...b, offset: Math.max(0, Math.min(getParagraphText(order[bi]).length, b.offset)) };
  return { a, b, ai, bi, order };
}

function sliceRuns(p: EngineParagraphBlock, start: number, end = Infinity): EngineRun[] {
  let offset = 0;
  return p.runs.flatMap(r => {
    const a = Math.max(0, start - offset), b = Math.min(r.text.length, end - offset); offset += r.text.length;
    return b > a ? [{ ...r, text: r.text.slice(a, b), style: { ...r.style } }] : [];
  });
}

function uniqueRuns(runs: EngineRun[]): EngineRun[] {
  const ids = new Set<string>();
  return runs.map(r => {
    let id = r.id, n = 1;
    while (ids.has(id)) id = `${r.id}~${n++}`;
    ids.add(id); return id === r.id ? r : { ...r, id };
  });
}

function styleAt(p: EngineParagraphBlock, offset: number): EngineTextStyle {
  let at = 0;
  return { ...(p.runs.find(r => { at += r.text.length; return at >= offset; })?.style ?? p.runs.at(-1)?.style ?? { fontFamily: 'sans-serif', fontSize: 16 }) };
}

function withEmptyRun(runs: EngineRun[], p: EngineParagraphBlock, offset: number): EngineRun[] {
  return runs.length ? runs : [{ id: `${p.id}:empty`, text: '', style: styleAt(p, offset) }];
}

export function deleteRange(doc: EngineDocument, selection: EngineSelection): EngineDocument {
  const { a, b, ai, bi, order } = range(doc, selection);
  if (ai === bi && a.offset === b.offset) return doc;
  const removed = new Set(order.slice(ai + 1, bi + 1).map(p => p.id));
  const first = order[ai], last = order[bi];
  const runs = withEmptyRun(uniqueRuns([...sliceRuns(first, 0, a.offset), ...sliceRuns(last, b.offset)]), first, a.offset);
  return mapParagraphs(doc, p => removed.has(p.id) ? [] : [p.id === a.blockId ? { ...p, runs } : p]);
}

export function insertTextAtRange(doc: EngineDocument, selection: EngineSelection, text: string): EngineDocument {
  const { a, order, ai } = range(doc, selection);
  const style = styleAt(order[ai], a.offset);
  const next = deleteRange(doc, selection);
  if (!text) return next;
  return mapParagraphs(next, p => p.id !== a.blockId ? [p] : [{ ...p, runs: uniqueRuns([...sliceRuns(p, 0, a.offset), { id: `${p.id}:insert`, text, style }, ...sliceRuns(p, a.offset)]) }]);
}

export function splitParagraph(doc: EngineDocument, caret: EngineCaret, newId?: string): EngineDocument {
  const p = findParagraph(doc, caret.blockId);
  if (!p) throw new RangeError('Unknown paragraph');
  let id = newId ?? `${p.id}:split`, n = 1;
  if (newId && findParagraph(doc, newId)) throw new RangeError('Duplicate paragraph ID');
  while (findParagraph(doc, id)) id = `${p.id}:split${n++}`;
  const offset = Math.max(0, Math.min(getParagraphText(p).length, caret.offset));
  return mapParagraphs(doc, block => block.id !== p.id ? [block] : [
    { ...block, runs: withEmptyRun(sliceRuns(block, 0, offset), block, offset) },
    { ...block, id, spaceBefore: 0, runs: withEmptyRun(sliceRuns(block, offset), block, offset).map((r, i) => ({ ...r, id: `${id}:run${i}` })) },
  ]);
}

export function joinWithPreviousParagraph(doc: EngineDocument, blockId: string): EngineDocument {
  let previous: EngineParagraphBlock | undefined;
  // Joining is confined to the same block list so table structure cannot be destroyed by Backspace.
  const findPrevious = (list: EngineParagraphBlock[]) => { const i = list.findIndex(p => p.id === blockId); if (i > 0) previous = list[i - 1]; };
  let flow: EngineParagraphBlock[] = [];
  for (const b of doc.blocks) {
    if (b.kind === 'paragraph') flow.push(b);
    else { findPrevious(flow); flow = []; for (const row of b.rows) for (const c of row) findPrevious(c.blocks); }
  }
  findPrevious(flow);
  const current = findParagraph(doc, blockId);
  if (!previous || !current) return doc;
  const prev = previous;
  return mapParagraphs(doc, p => p.id === blockId ? [] : [p.id === prev.id ? { ...p, runs: uniqueRuns([...p.runs, ...current.runs]) } : p]);
}

export type EngineMark = 'bold' | 'italic' | 'underline';
export function toggleMarkInRange(doc: EngineDocument, selection: EngineSelection, mark: EngineMark): EngineDocument {
  const { a, b, ai, bi, order } = range(doc, selection);
  if (ai === bi && a.offset === b.offset) return doc;
  const selected = order.slice(ai, bi + 1).flatMap(p => sliceRuns(p, p.id === a.blockId ? a.offset : 0, p.id === b.blockId ? b.offset : Infinity));
  const value = !selected.every(r => r.style[mark]);
  return mapParagraphs(doc, p => {
    const i = order.findIndex(q => q.id === p.id);
    if (i < ai || i > bi) return [p];
    const start = p.id === a.blockId ? a.offset : 0, end = p.id === b.blockId ? b.offset : getParagraphText(p).length;
    return [{ ...p, runs: uniqueRuns([...sliceRuns(p, 0, start), ...sliceRuns(p, start, end).map(r => ({ ...r, style: { ...r.style, [mark]: value } })), ...sliceRuns(p, end)]) }];
  });
}

export function setParagraphAlign(doc: EngineDocument, blockId: string, align: EngineTextAlign): EngineDocument {
  return mapParagraphs(doc, p => [p.id === blockId ? { ...p, align } : p]);
}
