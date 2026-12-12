import { describe, expect, it } from 'vitest';
import type { EngineDocument, EngineParagraphBlock, EngineSelection, EngineTextStyle, TextMeasureFn } from '../types';
import { caretToRect, createDefaultTextMeasure, deleteRange, EngineHistory, findParagraph, getParagraphText, insertTextAtRange, joinWithPreviousParagraph, layoutDocument, moveCaret, pointToCaret, selectionToRects, setParagraphAlign, splitParagraph, toggleMarkInRange } from '../core';

const style: EngineTextStyle = { fontFamily: 'sans-serif', fontSize: 10 };
const measure: TextMeasureFn = (text, s) => Array.from(text).length * s.fontSize;
const p = (id: string, text: string): EngineParagraphBlock => ({ kind: 'paragraph', id, align: 'left', lineHeight: 1, runs: [{ id: `${id}-r`, text, style: { ...style } }] });
const doc = (...blocks: EngineDocument['blocks']): EngineDocument => ({ id: 'doc', title: '', page: { width: 100, height: 80, marginTop: 10, marginBottom: 10, marginLeft: 10, marginRight: 10 }, blocks });
const selection = (a: string, start: number, b = a, end = start): EngineSelection => ({ anchor: { blockId: a, offset: start }, focus: { blockId: b, offset: end } });
const table = () => ({ kind: 'table' as const, id: 'table', colWidthsRatio: [1, 1, 2], rows: [
  [{ id: 'c1', colSpan: 2, blocks: [p('a', '가나다라')] }, { id: 'c2', blocks: [p('b', 'AB')] }],
  [{ id: 'c3', colSpan: 3, backgroundColor: '#eee', blocks: [p('c', '끝')] }],
] });

describe('unified layout', () => {
  it('uses deterministic Korean, ASCII and space metrics without canvas', () => {
    const fallback = createDefaultTextMeasure();
    expect(fallback('한中', style)).toBeCloseTo(19.2);
    expect(fallback('AZ', style)).toBeCloseTo(11.2);
    expect(fallback(' ', style)).toBeCloseTo(3);
  });
  it('wraps Korean at syllable boundaries with exact offsets', () => {
    const d = doc(p('p', '가나다라마바사아자차'));
    const lines = layoutDocument(d, measure).pages[0].lines;
    expect(lines.map(l => [l.startOffset, l.endOffset])).toEqual([[0, 8], [8, 10]]);
    expect(lines.map(l => l.runs.map(r => r.text).join(''))).toEqual(['가나다라마바사아', '자차']);
  });
  it('preserves ASCII word boundaries and splits oversized words', () => {
    const lines = layoutDocument(doc(p('p', 'hello world abcdefghijk')), measure).pages[0].lines;
    expect(lines.map(l => l.runs.map(r => r.text).join(''))).toEqual(['hello ', 'world ', 'abcdefgh', 'ijk']);
  });
  it('preserves explicit newline and trailing empty line offsets', () => {
    const lines = layoutDocument(doc(p('p', 'a\n\nb\n')), measure).pages[0].lines;
    expect(lines.map(l => [l.startOffset, l.endOffset])).toEqual([[0, 1], [2, 2], [3, 4], [5, 5]]);
  });
  it('paginates paragraphs inside all page margins and repeats headers', () => {
    const d = doc(p('p', '가'.repeat(120))); d.headerText = '머리'; d.footerText = '꼬리';
    const result = layoutDocument(d, measure);
    expect(result.pages).toHaveLength(3);
    expect(result.pages.flatMap(pg => pg.lines)).toHaveLength(15);
    for (const pg of result.pages) {
      expect(pg.headerText).toBe('머리'); expect(pg.footerText).toBe('꼬리');
      for (const l of pg.lines) { expect(l.x).toBeGreaterThanOrEqual(10); expect(l.x + l.w).toBeLessThanOrEqual(90); expect(l.y + l.h).toBeLessThanOrEqual(70); }
    }
  });
  it('keeps styled run offsets in one flattened coordinate space', () => {
    const para = p('p', 'abcd'); para.runs.push({ id: 'r2', text: 'efghij', style: { ...style, bold: true } });
    const result = layoutDocument(doc(para), measure);
    expect(result.paragraphTexts.p).toBe('abcdefghij');
    expect(result.pages[0].lines.map(l => l.runs.map(r => [r.startOffset, r.endOffset]))).toEqual([[[0, 4], [4, 8]], [[8, 10]]]);
  });
  it('applies center/right alignment and spacing', () => {
    const a = p('a', 'ab'); a.align = 'center'; a.spaceBefore = 5; a.spaceAfter = 3;
    const b = p('b', 'ab'); b.align = 'right';
    const lines = layoutDocument(doc(a, b), measure).pages[0].lines;
    expect(lines.map(l => [l.x, l.y])).toEqual([[40, 15], [70, 28]]);
  });
  it('lays out column spans, rows and cell paragraphs', () => {
    const result = layoutDocument(doc(table()), measure);
    expect(result.paragraphOrder).toEqual(['a', 'b', 'c']);
    expect(result.paragraphTexts).toEqual({ a: '가나다라', b: 'AB', c: '끝' });
    expect(result.pages[0].tableBoxes.map(b => [b.x, b.w])).toEqual([[10, 40], [50, 40], [10, 80]]);
    expect(result.pages[0].tableBoxes[2].fill).toBe('#eee');
  });
  it('moves a fitting row together to the next page', () => {
    const t = table(); t.rows = [t.rows[0]];
    const result = layoutDocument(doc(p('p', '가'.repeat(32)), t), measure);
    expect(result.pages).toHaveLength(2);
    expect(result.pages[0].tableBoxes).toHaveLength(0);
    expect(result.pages[1].tableBoxes).toHaveLength(2);
  });
  it('splits an oversized table row into page fragments without losing text', () => {
    const t = table(); t.rows = [[{ id: 'cell', colSpan: 3, blocks: [p('long', '가'.repeat(200))] }]];
    const result = layoutDocument(doc(t), measure);
    expect(result.pages.length).toBeGreaterThan(1);
    expect(result.pages.flatMap(pg => pg.lines).flatMap(l => l.runs).map(r => r.text).join('')).toBe('가'.repeat(200));
    for (const pg of result.pages) for (const box of pg.tableBoxes) { expect(box.y).toBeGreaterThanOrEqual(10); expect(box.y + box.h).toBeLessThanOrEqual(70); }
  });
  it('renders empty documents and empty paragraphs deterministically', () => {
    expect(layoutDocument(doc(), measure).pages).toHaveLength(1);
    const result = layoutDocument(doc({ ...p('empty', ''), runs: [] }), measure);
    expect(result.pages[0].lines[0].startOffset).toBe(0);
    expect(result.paragraphOrder).toEqual(['empty']);
  });
  it('rejects impossible page geometry and oversized lines without looping', () => {
    const d = doc(p('p', 'a')); d.page.width = 10;
    expect(() => layoutDocument(d, measure)).toThrow(RangeError);
    const e = doc(p('p', 'a')); e.blocks[0] = { ...p('p', 'a'), lineHeight: 100 };
    expect(() => layoutDocument(e, measure)).toThrow(RangeError);
  });
});

describe('hit testing and visual navigation', () => {
  const layout = () => layoutDocument(doc(p('p', '가나다라마바사아자차카타파하'), p('q', 'ABCD')), measure);
  it('round trips every visible line caret through page coordinates', () => {
    const result = layoutDocument(doc(p('p', '가'.repeat(120))), measure);
    for (const page of result.pages) for (const line of page.lines) for (let offset = line.startOffset; offset <= line.endOffset; offset++) {
      const caret = { blockId: 'p', offset, affinity: offset === line.endOffset ? 'upstream' as const : 'downstream' as const };
      const box = caretToRect(result, caret, measure)!;
      expect(box.pageIndex).toBe(page.pageIndex);
      const hit = pointToCaret(result, box.pageIndex, box.rect.x, box.rect.y + box.rect.h / 2, measure)!;
      expect(hit.blockId).toBe('p'); expect(hit.offset).toBe(offset);
    }
  });
  it('uses actual styled run widths for clicks', () => {
    const para = p('p', 'AB'); para.runs.push({ id: 'large', text: 'CD', style: { ...style, fontSize: 20 } });
    const result = layoutDocument(doc(para), measure);
    expect(pointToCaret(result, 0, 50, 15, measure)?.offset).toBe(3);
    expect(caretToRect(result, { blockId: 'p', offset: 3 }, measure)?.rect.x).toBe(50);
  });
  it('keeps clicks past a short line on the nearest visual row', () => {
    const result = layoutDocument(doc(p('p', 'abcdefgh\na')), measure);
    expect(pointToCaret(result, 0, 85, 25, measure)).toMatchObject({ blockId: 'p', offset: 10 });
  });
  it('selects exact rectangles across lines and pages in both directions', () => {
    const result = layoutDocument(doc(p('p', '가'.repeat(64))), measure);
    const forward = selection('p', 3, 'p', 59);
    const rects = selectionToRects(result, forward, measure);
    expect(rects).toHaveLength(8); expect(rects[0].rect.w).toBe(50); expect(rects.at(-1)?.rect.w).toBe(30);
    expect(new Set(rects.map(r => r.pageIndex)).size).toBe(2);
    expect(selectionToRects(result, { anchor: forward.focus, focus: forward.anchor }, measure)).toEqual(rects);
    expect(selectionToRects(result, selection('p', 3), measure)).toEqual([]);
  });
  it('selects across paragraph and table cell boundaries', () => {
    const result = layoutDocument(doc(p('p', 'abc'), table()), measure);
    const rects = selectionToRects(result, selection('p', 1, 'b', 1), measure);
    expect(rects.length).toBeGreaterThanOrEqual(3);
    expect(rects[0].rect.w).toBe(20);
  });
  it('moves left and right across paragraphs', () => {
    const l = layout();
    expect(moveCaret(l, { blockId: 'p', offset: 14 }, 'right', measure)).toMatchObject({ blockId: 'q', offset: 0 });
    expect(moveCaret(l, { blockId: 'q', offset: 0 }, 'left', measure)).toMatchObject({ blockId: 'p', offset: 14 });
    expect(moveCaret(l, { blockId: 'p', offset: 0 }, 'left', measure)).toEqual({ blockId: 'p', offset: 0 });
  });
  it('moves vertically preserving visual x, and home/end respect wrap affinity', () => {
    const l = layout();
    expect(moveCaret(l, { blockId: 'p', offset: 3 }, 'down', measure)).toMatchObject({ blockId: 'p', offset: 11 });
    expect(moveCaret(l, { blockId: 'p', offset: 11 }, 'up', measure)).toMatchObject({ blockId: 'p', offset: 3 });
    expect(moveCaret(l, { blockId: 'p', offset: 8, affinity: 'upstream' }, 'home', measure).offset).toBe(0);
    expect(moveCaret(l, { blockId: 'p', offset: 8, affinity: 'downstream' }, 'end', measure).offset).toBe(14);
  });
  it('does not split surrogate pairs during hit testing or horizontal movement', () => {
    const l = layoutDocument(doc(p('p', 'A😀B')), measure);
    expect(moveCaret(l, { blockId: 'p', offset: 1 }, 'right', measure).offset).toBe(3);
    expect(pointToCaret(l, 0, 30, 15, measure)?.offset).toBe(3);
  });
  it('returns null or empty output for unavailable positions', () => {
    const l = layout();
    expect(pointToCaret(l, 99, 0, 0, measure)).toBeNull();
    expect(caretToRect(l, { blockId: 'missing', offset: 0 }, measure)).toBeNull();
    expect(selectionToRects(l, selection('missing', 0), measure)).toEqual([]);
  });
});

describe('immutable commands', () => {
  it('finds paragraphs in the document and table cells', () => {
    const d = doc(p('p', 'abc'), table());
    expect(getParagraphText(d, 'p')).toBe('abc'); expect(getParagraphText(findParagraph(d, 'a')!)).toBe('가나다라');
    expect(findParagraph(d, 'absent')).toBeUndefined();
  });
  it('inserts and replaces a reversed range while preserving the original', () => {
    const d = doc(p('p', '가나다라'));
    const next = insertTextAtRange(d, selection('p', 3, 'p', 1), '한글');
    expect(getParagraphText(next, 'p')).toBe('가한글라'); expect(getParagraphText(d, 'p')).toBe('가나다라');
    expect(new Set(findParagraph(next, 'p')!.runs.map(r => r.id)).size).toBe(findParagraph(next, 'p')!.runs.length);
  });
  it('preserves styles around inserted text', () => {
    const para = p('p', 'abcd'); para.runs[0].style.bold = true;
    const next = insertTextAtRange(doc(para), selection('p', 2), 'X');
    expect(findParagraph(next, 'p')!.runs.every(r => r.style.bold)).toBe(true);
  });
  it('deletes across paragraphs and merges the remaining prefix/suffix', () => {
    const d = doc(p('a', 'abc'), p('b', 'def'), p('c', 'ghi'));
    const next = deleteRange(d, selection('a', 1, 'c', 2));
    expect(next.blocks).toHaveLength(1); expect(getParagraphText(next, 'a')).toBe('ai');
    expect(getParagraphText(d, 'c')).toBe('ghi');
    expect(deleteRange(d, selection('a', 1))).toBe(d);
  });
  it('edits inside table cells without flattening tables', () => {
    const next = insertTextAtRange(doc(table()), selection('a', 1, 'a', 3), 'X');
    expect(next.blocks[0].kind).toBe('table'); expect(getParagraphText(next, 'a')).toBe('가X라');
  });
  it('splits and rejoins paragraphs with exact formatting and text', () => {
    const d = doc(p('p', 'abcd'));
    const split = splitParagraph(d, { blockId: 'p', offset: 2 }, 'new');
    expect(split.blocks).toHaveLength(2); expect(getParagraphText(split, 'p')).toBe('ab'); expect(getParagraphText(split, 'new')).toBe('cd');
    const joined = joinWithPreviousParagraph(split, 'new');
    expect(joined.blocks).toHaveLength(1); expect(getParagraphText(joined, 'p')).toBe('abcd');
    expect(joinWithPreviousParagraph(d, 'p')).toBe(d);
  });
  it('splits at empty boundaries and generates unique paragraph IDs', () => {
    const d = splitParagraph(doc(p('p', 'abc')), { blockId: 'p', offset: 0 });
    expect(getParagraphText(d, 'p')).toBe(''); expect(getParagraphText(d, 'p:split')).toBe('abc');
    const next = splitParagraph(d, { blockId: 'p', offset: 0 });
    expect(findParagraph(next, 'p:split1')).toBeDefined();
    expect(() => splitParagraph(d, { blockId: 'p', offset: 0 }, 'p:split')).toThrow(RangeError);
  });
  it('preserves typing style after deleting all text or splitting an empty boundary', () => {
    const para = p('p', 'abc'); para.runs[0].style.fontSize = 24; para.runs[0].style.bold = true;
    const erased = deleteRange(doc(para), selection('p', 0, 'p', 3));
    const typed = insertTextAtRange(erased, selection('p', 0), '한');
    expect(findParagraph(typed, 'p')!.runs[0].style).toEqual(para.runs[0].style);
    const split = splitParagraph(doc(para), { blockId: 'p', offset: 3 }, 'new');
    expect(findParagraph(split, 'new')!.runs[0].style).toEqual(para.runs[0].style);
  });
  it('joins only inside the same table cell or contiguous document paragraphs', () => {
    const d = doc(p('before', 'x'), table(), p('after', 'y'));
    expect(joinWithPreviousParagraph(d, 'after')).toBe(d);
    expect(joinWithPreviousParagraph(d, 'b')).toBe(d);
    const t = table(); t.rows[0][0].blocks.push(p('extra', '끝'));
    expect(getParagraphText(joinWithPreviousParagraph(doc(t), 'extra'), 'a')).toBe('가나다라끝');
  });
  it.each(['bold', 'italic', 'underline'] as const)('toggles %s on exact subranges and removes an active mark', mark => {
    const d = doc(p('p', 'abcdef'));
    const next = toggleMarkInRange(d, selection('p', 2, 'p', 4), mark);
    expect(findParagraph(next, 'p')!.runs.map(r => [r.text, r.style[mark] ?? false])).toEqual([['ab', false], ['cd', true], ['ef', false]]);
    const off = toggleMarkInRange(next, selection('p', 2, 'p', 4), mark);
    expect(findParagraph(off, 'p')!.runs.every(r => !r.style[mark])).toBe(true);
    expect(findParagraph(d, 'p')!.runs[0].style[mark]).toBeUndefined();
  });
  it('applies marks across paragraphs and updates alignment immutably', () => {
    const d = doc(p('a', 'abc'), p('b', 'def'));
    const next = setParagraphAlign(toggleMarkInRange(d, selection('a', 1, 'b', 2), 'bold'), 'b', 'right');
    expect(findParagraph(next, 'a')!.runs.at(-1)?.style.bold).toBe(true);
    expect(findParagraph(next, 'b')!.runs[0].style.bold).toBe(true);
    expect(findParagraph(next, 'b')!.align).toBe('right'); expect(findParagraph(d, 'b')!.align).toBe('left');
  });
  it('rejects invalid selections instead of editing another paragraph', () => {
    expect(() => deleteRange(doc(p('p', 'x')), selection('unknown', 0))).toThrow(RangeError);
  });
});

describe('bounded history', () => {
  const snap = (text: string) => ({ doc: doc(p('p', text)), selection: selection('p', text.length) });
  it('restores documents and selections through undo/redo', () => {
    const history = new EngineHistory(snap('a'));
    history.push(snap('ab')); history.push(snap('abc'));
    expect(history.canUndo).toBe(true); expect(history.canRedo).toBe(false);
    expect(history.undo()).toEqual(snap('ab')); expect(history.undo()).toEqual(snap('a')); expect(history.undo()).toBeUndefined();
    expect(history.redo()).toEqual(snap('ab')); expect(history.redo()).toEqual(snap('abc')); expect(history.redo()).toBeUndefined();
  });
  it('enforces the undo bound and clears redo after a branch', () => {
    const history = new EngineHistory(snap('a'), 1); history.push(snap('b')); history.push(snap('c'));
    expect(history.undo()).toEqual(snap('b')); expect(history.canUndo).toBe(false);
    history.push(snap('branch')); expect(history.canRedo).toBe(false);
  });
  it('isolates stored snapshots from caller mutation and supports reset', () => {
    const initial = snap('a'), history = new EngineHistory(initial);
    initial.doc.title = 'mutated'; expect(history.snapshot?.doc.title).toBe('');
    history.push(snap('b')); const old = history.undo()!; old.selection.anchor.offset = 99;
    expect(history.snapshot?.selection.anchor.offset).toBe(1);
    history.clear(); expect(history.snapshot).toBeUndefined(); expect(history.canRedo).toBe(false);
    history.push(snap('fresh')); expect(history.canUndo).toBe(false);
  });
});
