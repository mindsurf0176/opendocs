import { Editor } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import { describe, expect, it } from 'vitest';
import {
  mapNativeLayoutRuns, paintedOffset, replaceLayoutText, type LayoutPaintRun,
} from '../../components/HangulLayoutView';
import { nativeDocument, type ParagraphAnchor } from '../../formats/nativeRich';
import { scaleLayoutRun } from '../officeLayout';

function anchors(...texts: string[]) {
  const paragraphs = texts.map((text, i): ParagraphAnchor => ({
    id: 'p' + i, part: 'body', path: [i], layoutKey: String(i), text,
  }));
  return {
    model: nativeDocument(new Uint8Array(), paragraphs, ''),
    editor: texts.map((text, pos) => ({ pos, text })),
  };
}

const word = (text: string, path: number[], sourceRunIndex = 0): LayoutPaintRun => ({
  text, x: 20, y: 30, width: 100, height: 15,
  docx: { source: { story: 'body', storyInstance: 'body', path }, sourceRunIndex },
});

describe('original document hit regions', () => {
  it('uses DOCX source paths despite reordered identical paragraphs and header collisions', () => {
    const { model, editor } = anchors('동일', '동일', '동일');
    model.paragraphs[1].cell = { row: 0, col: 2 };
    model.paragraphs[1].layoutKey = '3/0/2/0';
    model.paragraphs[2].locked = true;
    const header = word('동일', [0]);
    header.docx!.source = { story: 'header', storyInstance: 'default', path: [0] };
    const runs = [header, word('동일', [3, 0, 2, 0]), word('동일', [2]), word('동일', [0])];
    expect(mapNativeLayoutRuns(editor, runs, model).map((m) => m.paragraph)).toEqual([1, 0]);
    expect(mapNativeLayoutRuns(editor, runs, model, true).map((m) => m.paragraph)).toEqual([1]);
    editor[1].text = 'stale';
    expect(mapNativeLayoutRuns(editor, runs, model, true)).toEqual([]);
    model.unsupported = 'new structure';
    expect(mapNativeLayoutRuns(editor, runs, model)).toEqual([]);
  });

  it('orders wrapped fragments by their source runs, rejects ambiguous or unaddressed text', () => {
    const { model, editor } = anchors('앞뒤', '반복반복');
    const runs = [word('뒤', [0], 1), word('앞', [0], 0), word('반복', [1]), word('앞뒤', [99])];
    expect(mapNativeLayoutRuns(editor, runs, model).map((r) => [r.text, r.from, r.to]))
      .toEqual([['앞', 0, 1], ['뒤', 1, 2]]);
    model.paragraphs[0].paragraphId = 'FFFF';
    const conflict = word('앞뒤', [1]);
    conflict.docx!.paragraphId = 'ffff';
    expect(mapNativeLayoutRuns(editor, [conflict], model)).toEqual([]);
  });

  it('follows the editor source ID if the projection contains another identical paragraph', () => {
    const { model } = anchors('동일', '동일');
    const editor = [
      { text: '동일', pos: 0, sourceId: null },
      { text: '동일', pos: 4, sourceId: 'p1' },
      { text: '동일', pos: 8, sourceId: 'p0' },
    ];
    expect(mapNativeLayoutRuns(editor, [word('동일', [0])], model)[0].paragraph).toBe(2);
    editor[0].sourceId = 'p0';
    expect(mapNativeLayoutRuns(editor, [word('동일', [0])], model)).toEqual([]);
  });

  it('scales clip bounds and cluster boxes, avoiding offsets between surrogate halves', () => {
    const { model, editor } = anchors('i😀');
    const raw = word('i😀', [0]);
    raw.cell = { x: 5, y: 30, width: 90, height: 18 };
    raw.docx!.clusterBoxes = [
      { start: 0, end: 1, x: 0, width: 3, rtl: false },
      { start: 1, end: 3, x: 3, width: 24, rtl: false },
    ];
    const [run] = mapNativeLayoutRuns(editor, [scaleLayoutRun(raw, 2)], model);
    expect(run.cell?.width).toBe(180);
    expect(paintedOffset(run, 44)).toBe(1);
    expect(paintedOffset(run, 62)).toBe(1);
    expect(paintedOffset(run, 78)).toBe(3);
  });

  it('retains an empty HWPX cell and resolves only its exact source path', () => {
    const { model, editor } = anchors('', '');
    model.paragraphs[1].layoutKey = '0/0/1/3/0';
    model.paragraphs[1].cell = { row: 1, col: 1 };
    const run = { text: '', x: 10, y: 20, width: 100, height: 16, source: {
      sectionIndex: 0, paragraphIndex: 0, charOffset: 0,
      cellPath: [{ controlIndex: 1, cellIndex: 3, cellParaIndex: 0 }],
    } };
    const [mapped] = mapNativeLayoutRuns(editor, [run], model, true);
    expect([mapped.paragraph, mapped.from, mapped.to]).toEqual([1, 0, 0]);
    run.source.charOffset = 1;
    expect(mapNativeLayoutRuns(editor, [run], model, true)).toEqual([]);
  });

  it('preserves the style of the second duplicate when deleting the first', () => {
    const editor = new Editor({ extensions: [StarterKit], content: '<p>성명<strong>성명</strong></p>' });
    try {
      replaceLayoutText(editor, 0, '성명성명', '성명', { anchor: 2, head: 2 }, 'deleteWordBackward');
      expect(editor.getHTML()).toBe('<p><strong>성명</strong></p>');
      editor.commands.undo();
      expect(editor.getHTML()).toBe('<p>성명<strong>성명</strong></p>');
    } finally { editor.destroy(); }
  });
});
