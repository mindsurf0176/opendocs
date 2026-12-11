import { describe, expect, it } from 'vitest';
import { Editor } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import Table from '@tiptap/extension-table';
import TableRow from '@tiptap/extension-table-row';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import JSZip from 'jszip';
import { bodyLayoutRuns, layoutParagraphs, mapLayoutTextRuns, readLayoutText, replaceLayoutText } from '../../components/HangulLayoutView';
import { serializeLiveLayout } from '../../editors/RichDocEditor';
import { parseDocx, serializeDocx } from '../docx';
import { parseHwpx, serializeHwpx } from '../hwpx';
import type { PrintTextRun } from '../../platform/officeLayout';
import type { RichDocumentModel } from '../../types/document';

const run = (text: string, y = 10): PrintTextRun => ({ text, x: 20, y, width: 100, height: 16 });
const createEditor = (content: string) => new Editor({
  extensions: [StarterKit, Table, TableRow, TableCell, TableHeader], content,
});

describe('original-layout paragraph mapping', () => {
  it('maps split Korean runs and wrapped whitespace to exact paragraph offsets', () => {
    const mapped = mapLayoutTextRuns([{ pos: 0, text: '한글 문단 줄바꿈' }],
      [run('한글'), run('문단 '), run('줄바꿈', 26)]);
    expect(mapped.map(({ from, to }) => [from, to])).toEqual([[0, 2], [3, 5], [6, 9]]);
  });

  it('keeps repeated paragraphs distinct in painted order', () => {
    const mapped = mapLayoutTextRuns([{ pos: 0, text: '반복' }, { pos: 4, text: '반복' }], [run('반복'), run('반복', 30)]);
    expect(mapped.map((item) => item.paragraph)).toEqual([0, 1]);
  });

  it('uses preceding page text when identical labels occur on different pages', () => {
    const mapped = mapLayoutTextRuns([{ pos: 0, text: '같은 내용' }, { pos: 7, text: '같은 내용' }], [run('같은 내용')], '같은 내용');
    expect(mapped[0].paragraph).toBe(1);
  });

  it('does not map unmatched page numbers into editable text', () => {
    expect(mapLayoutTextRuns([{ pos: 0, text: '본문' }], [run('99'), run('본문')]).map((item) => item.text)).toEqual(['본문']);
  });

  it('excludes a running header that repeats the body heading before mapping', () => {
    const body = bodyLayoutRuns([run('제목'), run(' (HWPX)'), run('제목', 60), run('본문', 80)], ['제목 (HWPX)']);
    const mapped = mapLayoutTextRuns([{ pos: 0, text: '제목' }, { pos: 4, text: '본문' }], body);
    expect(mapped.map(({ paragraph, y }) => [paragraph, y])).toEqual([[0, 60], [1, 80]]);
  });

  it('finds headings and paragraphs inside table cells at actual ProseMirror positions', () => {
    const editor = createEditor('<h2>제목</h2><table><tr><td><p>왼쪽</p></td><td><p>오른쪽</p></td></tr></table>');
    try {
      const paragraphs = layoutParagraphs(editor);
      expect(paragraphs.map((item) => item.text)).toEqual(['제목', '왼쪽', '오른쪽']);
      paragraphs.forEach((item) => expect(editor.state.doc.nodeAt(item.pos)?.isTextblock).toBe(true));
      const mapped = mapLayoutTextRuns(paragraphs, [run('제목'), run('왼쪽'), run('오른쪽')]);
      expect(mapped.map((item) => item.paragraph)).toEqual([0, 1, 2]);
    } finally { editor.destroy(); }
  });
});

describe('live editing shared model and history', () => {
  it('inserts and deletes text without replacing unaffected bold runs, with shared undo/redo', () => {
    const editor = createEditor('<p><strong>보존</strong> 뒤쪽</p>');
    try {
      replaceLayoutText(editor, 0, '보존 뒤쪽', '보존 수정 뒤쪽');
      expect(editor.getHTML()).toContain('<strong>보존</strong> 수정 뒤쪽');
      expect(editor.commands.undo()).toBe(true);
      expect(editor.getText()).toBe('보존 뒤쪽');
      expect(editor.commands.redo()).toBe(true);
      expect(editor.getText()).toBe('보존 수정 뒤쪽');
      replaceLayoutText(editor, 0, '보존 수정 뒤쪽', '보존');
      expect(editor.getHTML()).toBe('<p><strong>보존</strong></p>');
    } finally { editor.destroy(); }
  });

  it('retains hard breaks and the correct cursor address when typing after a line break', () => {
    const editor = createEditor('<p>앞<br>뒤</p>');
    try {
      const before = layoutParagraphs(editor)[0].text;
      expect(before).toBe('앞\n뒤');
      replaceLayoutText(editor, 0, before, '앞\n수정 뒤');
      expect(editor.getHTML()).toBe('<p>앞<br>수정 뒤</p>');
      replaceLayoutText(editor, 0, '앞\n수정 뒤', '앞\n수정 뒤\n다음 줄');
      expect(editor.getHTML()).toBe('<p>앞<br>수정 뒤<br>다음 줄</p>');
      const dom = document.createElement('div');
      dom.innerHTML = '<strong>앞</strong><br>뒤';
      expect(readLayoutText(dom)).toBe('앞\n뒤');
    } finally { editor.destroy(); }
  });

  it('edits the addressed cell rather than a repeated neighboring cell', () => {
    const editor = createEditor('<table><tr><td><p>반복</p></td><td><p>반복</p></td></tr></table>');
    try {
      const paragraphs = layoutParagraphs(editor);
      replaceLayoutText(editor, paragraphs[1].pos, '반복', '변경');
      expect(layoutParagraphs(editor).map((item) => item.text)).toEqual(['반복', '변경']);
    } finally { editor.destroy(); }
  });

  it('paragraph splitting and joining use the existing editing history', () => {
    const editor = createEditor('<p>앞뒤</p>');
    try {
      editor.commands.setTextSelection(2);
      editor.commands.splitBlock();
      expect(layoutParagraphs(editor).map((item) => item.text)).toEqual(['앞', '뒤']);
      editor.commands.joinBackward();
      expect(layoutParagraphs(editor).map((item) => item.text)).toEqual(['앞뒤']);
    } finally { editor.destroy(); }
  });
});

for (const format of ['docx', 'hwpx'] as const) {
  describe(`${format} live-layout round trip`, () => {
    it('patches text while preserving untouched archive parts and original bytes', async () => {
      const serialize = format === 'docx' ? serializeDocx : serializeHwpx;
      const parse = format === 'docx' ? parseDocx : parseHwpx;
      const original = await serialize('<p>원본 고유 문구</p><p>유지할 본문</p>');
      const archive = await JSZip.loadAsync(original);
      archive.file('customXml/preserved.xml', '<keep>original</keep>');
      const originalBytes = await archive.generateAsync({ type: 'uint8array' });
      const snapshot = Uint8Array.from(originalBytes);
      const baseline: RichDocumentModel = { html: '<p>원본 고유 문구</p><p>유지할 본문</p>', warnings: [], originalFormat: format, originalBytes };
      const bytes = await serializeLiveLayout({ ...baseline, html: '<p>실시간 편집 문구</p><p>유지할 본문</p>' }, baseline);
      expect((await parse(bytes)).html).toContain('실시간 편집 문구');
      expect((await parse(bytes)).html).toContain('유지할 본문');
      expect(await (await JSZip.loadAsync(bytes)).file('customXml/preserved.xml')?.async('string')).toBe('<keep>original</keep>');
      expect(originalBytes).toEqual(snapshot);
    });

    it('does not apply a subsequent replacement to newly inserted identical text', async () => {
      const serialize = format === 'docx' ? serializeDocx : serializeHwpx;
      const parse = format === 'docx' ? parseDocx : parseHwpx;
      const html = '<p>첫째 고유 문구</p><p>둘째 고유 문구</p>';
      const baseline: RichDocumentModel = { html, warnings: [], originalFormat: format, originalBytes: await serialize(html) };
      const bytes = await serializeLiveLayout({ ...baseline, html: '<p>둘째 고유 문구</p><p>새로운 둘째 문구</p>' }, baseline);
      const result = new DOMParser().parseFromString((await parse(bytes)).html, 'text/html');
      expect(Array.from(result.querySelectorAll('p')).map((p) => p.textContent)).toEqual(['둘째 고유 문구', '새로운 둘째 문구']);
    });

    it('round trips paragraph breaks and repeated table-cell text safely', async () => {
      const serialize = format === 'docx' ? serializeDocx : serializeHwpx;
      const parse = format === 'docx' ? parseDocx : parseHwpx;
      const html = '<p>첫 문단</p><table><tr><td><p>반복</p></td><td><p>반복</p></td></tr></table>';
      const baseline: RichDocumentModel = { html, warnings: [], originalFormat: format, originalBytes: await serialize(html) };
      const changed = '<p>첫 문단</p><p>새 문단</p><table><tr><td><p>반복</p></td><td><p>수정 셀</p></td></tr></table>';
      const bytes = await serializeLiveLayout({ ...baseline, html: changed }, baseline);
      const result = new DOMParser().parseFromString((await parse(bytes)).html, 'text/html');
      expect(result.body.textContent).toContain('새 문단');
      expect(Array.from(result.querySelectorAll('td,th')).map((cell) => cell.textContent)).toEqual(['반복', '수정 셀']);
    });
  });
}
