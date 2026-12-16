import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { openDocumentFromBytes, serializeDocumentToBytes } from '../index';
import { serializeDocx } from '../docx';
import { serializeHwpx } from '../hwpx';
import { applyPatchOps, diffDocuments, inspectDocument } from '../../agent/engine';
import { Editor } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import { inputHTML, recordInput, sourceBinding } from '../../editors/sourceEditing';

const name = '<p>성명: <strong>홍길동</strong> (서명)</p>';
async function sample(format: 'docx' | 'hwpx', html = name) {
  const bytes = await (format === 'docx' ? serializeDocx : serializeHwpx)(html);
  // Raw source transactions include paragraph splits and intentionally incomplete fixtures.
  return openDocumentFromBytes('form.' + format, bytes, {layoutLocked:false});
}
async function reopen(doc: Awaited<ReturnType<typeof sample>>) {
  const { bytes } = await serializeDocumentToBytes(doc);
  const result = await openDocumentFromBytes(doc.name, bytes, {layoutLocked:false});
  if (result.payload.kind !== 'rich') throw Error();
  return result.payload.data;
}
for (const format of ['docx', 'hwpx'] as const)
  describe(format + ' native editing', () => {
    it('keeps the three run boundaries and styles for a name edit', async () => {
      const doc = await sample(format);
      if (doc.payload.kind !== 'rich') throw Error();
      doc.payload.data.html = name.replace('홍길동', '김민수');
      doc.dirty = true;
      expect((await reopen(doc)).html).toContain('성명: <strong>김민수</strong> (서명)');
    });
    it('applies formatting-only changes including splitting a run', async () => {
      const doc = await sample(format);
      if (doc.payload.kind !== 'rich') throw Error();
      doc.payload.data.html = '<p>성명: 홍<u>길</u>동 (서명)</p>';
      doc.dirty = true;
      expect((await reopen(doc)).html).toContain('성명: 홍<u>길</u>동 (서명)');
    });
    it('blocks silent reconstruction when table structure changes', async () => {
      const doc = await sample(format, '<table><tr><td>고정</td></tr></table>');
      const edited = applyPatchOps(doc, [{ op: 'add_table_row', tableIndex: 0, cells: ['추가'] }]).document;
      await expect(serializeDocumentToBytes(edited)).rejects.toThrow(/사본/);
    });
    it('keeps no-op bytes identical', async () => {
      const doc = await sample(format);
      if (doc.payload.kind !== 'rich') throw Error();
      const saved = await serializeDocumentToBytes(doc);
      expect(saved.bytes).toEqual(doc.payload.data.originalBytes);
      expect(await JSZip.loadAsync(saved.bytes)).toBeDefined();
    });
  });

for (const format of ['docx', 'hwpx'] as const)
  describe(format + ' typed source operations', () => {
    it('splits and rejoins real runs, then continues editing the same target', async () => {
      const doc = await sample(format, name + '<p>그대로</p>');
      if (doc.payload.kind !== 'rich') throw Error();
      let data = doc.payload.data;
      const save = () => reopen({ ...doc, dirty: true, payload: { kind: 'rich', data } });
      const editor = new Editor({
        extensions: [StarterKit, sourceBinding(() => data)],
        content: inputHTML(data),
        onUpdate: ({ editor: ed, transaction }) => {
          data = recordInput(data, ed as Editor, transaction);
        },
      });
      try {
        editor.commands.setTextSelection(6);
        editor.commands.splitBlock();
        expect(data.native?.unsupported).toBeUndefined();
        expect(data.native?.commands[0]?.op).toBe('split_paragraph');
        const split = await save();
        expect(split.native?.paragraphs.map((p) => p.text)).toEqual(['성명: 홍', '길동 (서명)', '그대로']);
        expect(split.html).toContain('<strong>길동</strong>');
        editor.commands.joinBackward();
        expect(data.native?.unsupported).toBeUndefined();
        editor.view.dispatch(editor.state.tr.insertText('민수', 6, 8));
        const joined = await save();
        expect(joined.native?.paragraphs.map((p) => p.text)).toEqual(['성명: 홍민수 (서명)', '그대로']);
      } finally {
        editor.destroy();
      }
    });
    it('restores native save after undoing unsupported input in a normalized projection', async () => {
      const doc = await sample(format);
      if (doc.payload.kind !== 'rich') throw Error();
      let data = doc.payload.data;
      const html = data.html.replaceAll('strong>', 'b>');
      data = { ...data, html, native: { ...data.native!, projection: html } };
      const editor = new Editor({
        extensions: [StarterKit, sourceBinding(() => data)],
        content: inputHTML(data),
        onUpdate: ({ editor, transaction }) => {
          data = recordInput(data, editor, transaction);
        },
      });
      try {
        editor.commands.toggleHeading({ level: 2 });
        expect(data.native?.unsupported).toBeTruthy();
        editor.commands.undo();
        expect(data.native?.unsupported).toBeUndefined();
        const { bytes } = await serializeDocumentToBytes({
          ...doc,
          dirty: true,
          payload: { kind: 'rich', data },
        });
        expect(bytes).toEqual(data.originalBytes);
      } finally {
        editor.destroy();
      }
    });
    it('changes just the selected text in the package, including XML declaration and spacing', async () => {
      const doc = await sample(format, '<p>대기</p><p>대기</p>');
      if (doc.payload.kind !== 'rich') throw Error();
      const { paragraphs, revision } = doc.payload.data.native!;
      const edit = applyPatchOps(doc, [{
        op: 'replace_range', target: paragraphs[0].id, revision,
        start: 0, end: 2, expectedText: '대기', text: '완료',
      }]).document;
      const original = await JSZip.loadAsync(doc.payload.data.originalBytes!);
      const result = await JSZip.loadAsync((await serializeDocumentToBytes(edit)).bytes);
      const part = paragraphs[0].part;
      expect(await result.file(part)!.async('string')).toBe(
        (await original.file(part)!.async('string')).replace('대기', '완료'),
      );
      for (const name of Object.keys(original.files)) {
        if (name === part || original.files[name].dir) continue;
        expect(await result.file(name)!.async('uint8array')).toEqual(await original.file(name)!.async('uint8array'));
      }
    });
    it('checks sequential ranges against one inspected revision and diffs styles beyond previews', async () => {
      const doc = await sample(format, '<p>' + '가'.repeat(125) + '이름</p>');
      if (doc.payload.kind !== 'rich') throw Error();
      const { paragraphs, revision } = doc.payload.data.native!;
      const range = { target: paragraphs[0].id, revision, start: 125, end: 127 };
      const replace = { ...range, op: 'replace_range' as const, expectedText: '이름', text: '김민수' };
      const mark = {
        ...range,
        op: 'format_range' as const,
        expectedText: '김민수',
        end: 128,
        style: { highlight: true },
      };
      const form = applyPatchOps(doc, [replace, mark]).document;
      expect((await reopen(form)).html).toContain('<mark>김민수</mark>');
      const plain = applyPatchOps(doc, [replace]).document;
      expect(diffDocuments(doc, plain).changes[0].after).toContain('김민수');
      expect(diffDocuments(plain, form).changes.map((c) => c.location)).toEqual(['block:0:format']);
      expect(() => applyPatchOps(doc, [replace, { ...mark, expectedText: '이름' }])).toThrow(/원문/);
      expect(() => applyPatchOps(form, [mark])).toThrow(/버전/);
    });
    it('rejects changed targets, stale revisions, malformed styles, and surrogate cuts', async () => {
      const doc = await sample(format, '<p>가😀나</p><p>가😀나</p>');
      if (doc.payload.kind !== 'rich') throw Error();
      const { paragraphs, revision } = doc.payload.data.native!;
      const target = paragraphs[1].id;
      const cmd = {
        op: 'replace_range' as const,
        target,
        revision,
        start: 1,
        end: 3,
        expectedText: '😀',
        text: '한',
      };
      const edited = applyPatchOps(doc, [cmd]).document;
      expect((await reopen(edited)).native!.paragraphs.map((p) => p.text)).toEqual(['가😀나', '가한나']);
      expect(() => applyPatchOps(edited, [cmd])).toThrow(/버전/);
      expect(() => applyPatchOps(doc, [{ ...cmd, expectedText: '?' }])).toThrow(/원문/);
      expect(() => applyPatchOps(doc, [{ ...cmd, start: 2, expectedText: '😀'[1] }])).toThrow(/범위/);
      expect(() => applyPatchOps(doc, [{ ...cmd, target: 'wrong' }])).toThrow(/위치/);
      expect(() => applyPatchOps(doc, [{ ...cmd, op: 'format_range', style: { color: 'xyz' } }])).toThrow(
        /서식/,
      );
      const next = inspectDocument(edited).summary.revision as string;
      const styled = applyPatchOps(edited, [
        {
          op: 'format_range',
          target,
          revision: next,
          start: 1,
          end: 2,
          expectedText: '한',
          style: { color: '#1456B4', italic: true, bold: true, fontSize: 13, underline: true },
        },
      ]).document;
      const after = await reopen(styled);
      expect(after.html).toContain('<strong><em><u>');
      expect(after.html.toUpperCase()).toContain('#1456B4');
      expect(after.html).toContain('13pt');
      expect(after.html).toContain('<p>가😀나</p>');
    });
  });

describe('protected source ranges', () => {
  it.each(['1', 'true'])('honors HWPX cell protection %s through save and permits the adjacent field', async protect => {
    const bytes = await serializeHwpx('<table><tr><td>보호</td><td>대기</td></tr></table>');
    const zip = await JSZip.loadAsync(bytes);
    const part = 'Contents/section0.xml';
    const xml = await zip.file(part)!.async('string');
    zip.file(part, xml.replace(/(<hp:tc [^>]*?protect=")0"/, '$1' + protect + '"'));
    const doc = await openDocumentFromBytes('protected.hwpx', await zip.generateAsync({type:'uint8array'}), { layoutLocked: false });
    if (doc.payload.kind !== 'rich') throw Error();
    const fields = doc.payload.data.native!.paragraphs.filter(p => p.cell);
    expect(fields.map(p => p.locked)).toEqual([true, false]);
    const op = { op: 'set_table_cell' as const, tableIndex: 0, row: 0, col: 0, text: '완료' };
    expect(() => applyPatchOps(doc, [op])).toThrow();
    const edited = applyPatchOps(doc, [{...op, col: 1}]).document;
    const next = await reopen(edited);
    expect(next.native!.paragraphs.filter(p => p.cell).map(p => [p.text, p.locked])).toEqual([['보호', true], ['완료', false]]);
    // A stale client cannot bypass the on-disk guard by clearing the anchor.
    fields[0].locked = false;
    const tampered = applyPatchOps(doc, [op]).document;
    await expect(serializeDocumentToBytes(tampered)).rejects.toThrow();
  });

  it('rejects text splices across semantic markers but preserves a link during edits inside it', async () => {
    const { protectedSource, spliceTextNodes } = await import('../nativeText');
    const parse = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml').documentElement;
    expect(protectedSource(parse('<tc protect="1"><tc protect="0"><p/></tc></tc>').querySelector('p')!)).toBe(true);
    expect(protectedSource(parse('<sdt><sdtPr><lock val="contentLocked"/></sdtPr><sdtContent><p/></sdtContent></sdt>').querySelector('p')!)).toBe(true);
    for (const marker of ['bookmarkStart','commentRangeEnd','fieldBegin','fieldEnd']) {
      const p = parse('<p><r><t>A</t></r><' + marker + '/><r><t>B</t></r></p>');
      expect(() => spliceTextNodes([...p.querySelectorAll('t')], 0, 2, 'XY')).toThrow(/경계/);
      expect(p.textContent).toBe('AB');
    }
    const p = parse('<p><r><t>A</t></r><hyperlink id="r1"><r><t>B</t></r><r><t>C</t></r></hyperlink></p>');
    const nodes = [...p.querySelectorAll('t')];
    expect(() => spliceTextNodes(nodes, 0, 3, 'XY')).toThrow(/경계/);
    expect(spliceTextNodes(nodes, 1, 3, '변경')).toBe(true);
    expect(p.querySelector('hyperlink')!.textContent).toBe('변경');
    expect(p.textContent).toBe('A변경');
  });
});
