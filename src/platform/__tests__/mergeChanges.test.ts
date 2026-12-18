import { describe, expect, it } from 'vitest';
import { openDocumentFromBytes, serializeDocumentToBytes } from '../../formats';
import { serializeDocx } from '../../formats/docx';
import { serializeHwpx } from '../../formats/hwpx';
import { applyRange } from '../../formats/nativeProjection';
import { ensureNative } from '../../formats/nativeRich';
import { mergePayload } from '../mergeChanges';
import { candidateFields } from '../formCandidates';
import type { OpenDocument } from '../../types/document';

const read = (value: string, name = 'doc.txt') => openDocumentFromBytes(name, new TextEncoder().encode(value));
function edit(doc: OpenDocument, n: number, text: string): OpenDocument {
  if (doc.payload.kind !== 'rich') throw Error();
  const native = ensureNative(doc.payload.data);
  const p = native.paragraphs[n];
  const data = applyRange(doc.payload.data, {
    op: 'replace_range', start: 0, end: p.text.length, expectedText: p.text, text, revision: native.revision, target: p.id,
  });
  return { ...doc, dirty: true, payload: { kind:'rich', data } };
}

describe('detached three-way merge', () => {
  it('retains newlines and blocks competing same-length edits', async () => {
    const base = await read('a\r\nb\r\nc');
    const local = await read('A\r\nb\r\nc');
    const disk = await read('a\r\nb\r\nC');
    const result = mergePayload(base, local, disk);
    expect(result).toMatchObject({data:{content:'A\r\nb\r\nC'}});
    expect(() => mergePayload(base, local, { ...disk, payload: { kind: 'text', data: { language:'text', content:'Z\r\nb\r\nc' } } })).toThrow();
    expect(disk.payload).toMatchObject({data:{content:'a\r\nb\r\nC'}});
  });
  it('handles a separated insertion and replacement', async () => {
    const result = mergePayload(await read('a\nb\nc'), await read('x\na\nb\nc'), await read('a\nb\nC'));
    expect(result).toMatchObject({ data: { content: 'x\na\nb\nC' } });
  });
  it('merges independent CSV values without replacing the external cell', async () => {
    const csv = (value: string) => read(value, 'a.csv');
    const base = await csv('a,b\nc,d'), ours = await csv('A,b\nc,d');
    const other = await csv('a,b\nc,D'), conflict = await csv('B,b\nc,d');
    const result = mergePayload(base, ours, other);
    if (result.kind !== 'spreadsheet') throw Error();
    expect(result.data.sheets[0].cells).toMatchObject({ '0:0': {raw:'A'}, '1:1': {raw:'D'} });
    expect(() => mergePayload(base, ours, conflict)).toThrow();
  });
  it.each(['docx','hwpx'])('replays %s edits on new source bytes and rejects overlapping paragraphs', async fmt => {
    const encode = fmt === 'docx' ? serializeDocx : serializeHwpx;
    const open = (bytes: Uint8Array) => openDocumentFromBytes('test.' + fmt, bytes, { layoutLocked: false });
    const base = await open(await encode('<p>문서</p><p>원본</p>'));
    const local = edit(base,0,'편집');
    const theirs = await open((await serializeDocumentToBytes(edit(base,1,'외부'))).bytes);
    const payload = mergePayload(base, local, theirs);
    const next = await open((await serializeDocumentToBytes({ ...theirs, payload, dirty:true })).bytes);
    if (next.payload.kind !== 'rich') throw Error();
    expect(ensureNative(next.payload.data).paragraphs.map(p => p.text)).toEqual(['편집','외부']);
    const overlap = await open((await serializeDocumentToBytes(edit(base,0,'충돌'))).bytes);
    expect(() => mergePayload(base, local, overlap)).toThrow();
  });
  it.each(['docx','hwpx'])('groups only confirmed reusable empty %s fields, separating signatures and populated cells', async fmt => {
    const encode = fmt === 'docx' ? serializeDocx : serializeHwpx;
    const html = '<table><tr><td>성 명 :</td><td></td></tr><tr><td>성명</td><td></td></tr><tr><td>서명</td><td></td></tr><tr><td>성명</td><td>기존</td></tr></table>';
    const doc = await openDocumentFromBytes('test.'+fmt, await encode(html));
    if (doc.payload.kind !== 'rich') throw Error();
    const fields = candidateFields(ensureNative(doc.payload.data));
    expect(fields.map(f => f.group)).toEqual(['성명','성명',undefined]);
    expect(fields.filter(f => f.signature)).toHaveLength(1);
  });
});
