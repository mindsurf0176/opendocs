import { readFileSync } from 'node:fs';
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { HwpDocument, initSync } from '@rhwp/core';
import CFB from 'cfb';
import { HangulSession, sourceKey } from '../../platform/hangulSession';
import { parseNativeHwp, serializeNativeHwp } from '../nativeHwp';
import { applyRange } from '../nativeProjection';
import { serializeHwpx } from '../hwpx';
import type { RichDocumentModel } from '../../types/document';
import type { RunStyle } from '../nativeRich';

async function binary(html: string) {
  const doc = new HwpDocument(await serializeHwpx(html));
  try { return doc.exportHwp(); }
  finally { doc.free(); }
}

function edit(model: RichDocumentModel, index: number, start: number, end: number, value: string | RunStyle) {
  const { paragraphs, revision } = model.native!;
  const { id, text } = paragraphs[index];
  const range = { target: id, revision, start, end, expectedText: text.slice(start, end) };
  return applyRange(model, typeof value === 'string'
    ? { ...range, op: 'replace_range', text: value }
    : { ...range, op: 'format_range', style: value });
}

describe('binary HWP 5 editing', () => {
  beforeAll(() => {
    vi.stubGlobal('measureTextWidth', (_font: string, text: string) => text.length * 8);
    initSync({ module: readFileSync('node_modules/@rhwp/core/rhwp_bg.wasm') });
  });
  afterAll(() => vi.unstubAllGlobals());

  it('uses the HWP addresses and never invokes the HWPX exporter', async () => {
    const bytes = await binary('<p>기안</p><table><tr><td>대기</td><td>대기</td><td></td></tr></table>');
    const converted = vi.spyOn(HwpDocument.prototype, 'exportHwpx');
    const session = new HangulSession(new HwpDocument(bytes));
    try {
      const model = await parseNativeHwp(bytes);
      expect(model.originalFormat).toBe('hwp');
      expect((await serializeNativeHwp(model))!.bytes).toBe(model.originalBytes);
      expect(session.pageRuns(0).map(r => sourceKey(r.source))).toEqual(model.native!.paragraphs.map(p => p.layoutKey));
      const edited = edit(edit({ ...model, formMode: true }, 2, 0, 2, '승인'), 3, 0, 0, '입력');
      const result = await serializeNativeHwp(edited);
      expect(Array.from(result!.bytes.subarray(0, 8))).toEqual([208, 207, 17, 224, 161, 177, 26, 225]);
      const saved = await parseNativeHwp(result!.bytes);
      expect(saved.native!.paragraphs.map(p => p.text)).toEqual(['기안', '대기', '승인', '입력']);
      expect(converted).not.toHaveBeenCalled();
    } finally {
      session.dispose();
      converted.mockRestore();
    }
  });

  it('preserves a mixed style boundary across emoji and body text replacements', async () => {
    const model = await parseNativeHwp(await binary('<p>가😀<strong>홍길동</strong> (서명)</p>'));
    const changed = edit(model, 0, 3, 6, '김민수');
    const saved = await serializeNativeHwp(changed);
    const doc = new HwpDocument(saved!.bytes);
    try {
      expect(doc.getTextRange(0, 0, 0, 100)).toBe('가😀김민수 (서명)');
      expect([1, 2, 4, 5].map(i => JSON.parse(doc.getCharPropertiesAt(0, 0, i)).bold))
        .toEqual([false, true, true, false]);
    } finally { doc.free(); }
  });

  it('applies font, spacing and color to only the addressed part of a cell', async () => {
    const model = await parseNativeHwp(await binary('<p>기안</p><table><tr><td>가나다</td></tr></table>'));
    const changed = edit(model, 1, 1, 2, { bold: true, italic: true, fontSize: 9, letterSpacing: -0.45,
      highlight: true, strike: true, color: '#1234AB', underline: true });
    const saved = await serializeNativeHwp(changed);
    const doc = new HwpDocument(saved!.bytes);
    try {
      const props = (i: number) => JSON.parse(doc.getCellCharPropertiesAt(0, 1, 0, 0, 0, i));
      expect(props(0)).toMatchObject({ bold: false, fontSize: 1000, spacings: Array(7).fill(0) });
      expect(props(1)).toMatchObject({ bold: true, italic: true, underline: true, strikethrough: true,
        fontSize: 900, spacings: Array(7).fill(-5), textColor: '#1234ab', shadeColor: '#ffff00' });
      expect(props(2)).toEqual(props(0));
    } finally { doc.free(); }
  });

  it('rejects untracked projection, stale source, changed header and incorrect replay text', async () => {
    const model = await parseNativeHwp(await binary('<p>본문</p>'));
    expect(await serializeNativeHwp({ ...model, html: '<p>다른 내용</p>' })).toBeNull();
    expect(await serializeNativeHwp({ ...model, headerText: '새 머리글' })).toBeNull();
    const edited = edit(model, 0, 0, 2, '변경');
    expect(await serializeNativeHwp({ ...edited, originalBytes: await binary('<p>수정</p>') })).toBeNull();
    edited.native!.commands[0].expectedText = '오류';
    await expect(serializeNativeHwp(edited)).rejects.toThrow(/원문/);
  });

  it('blocks an otherwise successful engine export if a custom HWP stream would disappear', async () => {
    const source = CFB.read(await binary('<p>신청서</p>'), { type: 'array' });
    CFB.utils.cfb_add(source, '/CustomStorage/MyPrivateRecord', Buffer.from('preserve me'));
    const bytes = new Uint8Array(CFB.write(source, { type: 'buffer' }));
    const model = await parseNativeHwp(bytes);
    expect((await serializeNativeHwp(model))!.bytes).toEqual(bytes);
    await expect(serializeNativeHwp(edit(model, 0, 0, 3, '신청인'))).rejects.toThrow(/부가 데이터/);
  });

  it('targets nested cells using the full native control path', async () => {
    const seed = new HwpDocument(await binary('<p>안내</p><table><tr><td></td><td>유지</td></tr></table>'));
    let bytes: Uint8Array;
    try {
      seed.createTableInCellByPath(0, 1, '[{"controlIndex":0,"cellIndex":0,"cellParaIndex":0}]', 0,
        JSON.stringify({ rowCount: 1, colCount: 2, colWidths: [8700, 8700] }));
      bytes = seed.exportHwp();
    } finally { seed.free(); }
    const model = await parseNativeHwp(bytes);
    const index = model.native!.paragraphs.findIndex(p => p.layoutKey === '0/1/0/0/0/0/1/0');
    expect(index).toBeGreaterThan(0);
    const result = await serializeNativeHwp(edit(model, index, 0, 0, '완료'));
    const saved = await parseNativeHwp(result!.bytes);
    expect(saved.native!.paragraphs[index].text).toBe('완료');
    expect(saved.native!.paragraphs.at(-1)?.text).toBe('유지');
  });
});
