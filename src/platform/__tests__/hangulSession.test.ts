import { readFileSync } from 'node:fs';
import { HwpDocument, initSync } from '@rhwp/core';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { parseHwpx, serializeHwpx } from '../../formats/hwpx';
import { HangulSession, hangulKey, sourceKey } from '../hangulSession';
import { convertHwpToHwpxViaRhwp, renderHangulBytesProgressive } from '../rhwpRenderer';

async function sectionParagraphs(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('Contents/section0.xml')!.async('string');
  const section = new DOMParser().parseFromString(xml, 'application/xml');
  return Array.from(section.getElementsByTagNameNS('*', 'p'));
}

describe('Hangul layout session using the installed rhwp WASM', () => {
  beforeAll(() => {
    vi.stubGlobal('measureTextWidth', (_font: string, text: string) => text.length * 8);
    initSync({ module: readFileSync('node_modules/@rhwp/core/rhwp_bg.wasm') });
  });
  afterAll(() => vi.unstubAllGlobals());

  it('defers SVGs while preserving the complete search index and stops painting after abort', async () => {
    const bytes = await serializeHwpx(Array.from({ length: 160 }, (_, i) => `<p>한글문단${i}</p>`).join(''));
    const before = bytes.slice();
    const controller = new AbortController();
    const result = await renderHangulBytesProgressive(bytes, {
      deferSvg: true, signal: controller.signal, onSession: () => {},
    });
    expect(result.pages.length).toBeGreaterThan(1);
    expect(result.pages.every(page => !page.svg && page.width > 0 && page.height > 0)).toBe(true);
    expect(result.pages.map(page => page.plainText).join('')).toContain('한글문단159');
    const last = result.pages.at(-1)!;
    const svg = last.renderSvg!();
    expect(svg).toContain('<svg');
    expect(last.renderSvg!()).toBe(svg);
    controller.abort();
    expect(last.renderSvg!()).toBe('');
    expect(bytes).toEqual(before);
  });
  it('releases the document if a progressive render callback fails', async () => {
    const bytes = await serializeHwpx('<p>본문</p>');
    let session!: HangulSession;
    await expect(renderHangulBytesProgressive(bytes, {
      onSession: (s) => { session = s; },
      onPagesChunk: () => { throw new Error('render interrupted'); },
    })).rejects.toThrow('render interrupted');
    expect(session.disposed).toBe(true);
    expect(session.pageRuns(0)).toEqual([]);
  });

  it('keeps the native document live through render and abort, with distinct empty and repeated cell anchors', async () => {
    const bytes = await serializeHwpx('<table><tr><td></td><td>이름</td><td>이름</td></tr></table>');
    const paragraphs = await sectionParagraphs(bytes);
    const controller = new AbortController();
    let session!: HangulSession;
    const result = await renderHangulBytesProgressive(bytes, {
      signal: controller.signal, onSession: (s) => { session = s; },
    });
    expect(result.pageCount).toBe(1);
    const cells = session.pageRuns(0).filter((r) => r.cell);
    expect(cells.map((r) => r.text)).toEqual(['', '이름', '이름']);
    expect(cells.map((r) => sourceKey(r.source))).toEqual(paragraphs.slice(1).map((p) => hangulKey(p, 0)));
    for (const [index, run] of cells.entries()) {
      expect(run.cell!.col).toBe(index);
      expect(run.cell!.width).toBeGreaterThan(0);
      const hit = session.hitTest(0, run.x + 1, run.y + run.height / 2);
      expect(hit).toEqual(run.source);
      expect(session.cursorRect(hit!, 0)?.x).toBeCloseTo(run.x, 0);
    }
    controller.abort();
    expect(session.pageRuns(0)).toEqual([]);
    expect(session.hitTest(0, cells[0].x, cells[0].y)).toBeNull();
    expect(session.cursorRect(cells[0].source)).toBeNull();
    session.dispose();
  });

  it('uses UTF-16 offsets in body and cells and excludes repeated header/footer decorations', async () => {
    const bytes = await serializeHwpx('<p>가😀<strong>나</strong></p><table><tr><td>가😀<strong>나</strong></td></tr></table>',
      { headerText: '머리글', footerText: '바닥글' });
    const session = new HangulSession(new HwpDocument(bytes));
    try {
      const painted = session.pageRuns(0);
      expect(painted.map((r) => r.text).join('')).toBe('가😀나가😀나');
      const last = painted.filter((r) => r.text === '나');
      expect(last).toHaveLength(2);
      for (const run of last) {
        expect(run.source.charOffset).toBe(3);
        expect(session.cursorRect(run.source)?.x).toBeCloseTo(run.x, 0);
        expect(session.cursorRect({ ...run.source, charOffset: 2 })).toBeNull();
        expect(session.hitTest(0, run.x + 1, run.y + run.height / 2)).toEqual(run.source);
      }
    } finally { session.dispose(); }
  });

  it.each([1, 2])('resolves nested table paths with %i leading section/column controls', async controlIndex => {
    let raw = await serializeHwpx('<table><tr><td></td><td>유지</td></tr></table>');
    if (controlIndex === 1) {
      const zip = await JSZip.loadAsync(raw);
      const part = 'Contents/section0.xml';
      const section = await zip.file(part)!.async('string');
      zip.file(part, section.replace(/<hp:ctrl><hp:colPr[^>]*\/><\/hp:ctrl>/, ''));
      raw = await zip.generateAsync({ type: 'uint8array' });
    }
    const doc = new HwpDocument(raw);
    let bytes: Uint8Array;
    try {
      const cell = [{ controlIndex, cellIndex: 0, cellParaIndex: 0 }];
      doc.createTableInCellByPath(0, 0, JSON.stringify(cell), 0,
        JSON.stringify({ rowCount: 1, colCount: 2, colWidths: [8700, 8700] }));
      bytes = doc.exportHwpx();
    } finally { doc.free(); }
    const paragraphs = await sectionParagraphs(bytes);
    const session = new HangulSession(new HwpDocument(bytes));
    try {
      const nested = session.pageRuns(0).filter((r) => r.source.cellPath.length === 2);
      expect(nested).toHaveLength(2);
      for (const [index, run] of nested.entries()) {
        expect(sourceKey(run.source)).toBe(hangulKey(paragraphs[2 + index], 0));
        expect(run.cell?.col).toBe(index);
        const hit = session.hitTest(0, run.x + 2, run.y + 3);
        expect(hit).toEqual(run.source);
        expect(session.cursorRect(hit!)?.x).toBeCloseTo(run.x, 0);
      }
    } finally { session.dispose(); }
  });

  it('maps converted binary HWP cells to the native model of that exact revision', async () => {
    const raw = await serializeHwpx('<table><tr><td colspan="2">항목</td></tr><tr><td>항목</td><td></td></tr></table>');
    const original = new HwpDocument(raw);
    let binary: Uint8Array;
    try { binary = original.exportHwp(); }
    finally { original.free(); }
    const converted = await convertHwpToHwpxViaRhwp(binary);
    expect(converted).not.toBeNull();
    const model = await parseHwpx(converted!);
    const session = new HangulSession(new HwpDocument(converted!));
    try {
      const cells = session.pageRuns(0).filter((r) => r.cell);
      expect(cells.map((r) => r.text)).toEqual(['항목', '항목', '']);
      const targets = model.native!.paragraphs.filter((p) => p.cell);
      expect(cells.map((r) => sourceKey(r.source))).toEqual(targets.map((p) => p.layoutKey));
    } finally { session.dispose(); }
  });
});
