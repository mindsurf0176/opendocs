import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { applyHwpxPaper } from '../hwpxPaper';
import { HwpDocument, initSync } from '@rhwp/core';
import { Document, Packer, Paragraph, Table, TableCell, TableLayoutType, TableRow, WidthType } from 'docx';
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { parseHwpx, serializeHwpx } from '../../formats/hwpx';
import { parseDocx } from '../../formats/docx';
import type { ParagraphAnchor } from '../../formats/nativeRich';
import { verifyFormLayout } from '../formLayout';
import { openDocxDocument } from '@silurus/ooxml/node';

vi.mock('@silurus/ooxml/node', async importOriginal => {
  const original = await importOriginal<typeof import('@silurus/ooxml/node')>();
  return { ...original, openDocxDocument: vi.fn(original.openDocxDocument) };
});

const bytes = Uint8Array.of(30, 31);
const field: ParagraphAnchor = {
  id: 'word/document.xml#0.1.0.1.0', part: 'word/document.xml', path: [0, 1, 0, 1, 0],
  layoutKey: '1/0/1/0', text: '성명', cell: { row: 0, col: 1 },
};
const run = {
  text: '성명', source: { story: 'body', path: [1, 0, 1, 0] },
  x: 52, y: 88, w: 20, h: 12, clips: [{ x: 50, y: 88, width: 80, height: 15 }],
};
const label = { ...run, source: { story: 'body', path: [1, 0, 0, 0] }, x: 10 };

function wordPage(runs: (typeof run)[], pageCount = 1, imageY = 15) {
  const doc = {
    pageCount, pageSize: () => ({ widthPt: 200, heightPt: 320 }),
    renderPage: vi.fn(async (_index, options) => {
      runs.forEach(r => options.onTextRun(r));
      const data = new Uint8ClampedArray(200 * 320 * 4);
      data[imageY * 200 * 4] = 255;
      return { width: 200, height: 320, getContext: () => ({ getImageData: () => ({ data }) }) };
    }),
    close: vi.fn(),
  };
  vi.mocked(openDocxDocument).mockResolvedValueOnce(doc as unknown as Awaited<ReturnType<typeof openDocxDocument>>);
  return doc;
}

describe('DOCX form geometry', () => {
  const check = () => verifyFormLayout('docx', bytes.slice(), bytes, [field], new Set([field.id]));

  it('suggests a minimum for a shorter single body line but still rejects shifted content', async () => {
    const body = { ...field, layoutKey: '0', path: [0, 0], cell: undefined };
    const head = { ...run, clips: [], source: { story: 'body', path: [0] }, y: 10 };
    const minimums = new Map<string, number>();
    const checkBody = () => verifyFormLayout('docx', bytes.slice(), bytes, [body], new Set([body.id]), minimums);
    wordPage([{ ...head, h: 13 }, label]);
    wordPage([head, { ...label, y: label.y - 1 }]);
    expect(await checkBody()).toContain('위치');
    expect(minimums.get(body.id)).toBe(260);
    wordPage([{ ...head, h: 13 }, { ...head, y: 23 }, label]);
    wordPage([head, { ...label, y: label.y - 1 }]);
    expect(await checkBody()).toContain('위치');
    expect(minimums.size).toBe(0);
  });

  it('allows typing into a blank without ignoring a duplicate label in another cell', async () => {
    const before = wordPage([label]);
    const after = wordPage([label, run]);
    expect(await check()).toBeNull();
    expect(before.close).toHaveBeenCalledOnce();
    expect(after.close).toHaveBeenCalledOnce();
    wordPage([label]);
    wordPage([{ ...label, x: 12 }, run]);
    expect(await check()).toContain('위치');
  }, 30_000);
  it('rejects an extra page, a shifted drawing and text clipped by a fixed cell', async () => {
    wordPage([label]);
    wordPage([label, run], 2);
    expect(await check()).toContain('쪽 수');
    wordPage([label]);
    wordPage([label, run], 1, 23);
    expect(await check()).toContain('위치');
    wordPage([label, run]);
    wordPage([label, { ...run, w: 90 }]);
    expect(await check()).toContain('벗어납니다');
    wordPage([label, run]);
    wordPage([label, { ...run, text: '성' }]);
    expect(await check()).toContain('벗어납니다');
  });
  it('blocks missing addresses and releases a partially loaded document on failure', async () => {
    wordPage([label]);
    wordPage([label]);
    expect(await check()).toContain('확인할 수 없습니다');
    wordPage([label]);
    wordPage([label, { ...run, text: '소속' }]);
    expect(await check()).toContain('확인할 수 없습니다');
    for (const text of ['성명성명', '성명기타', '기타성명']) {
      wordPage([label, run]);
      wordPage([label, { ...run, text }]);
      expect(await check()).toContain('확인할 수 없습니다');
    }
    const before = wordPage([label]);
    const after = wordPage([label, run]);
    after.renderPage.mockRejectedValueOnce(new Error('layout'));
    expect(await check()).toContain('비교하지 못했습니다');
    expect(before.close).toHaveBeenCalledOnce();
    expect(after.close).toHaveBeenCalledOnce();
  });

  it('detects a moved cell edge with stationary text and preserves the original text line', async () => {
    wordPage([label, run]);
    wordPage([{ ...label, clips: [{ ...label.clips[0], width: 70 }] }, run]);
    expect(await check()).toContain('위치');
    const body = { ...field, cell: undefined, layoutKey: '0' };
    const paragraph = { ...run, source: { story: 'body', path: [0] }, clips: [] };
    wordPage([paragraph]);
    wordPage([{ ...paragraph, y: paragraph.y + 13 }]);
    expect(await verifyFormLayout('docx', bytes.slice(), bytes, [body], new Set([body.id]))).toContain('원래 줄');
  });

  it('renders actual DOCX body and fixed-cell edits in Node, blocking a new line even on the last page', async () => {
    async function form(name: string, body: string) {
      const width = { type: WidthType.DXA, size: 3000 };
      const table = new Table({
        layout: TableLayoutType.FIXED, columnWidths: [3000, 3000],
        rows: [new TableRow({ children: ['성명', name].map(text =>
          new TableCell({ width, children: [new Paragraph(text)] })) })],
      });
      return Uint8Array.from(await Packer.toBuffer(new Document({
        sections: [{ children: [table, new Paragraph(body)] }],
      })));
    }
    const before = await form('', '원래 문구');
    const check = async (text: string) => {
      const after = await form('홍길동', text);
      const paragraphs = (await parseDocx(after)).native!.paragraphs;
      const ids = paragraphs.filter(p => p.cell?.col === 1 || !p.cell).map(p => p.id);
      return verifyFormLayout('docx', before, after, paragraphs, new Set(ids));
    };
    expect(await check('고친 문구')).toBeNull();
    expect(await check('긴 문장'.repeat(80))).toContain('원래 줄');
  }, 30_000);
});

describe('HWPX form layout with the installed rhwp engine', () => {
  beforeAll(() => {
    vi.stubGlobal('measureTextWidth', (_font: string, text: string) => text.length * 8);
    initSync({ module: readFileSync('node_modules/@rhwp/core/rhwp_bg.wasm') });
  });
  afterAll(() => vi.unstubAllGlobals());

  it('reads A3 without a column control without changing the HWPX or its table addresses', async () => {
    const part = 'Contents/section0.xml';
    const zip = await JSZip.loadAsync(await serializeHwpx('<p>본문</p><table><tr><td>내용</td></tr></table>'));
    const section = (await zip.file(part)!.async('string'))
      .replace('width="59528" height="84188"', 'width="84189" height="119055"');
    expect(section).toContain('<hp:colPr');
    for (const hasColumn of [true, false]) {
      zip.file(part, hasColumn ? section : section.replace(/<hp:ctrl><hp:colPr[^>]*\/><\/hp:ctrl>/, ''));
      const bytes = await zip.generateAsync({ type: 'uint8array' });
      const original = bytes.slice();
      const doc = new HwpDocument(bytes);
      try {
        if (hasColumn) expect(JSON.parse(doc.getPageDef(0)).width).toBe(84189);
        const layout = () => JSON.parse(doc.getPageControlLayout(0));
        const before = layout();
        expect(before.controls.length).toBeGreaterThan(0);
        await applyHwpxPaper(doc, bytes);
        expect(JSON.parse(doc.getPageDef(0))).toMatchObject({ width: 84189, height: 119055 });
        expect(JSON.parse(doc.getPageInfo(0)).width).toBeCloseTo(1122.5, 0);
        expect(layout().controls.map((c: {controlIdx: number}) => c.controlIdx))
          .toEqual(before.controls.map((c: {controlIdx: number}) => c.controlIdx));
        expect(bytes).toEqual(original);
      } finally { doc.free(); }
    }
  });

  it('accepts a short entry in a blank cell and detects a growing row', async () => {
    const form = (text: string) => serializeHwpx(
      `<table><tr><td>성명</td><td>${text}</td></tr></table><p>확인</p>`,
    );
    const before = await form('');
    const check = async (text: string) => {
      const after = await form(text);
      const paragraphs = (await parseHwpx(after)).native!.paragraphs;
      const input = paragraphs.find(p => p.cell?.col === 1)!;
      return verifyFormLayout('hwpx', before, after, paragraphs, new Set([input.id]));
    };
    expect(await check('김민수')).toBeNull();
    expect(await check('가'.repeat(120))).toMatch(/위치|벗어납니다/);
  }, 30_000);

  it('checks actual HWP and HWPX body lines, including an empty input', async () => {
    for (const format of ['hwpx', 'hwp'] as const) {
      const sample = async (text: string) => {
        const xml = await serializeHwpx(`<p>${text}</p>`);
        const paragraphs = (await parseHwpx(xml)).native!.paragraphs;
        if (format === 'hwpx') return { bytes: xml, paragraphs };
        const native = new HwpDocument(xml);
        try { return { bytes: native.exportHwp(), paragraphs }; }
        finally { native.free(); }
      };
      const original = await sample('원문');
      const check = async (text: string) => {
        const next = await sample(text);
        return verifyFormLayout(format, original.bytes, next.bytes, next.paragraphs, new Set([next.paragraphs[0].id]));
      };
      expect(await check('수정문')).toBeNull();
      expect(await check('')).toBeNull();
      expect(await check('너무 긴 문장'.repeat(60))).toMatch(/원래 줄|쪽 수/);
    }
  }, 30_000);
});
