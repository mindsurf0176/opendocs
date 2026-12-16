// @vitest-environment node
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { degrees, PDFDocument, PDFName, PDFNumber, PDFString, rgb } from 'pdf-lib';
import { parsePdf, serializePdf } from '../pdf';
import { editPdfOriginal, type PdfOriginalItem } from '../pdfOriginal';
import type { PdfModel } from '../../types/document';

async function make(signed = false): Promise<PdfModel> {
  const doc = await PDFDocument.create();
  const page = doc.addPage([300, 360]);
  page.drawText('Form name', { x: 20, y: 302, size: 16 });
  page.drawText('Unchanged', { x: 160, y: 302, size: 16 });
  page.drawRectangle({ x: 20, y: 245, width: 100, height: 22, color: rgb(1, 0, 0) });
  const form = doc.getForm();
  form.createCheckBox('checked').addToPage(page, { x: 40, y: 194, width: 12, height: 12 });
  const text = form.createTextField('customer');
  text.setText('ABC');
  text.addToPage(page, { x: 40, y: 130, width: 170, height: 30 });
  doc.addPage([400, 340]).drawText('Page 2', { x: 20, y: 100, size: 12 });
  if (signed) doc.catalog.set(PDFName.of('Perms'), PDFString.of('protected'));
  const bytes = await doc.save();
  return { ...(await parsePdf(bytes)), layoutLocked: true };
}
function change(doc: PdfModel, kind: PdfOriginalItem['kind'], value: string) {
  const original = doc.original!;
  const { target, value: expectedValue } = original.items.find((i) => i.kind === kind)!;
  return editPdfOriginal(doc, {
    op: 'pdf_edit_original',
    revision: original.revision,
    target,
    expectedValue,
    value,
  });
}
describe('PDF source edits', () => {
  it('preserves unedited bytes, validates targets and blocks unsafe input', async () => {
    const model = await make();
    expect(await serializePdf(model)).toEqual(model.sourceBytes);
    expect(model.original!.items.map((i) => i.kind)).toEqual([
      'text',
      'text',
      'fill',
      'text',
      'checkbox',
      'field',
    ]);
    const changed = change(model, 'text', 'new');
    expect(() => change(changed, 'text', 'overwritten')).toThrow(/위치/);
    await expect(serializePdf(change(model, 'text', '한글'))).rejects.toThrow(/글꼴/);
    await expect(serializePdf(change(model, 'text', 'W'.repeat(40)))).rejects.toThrow(/벗어/);
    await expect(serializePdf({ ...model, pages: model.pages.slice(1) })).rejects.toThrow(/쪽 수/);
    expect((await make(true)).original!.items).toEqual([]);
  });
  it('rewrites existing text, path and widgets, checks the other page, and keeps a real form', async () => {
    let doc = await make();
    doc = change(doc, 'text', 'App name');
    doc = change(doc, 'field', 'Paul');
    doc = change(doc, 'checkbox', 'true');
    doc = change(doc, 'fill', '#2288dd');
    const bytes = await serializePdf(doc);
    const reopened = await parsePdf(bytes);
    expect(reopened.original!.items.map((i) => i.value)).toEqual([
      'App name',
      'Unchanged',
      '#2288dd',
      'Page 2',
      'true',
      'Paul',
    ]);
    const form = (await PDFDocument.load(bytes)).getForm();
    expect(form.getCheckBox('checked').isChecked()).toBe(true);
    expect(form.getTextField('customer').getText()).toBe('Paul');
  }, 15000);
  it('keeps Korean input editable across two saves and checks the form font and space', async () => {
    const doc = await make();
    const options = { unicodeFontBytes: readFileSync('src/assets/fonts/NotoSansKR-PrintText.woff') };
    const set = (m: PdfModel, value: string) => serializePdf(change(m, 'field', value), options);
    const first = await set(doc, '홍길동');
    const opened = await parsePdf(first);
    expect(opened.original!.items.find(item => item.kind === 'field')?.value).toBe('홍길동');
    const second = await set({ ...opened, layoutLocked: true }, '김민수');
    const get = async (bytes: Uint8Array) => (await PDFDocument.load(bytes)).getForm().getTextField('customer');
    expect((await get(second)).getText()).toBe('김민수');
    // An intact /V and ToUnicode map can still hide corrupt glyph offsets.
    // Reopen the saved appearance and check for ink in *each* syllable.
    const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const { createRequire } = await import('node:module');
    const standardFontDataUrl = createRequire(import.meta.url).resolve('pdfjs-dist/package.json')
      .replace(/package\.json$/, 'standard_fonts/');
    for (const bytes of [first, second]) {
      const task = getDocument({ data: Uint8Array.from(bytes), standardFontDataUrl });
      try {
        const pdf = await task.promise;
        const page = await pdf.getPage(1);
        const viewport = page.getViewport({ scale: 1 });
        const factory = pdf.canvasFactory as {
          create(w: number, h: number): { context: CanvasRenderingContext2D };
          destroy(surface: { context: CanvasRenderingContext2D }): void;
        };
        const surface = factory.create(viewport.width, viewport.height);
        try {
          await page.render({ viewport, canvasContext: surface.context }).promise;
          for (const x of [44, 65, 86]) {
            const pixels = surface.context.getImageData(x, 203, 17, 24).data;
            expect(pixels.filter((v, i) => i % 4 === 0 && v < 160).length).toBeGreaterThan(20);
          }
        } finally { factory.destroy(surface); }
      } finally { await task.destroy(); }
    }
    expect((await get(second)).acroField.getDefaultAppearance()).toBe((await get(doc.sourceBytes)).acroField.getDefaultAppearance());
    await expect(set(doc, '가나다'.repeat(60))).rejects.toThrow(/벗어/);
    await expect(set(doc, '🧩')).rejects.toThrow(/글꼴/);
  }, 20000);
  it('retains a selectable text target after fitting a wider value', async () => {
    const model = await make();
    const bytes = await serializePdf(change(model, 'text', 'Warm name'));
    const reopened = await parsePdf(bytes);
    expect(reopened.original!.items[0].value).toBe('Warm name');
    expect(
      (await parsePdf(await serializePdf(change(reopened, 'text', 'OK')))).original!.items[0].value,
    ).toBe('OK');
  }, 15000);
});

describe('PDF annotation placement', () => {
  it('keeps a highlight at the same visible location with a CropBox offset, page rotation and UserUnit', async () => {
    const doc = await PDFDocument.create();
    for (const angle of [0, 90, 180, 270]) {
      const sheet = doc.addPage([300, 520]);
      sheet.setCropBox(35, 45, 200, 400);
      sheet.setRotation(degrees(angle));
      sheet.node.set(PDFName.of('UserUnit'), PDFNumber.of(1.5));
    }
    const model = await parsePdf(await doc.save());
    model.annotations = model.pages.map(({ id }) => ({
      id: 'highlight-' + id, pageId: id, type: 'highlight', x: 0.1, y: 0.2, w: 0.2, h: 0.1, color: '#FF0000',
    }));
    const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const task = getDocument({ data: Uint8Array.from(await serializePdf(model)) });
    try {
      const pdf = await task.promise;
      for (let n = 1; n <= 4; n++) {
        const page = await pdf.getPage(n);
        const viewport = page.getViewport({ scale: 1 });
        const { width, height } = viewport;
        const factory = pdf.canvasFactory as {
          create(w: number, h: number): { context: CanvasRenderingContext2D };
          destroy(surface: { context: CanvasRenderingContext2D }): void;
        };
        const surface = factory.create(width, height);
        try {
          await page.render({ viewport, canvasContext: surface.context, background: 'white' }).promise;
          const data = surface.context.getImageData(0, 0, width, height).data;
          let changed = 0, outside = 0;
          for (let i = 0; i < data.length; i += 4) {
            if (data[i + 1] > 225) continue;
            changed++;
            const x = (i / 4 % width + 0.5) / width, y = (Math.floor(i / 4 / width) + 0.5) / height;
            if (x < 0.1 || x > 0.3 || y < 0.2 || y > 0.3) outside++;
          }
          expect(outside).toBe(0);
          expect(changed).toBe(width * height * 0.02);
        } finally { factory.destroy(surface); }
      }
    } finally { await task.destroy(); }
  }, 15000);
});
