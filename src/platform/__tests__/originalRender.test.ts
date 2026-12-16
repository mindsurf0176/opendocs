import { afterEach, describe, expect, it, vi } from 'vitest';
import { createHash, webcrypto } from 'node:crypto';
import { PDFDocument } from 'pdf-lib';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { openDocumentFromBytes } from '../../formats';
import { writePackagePart } from '../../formats/packageXml';
import { editSheetCell } from '../../formats/spreadsheet';
import {
  createRenderBundle,
  importApplicationOutput,
  isOriginalFormat,
  originalApps,
  originalRendererAvailable,
  renderOriginalPdf,
  renderSource,
  supportsOriginalApp,
} from '../originalRender';

const digest = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');
const sample = { format: 'hwpx' as const, bytes: new Uint8Array([3, 9, 1]) };
const getSource = async () => sample;
const makePdf = async () => {
  const doc = await PDFDocument.create();
  doc.addPage([450, 720]);
  return doc.save();
};

describe('original app output', () => {
  afterEach(() => vi.unstubAllGlobals());
  it('only offers supported formats with source bytes', async () => {
    expect(Object.keys(originalApps)).toEqual(['docx', 'xlsx', 'pptx', 'hwpx', 'hwp']);
    for (const ext of ['toString', '__proto__', 'xls', 'pdf', 'docm'])
      expect(isOriginalFormat(ext)).toBe(false);
    const doc = await openDocumentFromBytes('sample.txt', sample.bytes);
    expect(supportsOriginalApp(doc)).toBe(false);
    await expect(renderSource(doc)).rejects.toThrow(/원본/);
  });

  it('uses original bytes when clean and serializes current edits in place without changing the original', async () => {
    const wb = new ExcelJS.Workbook();
    const sheet = wb.addWorksheet('Sample');
    sheet.getCell('A1').value = 'Name';
    sheet.getCell('A1').font = { bold: true };
    const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
    const before = digest(bytes);
    const doc = await openDocumentFromBytes('sample.xlsx', bytes);
    expect(supportsOriginalApp(doc)).toBe(true);
    expect(digest((await renderSource(doc)).bytes)).toBe(before);
    if (doc.payload.kind !== 'spreadsheet') throw Error('Unexpected payload');
    editSheetCell(doc.payload.data.sheets[0], 0, 0, 'Lee');
    const edited = await renderSource({ ...doc, dirty: true });
    expect(edited.format).toBe('xlsx');
    const check = new ExcelJS.Workbook();
    await check.xlsx.load(Uint8Array.from(edited.bytes).buffer);
    expect(check.worksheets[0].getCell('A1').value).toBe('Lee');
    expect(check.worksheets[0].getCell('A1').font.bold).toBe(true);
    expect(digest(bytes)).toBe(before);
  });

  it('preserves ZIP timestamps, metadata and directory entries for reproducible edits', async () => {
    const date = new Date('2020-06-04T12:04:56Z');
    const zip = new JSZip();
    zip.file('word/document.xml', 'before', { date, comment: 'source', createFolders: false, dosPermissions: 1 });
    const source = await zip.generateAsync({ type: 'uint8array' });
    const edit = async () => {
      const copy = await JSZip.loadAsync(source);
      writePackagePart(copy, 'word/document.xml', 'after');
      return copy.generateAsync({ type: 'uint8array' });
    };
    vi.useFakeTimers({ toFake: ['Date'] });
    try {
      const first = await edit();
      vi.setSystemTime(new Date('2040-12-05T09:00:00Z'));
      expect(await edit()).toEqual(first);
      const check = await JSZip.loadAsync(first);
      expect(Object.keys(check.files)).toEqual(['word/document.xml']);
      expect(check.file('word/document.xml')).toMatchObject({ date, comment: 'source', dosPermissions: 1 });
    } finally {
      vi.useRealTimers();
    }
  });

  it('carries the LibreOffice provider and exact source only for Office formats', async () => {
    vi.stubGlobal('crypto', webcrypto);
    const pdf = await makePdf();
    for (const format of ['docx', 'pptx', 'xlsx'] as const) {
      const source = { ...sample, format };
      const zip = await createRenderBundle(source, pdf, 'libreoffice');
      const res = await importApplicationOutput(zip, async () => source);
      expect(res).toEqual({ origin: 'bundle', pdf, source, engine: 'libreoffice' });
      expect(res.source).toBe(source);
    }
    await expect(createRenderBundle(sample, pdf, 'libreoffice')).rejects.toThrow(/묶음/);
    await expect(renderOriginalPdf(sample, undefined, 'libreoffice')).rejects.toThrow(/지원/);
  });

  it('never promotes a standalone PDF or launches a desktop app in a browser', async () => {
    vi.stubGlobal('window', {});
    const pdf = await makePdf();
    const source = vi.fn(getSource);
    expect(await importApplicationOutput(pdf, source)).toEqual({ origin: 'reference', pdf });
    expect(source).not.toHaveBeenCalled();
    expect(await originalRendererAvailable('hwpx')).toBe(false);
    await expect(renderOriginalPdf(sample)).rejects.toThrow(/실행/);
    await expect(importApplicationOutput(new TextEncoder().encode('%bad'), source)).rejects.toThrow(/PDF/);
  });

  it('refuses Office automation for embedded macros and linked resources', async () => {
    const invoke = vi.fn();
    vi.stubGlobal('window', { __TAURI_INTERNALS__: { invoke } });
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<Types/>');
    zip.file('word/document.xml', '<document/>');
    zip.file('word/vbaProject.bin', 'fixture');
    const render = async () =>
      renderOriginalPdf({
        format: 'docx',
        bytes: await zip.generateAsync({ type: 'uint8array' }),
      });
    await expect(render()).rejects.toThrow(/매크로/);
    zip.remove('word/vbaProject.bin');
    zip.file(
      'word/_rels/document.xml.rels',
      '<Relationships><Relationship Type="image" TargetMode="External"/></Relationships>',
    );
    await expect(render()).rejects.toThrow(/외부/);
    expect(invoke).not.toHaveBeenCalled();
  });

  it('binds both files and the exact app and format, including deflated Windows archives', async () => {
    vi.stubGlobal('crypto', webcrypto);
    const pdf = await makePdf();
    const bytes = await createRenderBundle(sample, pdf);
    const zip = await JSZip.loadAsync(bytes);
    const manifest = JSON.parse(await zip.file('render.json')!.async('text'));
    expect(manifest).toEqual({
      version: 1,
      provider: 'HWPFrame.HwpObject',
      format: 'hwpx',
      sourceSha256: digest(sample.bytes),
      pdfSha256: digest(pdf),
    });
    expect(await importApplicationOutput(bytes, getSource)).toEqual({ origin: 'bundle', pdf, source: sample, engine: 'office' });
    await expect(
      importApplicationOutput(bytes, async () => ({ ...sample, bytes: sample.bytes.slice(1) })),
    ).rejects.toThrow(/다른 파일/);
    const open = async () =>
      importApplicationOutput(
        await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
        getSource,
      );
    for (const patch of [{ version: 2 }, { format: 'hwp' }, { provider: 'Word.Application' }, { provider: 'LibreOffice' }, { provider: 'unknown' }]) {
      zip.file('render.json', JSON.stringify({ ...manifest, ...patch }));
      await expect(open()).rejects.toThrow(/묶음/);
    }
    zip.file('render.json', '\ufeff' + JSON.stringify(manifest));
    expect((await open()).pdf).toEqual(pdf);
    zip.file('output.pdf', pdf.slice(0, -2));
    await expect(open()).rejects.toThrow(/해시/);
    zip.file('render.json', ' '.repeat(50000));
    await expect(open()).rejects.toThrow(/크기/);
    zip.file('extra.xml', '');
    await expect(open()).rejects.toThrow(/묶음/);
  });
});
