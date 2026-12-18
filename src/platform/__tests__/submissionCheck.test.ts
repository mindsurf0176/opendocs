import { webcrypto } from 'node:crypto';
import JSZip from 'jszip';
import { PDFDocument } from 'pdf-lib';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { openDocumentFromBytes } from '../../formats';
import { serializeDocx } from '../../formats/docx';
import { serializeHwpx } from '../../formats/hwpx';
import { serializeXlsx } from '../../formats/spreadsheet';
import { compareSaveBytes, MAX_COMPARE_BYTES, type FileSnapshot } from '../saveComparison';
import { checkSubmission } from '../submissionCheck';
import { checkPackage, TooLarge } from '../proofPackage';

const snapshot = (bytes: Uint8Array, format: FileSnapshot['format'] = 'docx'): FileSnapshot => ({ name: 'a.' + format, format, bytes });
const check = async (bytes: Uint8Array, format: FileSnapshot['format']) =>
  checkSubmission(await openDocumentFromBytes('a.' + format, bytes), undefined, new AbortController().signal, () => {});
afterEach(() => vi.unstubAllGlobals());

describe('pre-submission proof', () => {
  it.each(['docx','hwpx'] as const)('serializes and reopens a dirty %s before saving', async format => {
    const encode = format === 'docx' ? serializeDocx : serializeHwpx;
    const bytes = await encode('<p>원문</p>');
    const doc = await openDocumentFromBytes('a.' + format, bytes, { layoutLocked: false });
    if (doc.payload.kind !== 'rich') throw Error();
    doc.payload.data.html = '<p>수정</p>';
    doc.dirty = true;
    const result = await checkSubmission(doc, undefined, new AbortController().signal, () => {});
    expect(result.comparison).toMatchObject({ state: 'compared', changes: [{ before: '원문', after: '수정' }] });
    expect(doc.dirty).toBe(true);
    expect(doc.payload.data.originalBytes).toEqual(bytes);
  });
  it('checks real DOCX blank and signature candidates without modifying the input', async () => {
    const bytes = await serializeDocx('<p>TODO</p><table><tr><td>서명</td><td></td></tr><tr><td>주소</td><td></td></tr></table>');
    const backup = bytes.slice();
    const result = await check(bytes, 'docx');
    expect(result.comparison).toMatchObject({ state: 'compared', identical: true });
    expect(result.fields.some(f => f.label.includes('서명') && f.target?.sourceId)).toBe(true);
    expect(result.fields.some(f => f.label.includes('주소') && f.target?.sourceId)).toBe(true);
    expect(result.fields.some(f => f.label.includes('TODO'))).toBe(true);
    expect(bytes).toEqual(backup);
  });
  it('reads required and signature widgets on page two of an actual PDF', async () => {
    const pdf = await PDFDocument.create();
    pdf.addPage();
    const page = pdf.addPage();
    const form = pdf.getForm();
    const field = form.createTextField('email');
    field.enableRequired();
    field.addToPage(page);
    form.createTextField('Signature').addToPage(page);
    const checked = form.createCheckBox('checked');
    checked.addToPage(page);
    checked.check();
    const result = await check(await pdf.save(), 'pdf');
    expect(result.fields.filter(f => f.target?.page === 2).map(f => f.label)).toEqual([
      expect.stringContaining('email'), expect.stringContaining('Signature'),
    ]);
  });
  it('detects hidden rows and print changes separately from content, using one-based sheet targets', async () => {
    const bytes = await serializeXlsx({ activeSheetIndex: 0, sheets: [{ name: 'Data', id: '1', rowCount: 2, colCount: 2, cells: { '0:0': { raw: '123' } } }] });
    const zip = await JSZip.loadAsync(bytes);
    const path = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(path)!.async('string');
    zip.file(path, xml.replace('<row ', '<row hidden="1" ').replace('>123<', '>321<').replace(/<pageMargins[^>]*\/>/, '<pageMargins left="2" right="1" top="1" bottom="1" header="0" footer="0"/>'));
    const r = await compareSaveBytes(snapshot(bytes,'xlsx'), snapshot(await zip.generateAsync({type:'uint8array'}),'xlsx'));
    expect(r).toMatchObject({ state: 'compared', changes: [{ target: { sheet: 1, cell: 'A1' } }] });
    if (r.state === 'compared') {
      expect(r.issues?.some(x => x.label.includes('숨김'))).toBe(true);
      expect(r.structure?.changes.some(x => x.location.includes('여백'))).toBe(true);
    }
  });
  it('compares a valid stored DOCX over 8 MiB, including media bytes and table structure', async () => {
    vi.stubGlobal('crypto', webcrypto);
    const doc = await serializeDocx('<p>원본</p><table><tr><td>값</td></tr></table>');
    const zip = await JSZip.loadAsync(doc);
    const media = new Uint8Array(MAX_COMPARE_BYTES + 1);
    zip.file('word/media/object.bin', media);
    const first = await zip.generateAsync({type:'uint8array'});
    media[media.length - 1] = 1;
    const path = 'word/document.xml';
    const xml = await zip.file(path)!.async('string');
    zip.file(path, xml.replace('원본','수정').replace('<w:tbl>', '<w:tbl w:foo="1">'));
    const r = await compareSaveBytes(snapshot(first), snapshot(await zip.generateAsync({type:'uint8array'})));
    expect(r).toMatchObject({ state: 'compared', changes: [{ before: '원본', after: '수정' }] });
    if (r.state === 'compared') {
      expect(r.structure?.changes.some(x => x.location.includes('object.bin'))).toBe(true);
      expect(r.structure?.changes.some(x => x.location.includes('표·'))).toBe(true);
    }
  }, 15000);
  it('rejects oversized expanded XML and forged uncompressed sizes before opening', async () => {
    const zip = new JSZip();
    zip.file('file.xml', 'x'.repeat(7 * 1024 * 1024));
    const bytes = await zip.generateAsync({type:'uint8array', compression:'DEFLATE'});
    await expect(checkPackage(snapshot(bytes))).rejects.toThrow(TooLarge);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
    const directory = view.getUint32(bytes.length - 6, true);
    view.setUint32(directory + 24, 128, true);
    await expect(checkPackage(snapshot(bytes))).rejects.toThrow(TooLarge);
  });
  it('cancels an in-flight comparison and retains differences at the end of a large text file', async () => {
    const a = new Uint8Array(MAX_COMPARE_BYTES + 20).fill(65);
    const b = a.slice();
    b[b.length - 1] = 66;
    const controller = new AbortController();
    const task = compareSaveBytes(snapshot(a,'text'), snapshot(b,'text'), controller.signal);
    controller.abort();
    expect(await task).toEqual({ state:'cancelled' });
    expect(await compareSaveBytes(snapshot(a,'text'), snapshot(b,'text'))).toMatchObject({ state: 'compared', changes: [{ after: expect.stringMatching(/B$/) }] });
  });

  it('builds categorized checklist items with deterministic IDs and detects signed vs unsigned PDF signature widgets', async () => {
    const { PDFName, PDFDict, PDFString } = await import('pdf-lib');
    const pdf = await PDFDocument.create();
    const page = pdf.addPage();
    const form = pdf.getForm();
    form.createTextField('Applicant Name').addToPage(page);

    // Build an empty signature dictionary (unsigned) and a signed signature dictionary (with /V)
    const sigUnsignedDict = pdf.context.obj({
      FT: PDFName.of('Sig'),
      T: PDFString.of('UnsignedApproval'),
      Type: PDFName.of('Annot'),
      Subtype: PDFName.of('Widget'),
      Rect: [50, 50, 150, 80],
      P: page.ref,
    });
    const sigUnsignedRef = pdf.context.register(sigUnsignedDict);

    const vDict = PDFDict.withContext(pdf.context);
    vDict.set(PDFName.of('Type'), PDFName.of('Sig'));
    const sigSignedDict = pdf.context.obj({
      FT: PDFName.of('Sig'),
      T: PDFString.of('SignedApproval'),
      Type: PDFName.of('Annot'),
      Subtype: PDFName.of('Widget'),
      Rect: [200, 50, 300, 80],
      P: page.ref,
      V: pdf.context.register(vDict),
    });
    const sigSignedRef = pdf.context.register(sigSignedDict);

    const annots = page.node.Annots();
    if (annots) {
      annots.push(sigUnsignedRef);
      annots.push(sigSignedRef);
    }
    const acro = form.acroForm.dict.get(PDFName.of('Fields'));
    if (acro && 'push' in acro) {
      (acro as { push: (x: unknown) => void }).push(sigUnsignedRef);
      (acro as { push: (x: unknown) => void }).push(sigSignedRef);
    }

    const bytes = await pdf.save();
    const r1 = await check(bytes, 'pdf');
    const r2 = await check(bytes, 'pdf');

    expect(r1.checklist.map((c) => c.id)).toEqual(r2.checklist.map((c) => c.id));
    expect(r1.checklist.some((c) => c.category === 'blank' && c.label.includes('Applicant Name'))).toBe(true);
    const unsignedItem = r1.checklist.find((c) => c.label.includes('UnsignedApproval'));
    const signedItem = r1.checklist.find((c) => c.label.includes('SignedApproval'));
    expect(unsignedItem).toMatchObject({ category: 'signature', severity: 'warning' });
    expect(signedItem).toMatchObject({ category: 'signature', severity: 'info' });
  });
});
