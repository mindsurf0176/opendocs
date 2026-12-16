import { beforeAll, describe, expect, it } from 'vitest';
import { layoutFont, registerLayoutFont } from './layoutFont';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import { parsePptx, serializePptx } from '../../formats/pptx';
import { editSheetCell, parseXlsx, serializeXlsx } from '../../formats/spreadsheet';
import { verifyPptxLayout, verifyXlsxLayout } from '../sheetSlideLayout';

async function slides() {
  const doc = new PptxGenJS();
  const page = doc.addSlide();
  page.addText('Name', { x: 1, y: 1, w: 2, h: 0.42, fontSize: 16, fontFace: layoutFont });
  page.addTable([[{ text: 'Label' }, { text: 'Value' }]], { x: 1, y: 2, w: 4, colW: [2, 2], rowH: 0.55, fontSize: 16 });
  page.addShape(doc.ShapeType.rect, { x: 1, y: 3, w: 2, h: 0.7, fill: { color: '1368af' } });
  doc.addSlide().addText('Fixed', { x: 0, y: 0, w: 5, h: 1 });
  const source = new Uint8Array(await doc.write({ outputType: 'arraybuffer' }) as ArrayBuffer);
  return { source, model: { ...await parsePptx(source), layoutLocked: true } };
}

async function sheet() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('양식');
  ws.getCell('A1').value = 'Label';
  ws.getCell('B1').value = 'Name';
  ws.getCell('C1').value = 'Total';
  ws.getCell('A2').value = 'Longer';
  ws.mergeCells('A2:C2');
  ws.getCell('A3').value = 'Short';
  ws.getCell('A3').alignment = { wrapText: true };
  const source = new Uint8Array(await wb.xlsx.writeBuffer());
  return { source, wb, model: { ...await parseXlsx(source), layoutLocked: true } };
}

describe('PPTX locked save', () => {
  beforeAll(registerLayoutFont);

  it('fits a normal table entry, catches table clipping and rejects shape overflow before write', async () => {
    const { source, model } = await slides();
    expect(await serializePptx(model)).toBe(model.originalBytes);
    const name = model.slides[0].elements.find(el => el.text === 'Name')!;
    const table = model.slides[0].elements.find(el => el.type === 'table')!;
    table.tableRows![0][1] = '정상';
    const saved = await serializePptx(model);
    expect((await parsePptx(saved)).slides[0].elements.find(el => el.type === 'table')!.tableRows![0][1]).toBe('정상');
    table.tableRows![0][1] = '테이블'.repeat(25);
    await expect(serializePptx(model)).rejects.toThrow(/1번 슬라이드.*표/);
    table.tableRows![0][1] = 'Value';
    name.text = 'Too much text '.repeat(30);
    await expect(serializePptx(model)).rejects.toThrow(/1번 슬라이드.*도형/);
    expect(model.originalBytes).toEqual(source);
    const copy = await serializePptx({ ...model, layoutLocked: false });
    expect((await parsePptx(copy)).slides[0].elements[0].text?.trim()).toBe(name.text.trim());
  }, 30_000);

  it('fits a small overrun by adjusting only new glyphs, then renders the final bytes again', async () => {
    const { source, model } = await slides();
    const name = model.slides[0].elements.find(el => el.text === 'Name')!;
    name.text = 'NWWWWWWWWW';
    const plain = await serializePptx({ ...model, layoutLocked: false });
    expect(await verifyPptxLayout(source, plain)).toMatch(/도형/);
    const notes: string[] = [];
    const saved = await serializePptx(model, { onFit: note => notes.push(note) });
    expect(notes).toHaveLength(1);
    expect(await verifyPptxLayout(source, saved)).toBeNull();
    const zip = await JSZip.loadAsync(saved);
    const doc = new DOMParser().parseFromString(await zip.file('ppt/slides/slide1.xml')!.async('string'), 'application/xml');
    const [label, inserted] = Array.from(doc.getElementsByTagNameNS('*', 'r'));
    expect(label.textContent).toBe('N');
    const props = label.getElementsByTagNameNS('*', 'rPr')[0];
    expect(props.getAttribute('sz')).toBe('1600');
    expect(props.getAttribute('spc')).toBeNull();
    expect(inserted.textContent).toBe('WWWWWWWWW');
    expect(Number(inserted.getElementsByTagNameNS('*', 'rPr')[0].getAttribute('spc'))).toBeLessThan(0);
  }, 30_000);

  it('checks pixels around edited text, including non-text drawings', async () => {
    const { source } = await slides();
    const zip = await JSZip.loadAsync(source);
    const part = 'ppt/slides/slide1.xml';
    const xml = await zip.file(part)!.async('string');
    zip.file(part, xml.replace('Name', 'Bob').replace(/1368af/i, 'bb5522'));
    expect(await verifyPptxLayout(source, await zip.generateAsync({ type: 'uint8array' }))).toMatch(/수정하지 않은 영역/);
  }, 30_000);
});

describe('XLSX locked save', () => {
  it('uses the full merged area, rejects clipped text and wrapped rows but allows explicit unlocked copies', async () => {
    const { source, model } = await sheet();
    const ws = model.sheets[0];
    editSheetCell(ws, 1, 0, 'Name Jane (sign)');
    const saved = await serializeXlsx(model);
    expect((await parseXlsx(saved)).sheets[0].cells['1:0'].raw).toBe('Name Jane (sign)');
    editSheetCell(ws, 2, 0, 'Too many words for one line');
    await expect(serializeXlsx(model)).rejects.toThrow(/양식!A3/);
    editSheetCell(ws, 2, 0, 'Short');
    const value = 'N'.repeat(60);
    editSheetCell(ws, 0, 1, value);
    await expect(serializeXlsx(model)).rejects.toThrow(/양식!B1/);
    expect(model.originalBytes).toEqual(source);
    const copy = await serializeXlsx(model, { allowRebuild: true });
    expect((await parseXlsx(copy)).sheets[0].cells['0:1'].raw).toBe(value);
  }, 30_000);

  it('uses a private shrink-to-fit XF for a wholly new label, leaving other cells on the original XF', async () => {
    const { source, model } = await sheet();
    editSheetCell(model.sheets[0], 0, 1, 'WWWWW');
    const plain = await serializeXlsx({ ...model, layoutLocked: false });
    expect(await verifyXlsxLayout(source, plain)).toMatch(/양식!B1/);
    const notes: string[] = [];
    const bytes = await serializeXlsx(model, { onFit: note => notes.push(note) });
    expect(notes).toHaveLength(1);
    const book = new ExcelJS.Workbook();
    await book.xlsx.load(bytes as unknown as Parameters<typeof book.xlsx.load>[0]);
    const ws = book.getWorksheet('양식')!;
    expect(ws.getCell('B1').alignment.shrinkToFit).toBe(true);
    expect(ws.getCell('B1').text).toBe('WWWWW');
    expect(ws.getCell('C1').alignment?.shrinkToFit).toBeFalsy();
    editSheetCell(model.sheets[0], 0, 1, 'NameWW');
    await expect(serializeXlsx(model)).rejects.toThrow(/양식!B1/);
  }, 30_000);

  it('checks recalculated formula display values and allows a same-width money update', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('예산');
    ws.getCell('B2').value = 2;
    ws.getCell('C2').value = 50000;
    ws.getCell('D2').value = { formula: 'B2*C2', result: 100000 };
    ws.getCell('D2').numFmt = '#,##0"원"';
    const model = await parseXlsx(new Uint8Array(await wb.xlsx.writeBuffer()));
    editSheetCell(model.sheets[0], 1, 1, '5');
    editSheetCell(model.sheets[0], 2, 0, '네트워크');
    await serializeXlsx({ ...model, layoutLocked: true });
  }, 30_000);

  it('detects changed page breaks and rejects movement of an unedited cell', async () => {
    const { source, wb, model } = await sheet();
    editSheetCell(model.sheets[0], 150, 0, 'OK');
    await expect(serializeXlsx(model)).rejects.toThrow(/쪽 수/);
    wb.getWorksheet('양식')!.getColumn('C').width = 31;
    expect(await verifyXlsxLayout(source, new Uint8Array(await wb.xlsx.writeBuffer()))).toMatch(/배치/);
  }, 30_000);
});
