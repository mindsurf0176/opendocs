import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { patchXlsxLiveLayout, updateLiveXlsxCell, xlsxCellPosition, xlsxCellRef } from '../../components/XlsxWysiwygOverlay';
import { evaluateCellValue, parseXlsx } from '../spreadsheet';

async function fixture() {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Budget');
  sheet.getCell('A1').value = 10;
  sheet.getCell('A2').value = 20;
  sheet.getCell('B1').value = { formula: 'SUM(A1:A2)', result: 30 };
  sheet.getCell('A1').numFmt = '"₩"#,##0';
  sheet.getCell('A1').border = { bottom: { style: 'thick', color: { argb: 'FF216D42' } } };
  sheet.getCell('C1').alignment = { wrapText: true };
  sheet.mergeCells('D2:F3');
  sheet.pageSetup.orientation = 'landscape';
  sheet.pageSetup.printArea = 'A1:F12';
  workbook.addImage({ base64: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+X2dIAAAAASUVORK5CYII=', extension: 'png' });
  sheet.addImage(0, 'D5:F8');
  const notes = workbook.addWorksheet('Notes');
  notes.getCell('A1').value = 'unchanged';
  const bytes = new Uint8Array(await workbook.xlsx.writeBuffer());
  return { bytes, model: await parseXlsx(bytes) };
}

describe('XLSX original-layout cell mapping', () => {
  it.each([
    [{ row: 1, col: 1 }, { row: 0, col: 0 }, 'A1'],
    [{ row: 9, col: 26 }, { row: 8, col: 25 }, 'Z9'],
    [{ row: 10, col: 27 }, { row: 9, col: 26 }, 'AA10'],
    [{ row: 1048576, col: 16384 }, { row: 1048575, col: 16383 }, 'XFD1048576'],
  ])('maps renderer address %j to model coordinates and A1 refs', (address, position, ref) => {
    expect(xlsxCellPosition(address)).toEqual(position);
    expect(xlsxCellRef(position)).toBe(ref);
  });

  it.each([{ row: 0, col: 1 }, { row: 1, col: 0 }, { row: -1, col: 1 },
    { row: 1.5, col: 1 }, { row: NaN, col: 1 }, { row: 1048577, col: 1 }, { row: 1, col: 16385 }])(
    'rejects invalid renderer address %j', (address) => expect(xlsxCellPosition(address)).toBeNull(),
  );

  it('maps any covered merged cell to its editable anchor', async () => {
    const { model } = await fixture();
    expect(xlsxCellPosition({ row: 3, col: 6 }, model.sheets[0])).toEqual({ row: 1, col: 3 });
    expect(xlsxCellPosition({ row: 4, col: 6 }, model.sheets[0])).toEqual({ row: 3, col: 5 });
  });
});

describe('XLSX live original-layout updates', () => {
  it('updates values immediately, patches cached dependent formulas and preserves archive features', async () => {
    const { model, bytes } = await fixture();
    const next = updateLiveXlsxCell(model, 'Budget', { row: 0, col: 0 }, '12500');
    expect(model.sheets[0].cells['0:0'].raw).toBe('10');
    expect(next.originalBytes).toBe(model.originalBytes);
    expect(next.originalBaseline).toBe(model.originalBaseline);
    expect(evaluateCellValue(next.sheets[0], 0, 1, new Set(), next)).toBe('12520');
    const patched = await patchXlsxLiveLayout(next);
    const reloaded = await parseXlsx(patched);
    expect(reloaded.sheets[0].cells['0:0'].raw).toBe('12500');
    expect(reloaded.sheets[0].cells['0:1'].raw).toBe('=SUM(A1:A2)');
    const readback = new ExcelJS.Workbook();
    await readback.xlsx.load(patched as unknown as Parameters<typeof readback.xlsx.load>[0]);
    const sheet = readback.getWorksheet('Budget')!;
    expect(sheet.getCell('B1').result).toBe(12520);
    expect(sheet.getCell('A1').border.bottom?.style).toBe('thick');
    expect(sheet.getCell('A1').numFmt).toBe('"₩"#,##0');
    expect(sheet.pageSetup.orientation).toBe('landscape');
    expect(sheet.pageSetup.printArea).toBe('A1:F12');
    expect(sheet.getCell('C1').alignment.wrapText).toBe(true);
    expect(sheet.getCell('F3').master.address).toBe('D2');
    const before = await JSZip.loadAsync(bytes);
    const after = await JSZip.loadAsync(patched);
    for (const path of Object.keys(before.files).filter((path) =>
      /^(xl\/(drawings|media)\/|xl\/styles.xml|xl\/worksheets\/sheet2.xml)/.test(path) && !before.files[path].dir)) {
      expect(await after.file(path)!.async('uint8array'), path).toEqual(await before.file(path)!.async('uint8array'));
    }
  });

  it('round-trips formula edits, text wrapping content, deletion and Escape-style restoration', async () => {
    const { model } = await fixture();
    let next = updateLiveXlsxCell(model, 'Budget', { row: 0, col: 1 }, '=SUM(A1:A2)*2');
    next = updateLiveXlsxCell(next, 'Budget', { row: 0, col: 2 }, '첫 줄\n둘째 줄과 긴 텍스트');
    next = updateLiveXlsxCell(next, 'Budget', { row: 1, col: 0 }, '');
    let reloaded = await parseXlsx(await patchXlsxLiveLayout(next));
    expect(evaluateCellValue(reloaded.sheets[0], 0, 1, new Set(), reloaded)).toBe('20');
    expect(reloaded.sheets[0].cells['0:2'].raw).toBe('첫 줄\n둘째 줄과 긴 텍스트');
    expect(reloaded.sheets[0].cells['1:0']?.raw ?? '').toBe('');
    next = updateLiveXlsxCell(next, 'Budget', { row: 1, col: 0 }, '20');
    reloaded = await parseXlsx(await patchXlsxLiveLayout(next));
    expect(evaluateCellValue(reloaded.sheets[0], 0, 1, new Set(), reloaded)).toBe('60');
  });

  it('retains edits to multiple sheets and new cells across rapid immutable updates', async () => {
    const { model } = await fixture();
    let next = updateLiveXlsxCell(model, 'Budget', { row: 0, col: 0 }, '1');
    next = updateLiveXlsxCell(next, 'Budget', { row: 0, col: 0 }, '123');
    next = updateLiveXlsxCell(next, 'Notes', { row: 35, col: 26 }, '=SUM(Budget!A1:A2)');
    expect(next.sheets[1].rowCount).toBeGreaterThanOrEqual(36);
    expect(next.sheets[1].colCount).toBeGreaterThanOrEqual(27);
    const reloaded = await parseXlsx(await patchXlsxLiveLayout(next));
    expect(reloaded.sheets[0].cells['0:0'].raw).toBe('123');
    expect(evaluateCellValue(reloaded.sheets[1], 35, 26, new Set(), reloaded)).toBe('143');
  });

  it('returns the original bytes for no changes and refuses lossy preview rebuilds', async () => {
    const { model, bytes } = await fixture();
    expect(updateLiveXlsxCell(model, 'Budget', { row: 0, col: 0 }, '10')).toBe(model);
    expect(updateLiveXlsxCell(model, 'Missing', { row: 0, col: 0 }, '10')).toBe(model);
    expect(await patchXlsxLiveLayout(model)).toEqual(bytes);
    await expect(patchXlsxLiveLayout({ ...model, sheets: model.sheets.map((sheet) => ({ ...sheet, merges: [] })) }))
      .rejects.toThrow('병합 변경');
  });

  it('refreshes a dependent formula cache on a sheet with no direct edits', async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Source').getCell('A1').value = 10;
    workbook.addWorksheet('Summary').getCell('B2').value = { formula: 'Source!A1*2', result: 20 };
    const model = await parseXlsx(new Uint8Array(await workbook.xlsx.writeBuffer()));
    const next = updateLiveXlsxCell(model, 'Source', { row: 0, col: 0 }, '25');
    const patched = await patchXlsxLiveLayout(next);
    const readback = new ExcelJS.Workbook();
    await readback.xlsx.load(patched as unknown as Parameters<typeof readback.xlsx.load>[0]);
    expect(readback.getWorksheet('Summary')!.getCell('B2').result).toBe(50);
    expect(readback.getWorksheet('Summary')!.getCell('B2').formula).toBe('Source!A1*2');
  });
});
