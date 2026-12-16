import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import { describe, expect, it } from 'vitest';
import { patchPptxInPlace, patchXlsxInPlace } from '../inPlaceXml';
import { parsePptx, patchPresentationModel, serializePptx } from '../pptx';
import { parseXlsx, patchWorkbookModel, serializeXlsx } from '../spreadsheet';
import { mapPptxEditTargets, updatePptxTargetModel } from '../../components/PptxWysiwygOverlay';
import { updateLiveXlsxCell } from '../../components/XlsxWysiwygOverlay';
import { applyPatchOps, inspectDocument } from '../../agent/engine';
import { openDocumentFromBytes, serializeDocumentToBytes } from '../index';

async function deckFixture() {
  const deck = new PptxGenJS();
  deck.addSlide().addText('원래 두 번째 슬라이드', { x: 0, y: 0, w: 5, h: 1 });
  const slide = deck.addSlide();
  slide.addText('이름 홍길동 (서명)', { x: 0, y: 0, w: 6, h: 1 });
  slide.addText([{ text: '이름 ' }, { text: '홍길동', options: { bold: true } }, { text: ' (서명)' }],
    { x: 0, y: 1.2, w: 6, h: 1 });
  slide.addTable([[{ text: '첫 표' }, { text: '미정' }]], { x: 0, y: 3, w: 4, colW: [2, 2], rowH: 0.4 });
  slide.addTable([[{ text: '다음 표' }, { text: '미정' }]], { x: 5, y: 3, w: 4, colW: [2, 2], rowH: 0.4 });
  slide.addNotes('발표자 노트');
  const zip = await JSZip.loadAsync(await deck.write({ outputType: 'arraybuffer' }) as ArrayBuffer);
  const pres = await zip.file('ppt/presentation.xml')!.async('string');
  zip.file('ppt/presentation.xml', pres.replace(/(<p:sldId [^>]+\/>)(<p:sldId [^>]+\/>)/, '$2$1'));
  // Non-consecutive note part names occur after slide moves or deletions.
  const notesPath = 'ppt/notesSlides/notesSlide2.xml';
  zip.file('ppt/notesSlides/notesSlide10.xml', await zip.file(notesPath)!.async('uint8array'));
  zip.remove(notesPath);
  const rels = 'ppt/slides/_rels/slide2.xml.rels';
  zip.file(rels, (await zip.file(rels)!.async('string')).replace('notesSlide2.xml', 'notesSlide10.xml'));
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  const model = await parsePptx(bytes);
  return { bytes, model };
}

describe('PPTX original drawing addresses', () => {
  it('replays independent ranges without collapsing unchanged runs between the edits', async () => {
    const { bytes, model } = await deckFixture();
    const opened = await openDocumentFromBytes('forms.pptx', bytes);
    const shapeId = model.slides[0].elements[1].shapeId;
    expect(inspectDocument(opened).outline[0]).toMatchObject({ sourcePath: 'ppt/slides/slide2.xml' });
    const op = { op: 'set_slide_element' as const, slide: 1, shapeId };
    const saved = await serializeDocumentToBytes(applyPatchOps(opened, [
      { ...op, range: { start: 0, end: 2 }, text: '성명', expectedText: '이름' },
      { ...op, range: { start: 8, end: 10 }, text: '확인', expectedText: '서명' },
    ]).document);
    const zip = await JSZip.loadAsync(saved.bytes);
    const xml = new DOMParser().parseFromString(await zip.file('ppt/slides/slide2.xml')!.async('string'), 'application/xml');
    const runs = xml.getElementsByTagNameNS('*', 'sp')[1].getElementsByTagNameNS('*', 'r');
    expect(Array.from(runs, (r) => r.textContent)).toEqual(['성명 ', '홍길동', ' (확인)']);
    expect(runs[1].getElementsByTagNameNS('*', 'rPr')[0].getAttribute('b')).toBe('1');
  });

  it('edits only one mixed-format run in the displayed slide and resolves table/notes relationships', async () => {
    const { bytes, model } = await deckFixture();
    const [first, name, firstTable, secondTable] = model.slides[0].elements;
    expect(model.slides[0].sourcePath).toBe('ppt/slides/slide2.xml');
    expect(first.text).toBe(name.text);
    expect(first.shapeId).not.toBe(name.shapeId);
    expect(firstTable.shapeId).not.toBe(secondTable.shapeId);
    const patch = await patchPptxInPlace(bytes, [
      { op: 'set_slide_element', slide: 1, shapeId: name.shapeId, range: { start: 3, end: 6 },
        expectedText: '홍길동', text: '윤서' },
      { op: 'set_slide_table_cell', slide: 1, shapeId: secondTable.shapeId, row: 0, col: 1,
        expectedText: '미정', text: '완료' },
      { op: 'set_slide_notes', slide: 1, notes: '새 노트' },
    ]);
    const reopened = await parsePptx(patch!.bytes);
    const slide = reopened.slides[0];
    expect(slide.notes).toBe('새 노트');
    expect(slide.elements[0].text).toBe('이름 홍길동 (서명)');
    expect(slide.elements[1].text).toBe('이름 윤서 (서명)');
    expect(slide.elements[2].tableRows?.[0][1]).toBe('미정');
    expect(slide.elements[3].tableRows?.[0][1]).toBe('완료');
    const zip = await JSZip.loadAsync(patch!.bytes);
    const xml = new DOMParser().parseFromString(await zip.file(slide.sourcePath!)!.async('string'), 'application/xml');
    const sp = xml.getElementsByTagNameNS('*', 'sp')[1];
    const runs = Array.from(sp.getElementsByTagNameNS('*', 'r'));
    expect(runs.map((r) => r.textContent)).toEqual(['이름 ', '윤서', ' (서명)']);
    expect(runs[1].getElementsByTagNameNS('*', 'rPr')[0].getAttribute('b')).toBe('1');
    expect(await zip.file('ppt/slides/slide1.xml')!.async('string')).toBe(
      await (await JSZip.loadAsync(bytes)).file('ppt/slides/slide1.xml')!.async('string'));
  });

  it('rejects stale or inconsistent shape addresses, invalid ranges and unsupported reconstruction', async () => {
    const { bytes, model } = await deckFixture();
    const shapeId = model.slides[0].elements[1].shapeId;
    const op = { op: 'set_slide_element' as const, slide: 1, shapeId, text: '변경' };
    await expect(patchPptxInPlace(bytes, [{ ...op, expectedText: 'stale' }])).rejects.toThrow('변경');
    await expect(patchPptxInPlace(bytes, [{ ...op, elementIndex: 0 }])).rejects.toThrow('도형');
    await expect(patchPptxInPlace(bytes, [{ ...op, range: { start: -1, end: 3 } }])).rejects.toThrow('범위');
    model.slides[0].elements[1].x += 2;
    expect(await patchPresentationModel(model)).toBeNull();
    await expect(serializePptx(model)).rejects.toThrow('변환 사본');
    expect((await serializePptx(model, { allowRebuild: true })).length).toBeGreaterThan(0);
  });

  it('combines pending notes and text on immediate save, maintains independent undo and redo states', async () => {
    const { bytes, model } = await deckFixture();
    const mapped = await mapPptxEditTargets(bytes, model);
    const target = mapped[0].find((item) => item.shapeIndex === 1)!;
    const edited = updatePptxTargetModel(model, target, '이름 민서 (서명)');
    edited.slides[0].notes = '수정 노트';
    expect(await serializePptx(model)).toBe(model.originalBytes);
    const saved = await parsePptx(await serializePptx(edited));
    expect(saved.slides[0].notes).toBe('수정 노트');
    expect(saved.slides[0].elements[1].text).toBe('이름 민서 (서명)');
    expect((await parsePptx(await serializePptx(model))).slides[0].notes).toBe('발표자 노트');
    expect((await parsePptx(await serializePptx(edited))).slides[0].notes).toBe('수정 노트');
  });
});

async function sheetFixture() {
  const wb = new ExcelJS.Workbook();
  for (const name of ['신청서', '복사본']) {
    const ws = wb.addWorksheet(name);
    ws.getCell('B3').value = { richText: [
      { text: '이름 ' }, { text: '홍길동', font: { bold: true } }, { text: ' (서명)' },
    ] };
    ws.mergeCells('B3:D3');
  }
  const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
  return { bytes, model: await parseXlsx(bytes) };
}

describe('XLSX addressed edits', () => {
  it('validates consecutive edits against the previous raw value on one sheet', async () => {
    const { bytes } = await sheetFixture();
    const opened = await openDocumentFromBytes('forms.xlsx', bytes);
    const op = { op: 'set_cell' as const, sheet: '복사본', cell: 'E1' };
    const ops = [{ ...op, value: 'first', expectedValue: '' }, { ...op, value: 'second', expectedValue: 'first' }];
    expect(() => applyPatchOps(opened, [ops[1]])).toThrow('변경');
    const result = await patchXlsxInPlace(bytes, ops);
    if (!result.ok) throw new Error(result.reason);
    for (const payload of [result, await serializeDocumentToBytes(applyPatchOps(opened, ops).document)]) {
      const wb = await parseXlsx(payload.bytes);
      expect(wb.sheets[1].cells['0:4'].raw).toBe('second');
      expect(wb.sheets[0].cells['0:4']).toBeUndefined();
    }
  });

  it('makes an independent rich string for a single cell, retaining all original run styles', async () => {
    const { bytes, model } = await sheetFixture();
    const result = await patchXlsxInPlace(bytes, [
      { op: 'set_cell', sheet: '복사본', cell: 'B3', value: '이름 정민 (서명)', expectedValue: '이름 홍길동 (서명)' },
    ]);
    if (!result.ok) throw new Error(result.reason);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(result.bytes as unknown as Parameters<typeof wb.xlsx.load>[0]);
    const rich = wb.getWorksheet('복사본')!.getCell('B3').value as ExcelJS.CellRichTextValue;
    expect(rich.richText.map((r) => r.text)).toEqual(['이름 ', '정민', ' (서명)']);
    expect(rich.richText[1].font?.bold).toBe(true);
    const updated = updateLiveXlsxCell(model, '복사본', { row: 2, col: 3 }, '이름 정민 (서명)');
    const reopened = await parseXlsx(await serializeXlsx(updated));
    expect(reopened.sheets[0].cells['2:1'].raw).toBe('이름 홍길동 (서명)');
    expect(reopened.sheets[1].cells['2:1'].raw).toBe('이름 정민 (서명)');
    expect(reopened.sheets[1].cells['2:3']).toBeUndefined();
  });

  it('rejects stale values, covered addresses, invalid coordinates and unpatchable structural edits', async () => {
    const { bytes, model } = await sheetFixture();
    const op = { op: 'set_cell' as const, sheet: '신청서', cell: 'B3', value: '변경' };
    await expect(patchXlsxInPlace(bytes, [{ ...op, expectedValue: 'stale' }])).rejects.toThrow('변경');
    await expect(patchXlsxInPlace(bytes, [{ ...op, cell: 'C3' }])).rejects.toThrow('병합된 셀');
    expect((await patchXlsxInPlace(bytes, [{ ...op, cell: 'A0' }])).ok).toBe(false);
    expect((await patchXlsxInPlace(bytes, [{ ...op, cell: 'XFE1' }])).ok).toBe(false);
    expect((await patchXlsxInPlace(bytes, [{ ...op, style: { bold: false } }])).ok).toBe(false);
    model.sheets[0].freezeTopRow = true;
    expect((await patchWorkbookModel(model)).ok).toBe(false);
    await expect(serializeXlsx(model)).rejects.toThrow('변환 사본');
    const copy = await parseXlsx(await serializeXlsx(model, { allowRebuild: true }));
    expect(copy.sheets[0].freezeTopRow).toBe(true);
  });
});
