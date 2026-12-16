import { describe, expect, it } from 'vitest';
import CFB from 'cfb';
import pako from 'pako';
import JSZip from 'jszip';
import ExcelJS from 'exceljs';
import { PDFDocument } from 'pdf-lib';
import { detectDocumentFormat, suggestEditedCopyName } from '../registry';
import { parseDocx, serializeDocx } from '../docx';
import { parseHwpx, serializeHwpx } from '../hwpx';
import { parseLegacyHwp } from '../hwp';
import {
  computeFillSeries,
  deleteSheetCol,
  deleteSheetRow,
  evaluateCellValue,
  formatCellDisplay,
  insertSheetCol,
  insertSheetRow,
  inspectXlsxSaveStrategy,
  parseDelimitedText,
  parseXlsx,
  serializeCsv,
  serializeXlsx,
  shiftFormulaRefs,
} from '../spreadsheet';
import type { WorkbookModel } from '../../types/document';
import { parsePptx, serializePptx } from '../pptx';
import { createBlankPdfBytes, parsePdf, serializePdf } from '../pdf';
import { createSampleDocument, openDocumentFromBytes, serializeDocumentToBytes } from '../index';
import {
  convertDocumentToTarget,
  getConversionTargets,
  pdfExtractedPagesToHtml,
} from '../convert';
import { buildPrintableHtml } from '../../platform/printExport';

const TINY_PNG_DATA_URL =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+X2dIAAAAASUVORK5CYII=';

function makeHwpRecord(tagId: number, level: number, payload: Uint8Array): Uint8Array {
  const rec = new Uint8Array(4 + payload.length);
  const rv = new DataView(rec.buffer);
  const header = (tagId & 0x3ff) | ((level & 0x3ff) << 10) | ((payload.length & 0xfff) << 20);
  rv.setUint32(0, header >>> 0, true);
  rec.set(payload, 4);
  return rec;
}

function encodeUtf16Le(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2);
  const view = new DataView(out.buffer);
  for (let i = 0; i < text.length; i++) view.setUint16(i * 2, text.charCodeAt(i), true);
  return out;
}

function buildSyntheticHwp5(paragraphs: string[], includeTable = false): Uint8Array {
  const fileHeader = new Uint8Array(256);
  const sig = new TextEncoder().encode('HWP Document File');
  fileHeader.set(sig, 0);
  const fhView = new DataView(fileHeader.buffer);
  fhView.setUint32(32, 0x05010001, true);
  fhView.setUint32(36, 0x01, true); // compressed = true

  const chunks: Uint8Array[] = [];
  for (const text of paragraphs) {
    chunks.push(makeHwpRecord(67, 0, encodeUtf16Le(text)));
  }

  if (includeTable) {
    // HWPTAG_TABLE (77) at level 1: 4-byte flags + rowCount(2) + colCount(2)
    const tblPayload = new Uint8Array(8);
    const tv = new DataView(tblPayload.buffer);
    tv.setUint16(4, 2, true); // 2 rows
    tv.setUint16(6, 2, true); // 2 cols
    chunks.push(makeHwpRecord(77, 1, tblPayload));

    // Row 0 merged header cell: col=0, row=0, colSpan=2, rowSpan=1
    const c0 = new Uint8Array(16);
    const c0v = new DataView(c0.buffer);
    c0v.setUint16(8, 0, true);
    c0v.setUint16(10, 0, true);
    c0v.setUint16(12, 2, true);
    c0v.setUint16(14, 1, true);
    chunks.push(makeHwpRecord(72, 1, c0));
    chunks.push(makeHwpRecord(67, 2, encodeUtf16Le('병합 제목')));

    // Row 1 cell 0 & cell 1
    const c1 = new Uint8Array(16);
    const c1v = new DataView(c1.buffer);
    c1v.setUint16(8, 0, true);
    c1v.setUint16(10, 1, true);
    c1v.setUint16(12, 1, true);
    c1v.setUint16(14, 1, true);
    chunks.push(makeHwpRecord(72, 1, c1));
    chunks.push(makeHwpRecord(67, 2, encodeUtf16Le('항목A')));

    const c2 = new Uint8Array(16);
    const c2v = new DataView(c2.buffer);
    c2v.setUint16(8, 1, true);
    c2v.setUint16(10, 1, true);
    c2v.setUint16(12, 1, true);
    c2v.setUint16(14, 1, true);
    chunks.push(makeHwpRecord(72, 1, c2));
    chunks.push(makeHwpRecord(67, 2, encodeUtf16Le('값100')));
  }

  const totalLen = chunks.reduce((a, c) => a + c.length, 0);
  const sectionRaw = new Uint8Array(totalLen);
  let pos = 0;
  for (const c of chunks) {
    sectionRaw.set(c, pos);
    pos += c.length;
  }
  const compressedSection = pako.deflateRaw(sectionRaw);

  const cfb = CFB.utils.cfb_new();
  CFB.utils.cfb_add(cfb, '/FileHeader', fileHeader);
  CFB.utils.cfb_add(cfb, '/BodyText/Section0', compressedSection);
  const written = CFB.write(cfb, { type: 'array' });
  return new Uint8Array(written);
}

describe('OpenDocs Format Engines', () => {
  it('round-trips DOCX with headings, ordered lists, merged cells, and headers/footers', async () => {
    const html = `
      <h1>분기 실적 보고서</h1>
      <p>핵심 지표가 <strong>24% 상승</strong>했습니다.</p>
      <ol>
        <li><p>첫 번째 안건</p></li>
        <li><p>두 번째 안건</p></li>
      </ol>
      <table>
        <tbody>
          <tr><th colspan="2">부서별 요약</th></tr>
          <tr><td rowspan="2">플랫폼팀</td><td>1분기: 50억</td></tr>
          <tr><td>2분기: 70억</td></tr>
        </tbody>
      </table>
    `;
    const bytes = await serializeDocx(html, {
      headerText: 'OpenDocs 대외비',
      footerText: '2026년 4분기',
    });
    expect(await detectDocumentFormat('unknown.bin', bytes)).toBe('docx');

    const parsed = await parseDocx(bytes);
    expect(parsed.html).toContain('분기 실적 보고서');
    expect(parsed.html).toContain('<strong>24% 상승</strong>');
    expect(parsed.html).toContain('<ol>');
    expect(parsed.html).toContain('colspan="2"');
    expect(parsed.html).toContain('rowspan="2"');
    expect(parsed.headerText).toBe('OpenDocs 대외비');
    expect(parsed.footerText).toBe('2026년 4분기');
  });

  it('keeps DOCX body and header media after repeated model saves', async () => {
    const html = `<p><img src="${TINY_PNG_DATA_URL}"></p>`;
    const original = await JSZip.loadAsync(await serializeDocx('<p>본문</p>'));
    const mediaPath = 'word/media/header.png';
    original.file(mediaPath, TINY_PNG_DATA_URL.split(',')[1], { base64: true });
    original.file(
      'word/_rels/header2.xml.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/header.png"/>' +
        '</Relationships>',
    );
    const first = await serializeDocx(html, { originalBytes: await original.generateAsync({ type: 'uint8array' }) });
    const second = await serializeDocx(html, { originalBytes: first });
    for (const output of [first, second]) {
      const zip = await JSZip.loadAsync(output);
      const media = Object.keys(zip.files).filter((key) => key.startsWith('word/media/') && !zip.files[key].dir);
      expect(media).toHaveLength(2);
      expect(await zip.file(mediaPath)?.async('base64')).toBe(TINY_PNG_DATA_URL.split(',')[1]);
      expect(await zip.file('word/_rels/header2.xml.rels')?.async('string')).toContain('media/header.png');
      const bodyMedia = media.find((key) => key !== mediaPath);
      expect(await zip.file('[Content_Types].xml')?.async('string')).toContain(`PartName="/${bodyMedia}"`);
      expect((await parseDocx(output)).html).toContain(TINY_PNG_DATA_URL);
    }
  });

  it('round-trips HWPX (KS X 6101) with merged cells, embedded images, and headers/footers', async () => {
    const html = `
      <h1 style="text-align: center">공문서 제목</h1>
      <p>표준 <strong>한글 문서</strong> 본문입니다.</p>
      <p><img src="${TINY_PNG_DATA_URL}" alt="첨부" /></p>
      <table>
        <tbody>
          <tr><th colspan="2">통합 항목</th></tr>
          <tr><td rowspan="2">일정</td><td>1차: 12월</td></tr>
          <tr><td>2차: 1월</td></tr>
        </tbody>
      </table>
    `;
    const bytes = await serializeHwpx(html, {
      headerText: '협조 공문 머리글',
      footerText: 'OpenDocs HWPX 바닥글',
    });
    expect(await detectDocumentFormat('noext', bytes)).toBe('hwpx');

    const zip = await JSZip.loadAsync(bytes);
    expect(await zip.file('mimetype')?.async('string')).toBe('application/hwp+zip');
    expect(zip.file('Contents/header.xml')).toBeTruthy();
    expect(zip.file('Contents/section0.xml')).toBeTruthy();
    expect(zip.file('BinData/image1.png')).toBeTruthy();

    const headerXml = await zip.file('Contents/header.xml')!.async('string');
    const secXml = await zip.file('Contents/section0.xml')!.async('string');
    expect(headerXml).toMatch(/<hh:borderFill id="1"[^>]*>\s*<hh:leftBorder/);
    expect(headerXml).toMatch(/<hh:borderFill id="2"[^>]*>\s*<hh:leftBorder/);
    expect(secXml).toContain('<hp:secPr');

    const parsed = await parseHwpx(bytes);
    expect(parsed.html).toContain('공문서 제목');
    expect(parsed.html).toContain('colspan="2"');
    expect(parsed.html).toContain('rowspan="2"');
    expect(parsed.html).toContain('data:image/png;base64,');
    expect(parsed.headerText).toBe('협조 공문 머리글');
    expect(parsed.footerText).toBe('OpenDocs HWPX 바닥글');
  });

  it('preserves unedited binary HWP bytes and supports explicit export of legacy paragraphs + merged tables', async () => {
    const hwpBytes = buildSyntheticHwp5(['구형 한글 테스트 문단', '두 번째 줄 내용'], true);
    expect(await detectDocumentFormat('legacy.hwp', hwpBytes)).toBe('hwp');

    const parsed = parseLegacyHwp(hwpBytes);
    expect(parsed.html).toContain('구형 한글 테스트 문단');
    expect(parsed.html).toContain('<table>');
    expect(parsed.html).toContain('colspan="2"');
    expect(parsed.html).toContain('병합 제목');
    expect(parsed.html).toContain('값100');
    expect(parsed.originalBytes).toBeDefined();
    expect(parsed.originalBytes!.byteLength).toBe(hwpBytes.byteLength);

    const doc = await openDocumentFromBytes('legacy.hwp', hwpBytes);
    const saved = await serializeDocumentToBytes(doc);
    expect(saved.actualFormat).toBe('hwp');
    expect(saved.bytes).toEqual(hwpBytes);
    const converted = await serializeDocumentToBytes(doc,'hwpx');
    expect(converted.actualFormat).toBe('hwpx');
    const reopened = await parseHwpx(converted.bytes);
    expect(reopened.html).toContain('구형 한글 테스트 문단');
    expect(reopened.html).toContain('병합 제목');
  });

  it('preserves untouched DOCX parts (customXml, w:sectPr margins) when patching an existing file', async () => {
    const baseBytes = await serializeDocx('<p>원본 본문</p>');
    const z = await JSZip.loadAsync(baseBytes);
    z.file('customXml/item1.xml', '<custom>keep-me</custom>');
    const docXml = await z.file('word/document.xml')!.async('string');
    const withCustomMargin = docXml.replace(
      '</w:sectPr>',
      '<w:pgMar w:top="1999" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>',
    );
    z.file('word/document.xml', withCustomMargin);
    const origBytes = await z.generateAsync({ type: 'uint8array' });

    const opened = await parseDocx(origBytes);
    const patched = await serializeDocx('<p>수정된 본문</p>', {
      originalBytes: opened.originalBytes,
    });
    const outZip = await JSZip.loadAsync(patched);
    expect(await outZip.file('customXml/item1.xml')?.async('string')).toBe('<custom>keep-me</custom>');
    const outDocXml = await outZip.file('word/document.xml')!.async('string');
    expect(outDocXml).toContain('w:top="1999"');
    expect(outDocXml).toContain('수정된 본문');
  });

  it('preserves untouched HWPX parts (settings.xml, hp:secPr) when patching an existing file', async () => {
    const baseBytes = await serializeHwpx('<p>초기 한글 문단</p>');
    const z = await JSZip.loadAsync(baseBytes);
    z.file('settings.xml', '<ha:HWPApplicationSetting custom="preserved"/>');
    const secXml = await z.file('Contents/section0.xml')!.async('string');
    const withSecPr = secXml.replace(
      '<hp:run charPrIDRef="0">',
      '<hp:run charPrIDRef="0"><hp:secPr textDirection="HORIZONTAL"><hp:pagePr landscape="WIDELY" width="59528" height="84186"/></hp:secPr>',
    );
    z.file('Contents/section0.xml', withSecPr);
    const origBytes = await z.generateAsync({ type: 'uint8array' });

    const opened = await parseHwpx(origBytes);
    const patched = await serializeHwpx('<p>수정된 한글 본문</p>', {
      originalBytes: opened.originalBytes,
    });
    const outZip = await JSZip.loadAsync(patched);
    expect(await outZip.file('settings.xml')?.async('string')).toContain('preserved');
    const outSecXml = await outZip.file('Contents/section0.xml')!.async('string');
    expect(outSecXml).toContain('width="59528"');
    const reparsed = await parseHwpx(patched);
    expect(reparsed.html).toContain('수정된 한글 본문');
  });

  it('extracts embedded BinData PNG images from legacy binary HWP 5.x', () => {
    const baseHwp = buildSyntheticHwp5(['이미지 포함 문서']);
    const cfb = CFB.read(baseHwp, { type: 'array' });
    const pngBin = Uint8Array.from(atob(TINY_PNG_DATA_URL.split(',')[1]), (c) => c.charCodeAt(0));
    CFB.utils.cfb_add(cfb, '/BinData/BIN0001.png', pako.deflateRaw(pngBin));
    const hwpWithImg = new Uint8Array(CFB.write(cfb, { type: 'array' }));

    const parsed = parseLegacyHwp(hwpWithImg);
    expect(parsed.html).toContain('이미지 포함 문서');
    expect(parsed.html).toContain('data:image/png;base64,');
  });

  it('round-trips XLSX merges, colWidths, and evaluates SUMIF, COUNTIF, VLOOKUP, ROUND, CONCAT', async () => {
    const bytes = await serializeXlsx({
      activeSheetIndex: 0,
      sheets: [
        {
          id: 's1',
          name: '정산',
          rowCount: 12,
          colCount: 6,
          colWidths: { 0: 180, 1: 110 },
          merges: [{ sRow: 0, sCol: 0, eRow: 0, eCol: 2 }],
          cells: {
            '0:0': { raw: '연간 정산표', style: { bold: true } },
            '1:0': { raw: '개발' },
            '1:1': { raw: '100' },
            '2:0': { raw: '디자인' },
            '2:1': { raw: '250' },
            '3:0': { raw: '개발' },
            '3:1': { raw: '150' },
            '4:1': { raw: '=SUM(B2:B4)' },
            '5:1': { raw: '=SUMIF(A2:A4, "개발", B2:B4)' },
            '6:1': { raw: '=COUNTIF(A2:A4, "개발")' },
            '7:1': { raw: '=VLOOKUP("디자인", A2:B4, 2, FALSE)' },
            '8:1': { raw: '=ROUND(AVERAGE(B2:B4), 1)' },
            '9:1': { raw: '=CONCAT(A2, "-", B2)' },
            '10:1': { raw: '=IF(A2="개발", "엔지니어링", "기타")' },
            '11:1': { raw: '=B2*110%' },
            '12:1': { raw: '=ROW()-10' },
            '13:1': { raw: '=SUM(ROW(),COLUMN())' },
            '14:1': { raw: '=ROUNDUP(-2.1,0)' },
            '15:1': { raw: '=ROUND(-2.5,0)' },
          },
        },
      ],
    });
    expect(await detectDocumentFormat('budget.bin', bytes)).toBe('xlsx');

    const wb = await parseXlsx(bytes);
    const sheet = wb.sheets[0];
    expect(sheet.name).toBe('정산');
    expect(sheet.merges).toEqual([{ sRow: 0, sCol: 0, eRow: 0, eCol: 2 }]);
    expect(sheet.colWidths?.[0]).toBeGreaterThanOrEqual(160);
    expect(evaluateCellValue(sheet, 4, 1)).toBe('500');
    expect(evaluateCellValue(sheet, 5, 1)).toBe('250');
    expect(evaluateCellValue(sheet, 6, 1)).toBe('2');
    expect(evaluateCellValue(sheet, 7, 1)).toBe('250');
    expect(evaluateCellValue(sheet, 8, 1)).toBe('166.7');
    expect(evaluateCellValue(sheet, 9, 1)).toBe('개발-100');
    expect(evaluateCellValue(sheet, 10, 1)).toBe('엔지니어링');
    expect(evaluateCellValue(sheet, 11, 1)).toBe('110');
    expect(evaluateCellValue(sheet, 12, 1)).toBe('3');
    expect(evaluateCellValue(sheet, 13, 1)).toBe('16');
    expect(evaluateCellValue(sheet, 14, 1)).toBe('-3');
    expect(evaluateCellValue(sheet, 15, 1)).toBe('-3');
  });

  it('expands relative references in shared XLSX formulas', async () => {
    const workbook = new ExcelJS.Workbook();
    const source = workbook.addWorksheet('공유 수식');
    source.getCell('A2').value = 10;
    source.getCell('A3').value = 20;
    source.fillFormula('B2:B3', 'A2+ROW()-2', [10, 21]);
    const bytes = new Uint8Array(await workbook.xlsx.writeBuffer());
    const [sheet] = (await parseXlsx(bytes)).sheets;
    expect(sheet.cells['2:1'].raw).toBe('=A3+ROW()-2');
    expect(evaluateCellValue(sheet, 1, 1)).toBe('10');
    expect(evaluateCellValue(sheet, 2, 1)).toBe('21');
  });

  it('preserves shapes, borders, number formats, printer settings, and untouched sheets on local XLSX cell edits', async () => {
    const workbook = new ExcelJS.Workbook();
    const ws = workbook.addWorksheet('견적서', {
      pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true },
    });
    ws.headerFooter.oddHeader = '&C견적서 머리글';
    ws.getCell('A1').value = '품목';
    ws.getCell('B1').value = '수량';
    ws.getCell('C1').value = '단가';
    ws.getCell('D1').value = '금액';
    ws.getCell('E1').value = '납기일';

    ws.getCell('A2').value = '클라우드';
    ws.getCell('B2').value = 10;
    ws.getCell('C2').value = 15000;
    ws.getCell('A3').value = '라이선스';
    ws.getCell('B3').value = 5;
    ws.getCell('C3').value = 20000;
    ws.fillFormula('D2:D3', 'B2*C2', [150000, 100000]);
    ws.getCell('D4').value = { formula: 'SUM(D2:D3)', result: 250000 };
    ws.getCell('E2').value = new Date(Date.UTC(2026, 11, 1));

    // Apply borders & custom number formats
    for (const addr of ['A2', 'B2', 'C2', 'D2', 'D4', 'E2']) {
      ws.getCell(addr).border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' },
      };
    }
    ws.getCell('C2').numFmt = '#,##0"원"';
    ws.getCell('D2').numFmt = '#,##0"원"';
    ws.getCell('D4').numFmt = '#,##0"원"';
    ws.getCell('E2').numFmt = 'yyyy-mm-dd';

    const ws2 = workbook.addWorksheet('참고');
    ws2.getCell('A1').value = '원본 시트 유지';

    // Inject synthetic drawing (shape), printerSettings, and calcChain into the XLSX ZIP
    const baseZip = await JSZip.loadAsync(new Uint8Array(await workbook.xlsx.writeBuffer()));
    const drawingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="결재 도장"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';
    const printerBytes = new Uint8Array([0x50, 0x52, 0x4e, 0x54, 0x01, 0x02, 0x03, 0x04]);
    baseZip.file('xl/drawings/drawing1.xml', drawingXml);
    baseZip.file('xl/printerSettings/printerSettings1.bin', printerBytes);
    baseZip.file(
      'xl/worksheets/_rels/sheet1.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rIdDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' +
        '<Relationship Id="rIdPrn1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings" Target="../printerSettings/printerSettings1.bin"/>' +
        '</Relationships>',
    );
    let sheet1Xml = await baseZip.file('xl/worksheets/sheet1.xml')!.async('string');
    sheet1Xml = sheet1Xml.replace(
      '</worksheet>',
      '<drawing r:id="rIdDraw1"/></worksheet>',
    );
    baseZip.file('xl/worksheets/sheet1.xml', sheet1Xml);
    let ctXml = await baseZip.file('[Content_Types].xml')!.async('string');
    ctXml = ctXml.replace(
      '</Types>',
      '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>' +
        '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
    );
    baseZip.file('[Content_Types].xml', ctXml);

    const originalBytes = await baseZip.generateAsync({ type: 'uint8array' });
    const model = await parseXlsx(originalBytes);
    expect(model.preservedFeatures).toEqual(
      expect.arrayContaining(['도형/이미지', '셀 테두리', '숫자 표시 형식', '프린터/인쇄 설정']),
    );

    // Local value edits only (text, number, date)
    model.sheets[0].cells['1:0'] = { ...model.sheets[0].cells['1:0'], raw: '클라우드(수정)' };
    model.sheets[0].cells['1:1'] = { ...model.sheets[0].cells['1:1'], raw: '20' };
    model.sheets[0].cells['1:4'] = { ...model.sheets[0].cells['1:4'], raw: '2026-12-15' };

    const strategy = inspectXlsxSaveStrategy(model);
    expect(strategy.mode).toBe('in-place-xml');
    expect(strategy.lossy).toBe(false);
    expect(strategy.editCount).toBe(3);

    const savedBytes = await serializeXlsx(model);
    const [origZip, savedZip] = await Promise.all([
      JSZip.loadAsync(originalBytes),
      JSZip.loadAsync(savedBytes),
    ]);

    // Untouched critical OOXML parts must remain byte-for-byte identical
    for (const part of [
      'xl/styles.xml',
      'xl/drawings/drawing1.xml',
      'xl/printerSettings/printerSettings1.bin',
      'xl/worksheets/_rels/sheet1.xml.rels',
      'xl/worksheets/sheet2.xml',
    ]) {
      expect(await savedZip.file(part)?.async('base64')).toBe(
        await origZip.file(part)?.async('base64'),
      );
    }

    const savedSheet1Xml = await savedZip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(savedSheet1Xml).toContain('<drawing r:id="rIdDraw1"');
    expect(savedSheet1Xml).toContain('<pageSetup');
    expect(savedSheet1Xml).toContain('견적서 머리글');
    const savedWorkbookXml = await savedZip.file('xl/workbook.xml')!.async('string');
    expect(savedWorkbookXml).toContain('fullCalcOnLoad="1"');

    // Re-open with ExcelJS and verify values, dependent formulas, borders, number formats, and date
    const verifyWb = new ExcelJS.Workbook();
    await verifyWb.xlsx.load(
      savedBytes.buffer.slice(savedBytes.byteOffset, savedBytes.byteOffset + savedBytes.byteLength) as ArrayBuffer,
    );
    const verifyWs = verifyWb.getWorksheet('견적서')!;
    expect(verifyWs.getCell('A2').value).toBe('클라우드(수정)');
    expect(verifyWs.getCell('B2').value).toBe(20);
    expect((verifyWs.getCell('D2').value as { result?: number }).result).toBe(300000);
    expect((verifyWs.getCell('D4').value as { result?: number }).result).toBe(400000);
    expect(verifyWs.getCell('C2').numFmt).toBe('#,##0"원"');
    expect(verifyWs.getCell('D2').numFmt).toBe('#,##0"원"');
    expect(verifyWs.getCell('B2').border?.top?.style).toBe('thin');
    expect(verifyWs.getCell('E2').numFmt).toBe('yyyy-mm-dd');
    expect((verifyWs.getCell('E2').value as Date).toISOString().slice(0, 10)).toBe('2026-12-15');

    // Now test unsupported edits (numFmt or style change) trigger model-rebuild + lossy warning flag
    const numFmtChanged = structuredClone(model);
    numFmtChanged.sheets[0].cells['1:1'] = {
      ...numFmtChanged.sheets[0].cells['1:1'],
      style: { ...numFmtChanged.sheets[0].cells['1:1'].style, numFmt: 'percent' },
    };
    const numFmtLossyStrategy = inspectXlsxSaveStrategy(numFmtChanged);
    expect(numFmtLossyStrategy.mode).toBe('model-rebuild');
    expect(numFmtLossyStrategy.lossy).toBe(true);

    model.sheets[0].cells['1:1'] = {
      ...model.sheets[0].cells['1:1'],
      style: { ...model.sheets[0].cells['1:1'].style, bold: true },
    };
    const lossyStrategy = inspectXlsxSaveStrategy(model);
    expect(lossyStrategy.mode).toBe('model-rebuild');
    expect(lossyStrategy.lossy).toBe(true);
    expect(lossyStrategy.reason).toContain('셀 서식 변경');
  });

  it('safely expands sibling shared formulas and cleans calcChain when directly editing a shared formula master cell', async () => {
    const workbook = new ExcelJS.Workbook();
    const ws = workbook.addWorksheet('수식');
    ws.getCell('A2').value = 10;
    ws.getCell('A3').value = 20;
    ws.getCell('A4').value = 30;
    ws.fillFormula('B2:B4', 'A2*2', [20, 40, 60]);

    const zip = await JSZip.loadAsync(new Uint8Array(await workbook.xlsx.writeBuffer()));
    zip.file(
      'xl/calcChain.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B2" i="1"/></calcChain>',
    );
    let relsXml = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
    relsXml = relsXml.replace(
      '</Relationships>',
      '<Relationship Id="rIdCalc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>',
    );
    zip.file('xl/_rels/workbook.xml.rels', relsXml);
    let ctXml = await zip.file('[Content_Types].xml')!.async('string');
    ctXml = ctXml.replace(
      '</Types>',
      '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>',
    );
    zip.file('[Content_Types].xml', ctXml);

    const origBytes = await zip.generateAsync({ type: 'uint8array' });
    const model = await parseXlsx(origBytes);
    // Replace master shared formula cell B2 with a literal number
    model.sheets[0].cells['1:1'] = { ...model.sheets[0].cells['1:1'], raw: '999' };

    const savedBytes = await serializeXlsx(model);
    const savedZip = await JSZip.loadAsync(savedBytes);
    expect(savedZip.file('xl/calcChain.xml')).toBeNull();
    expect(await savedZip.file('xl/_rels/workbook.xml.rels')!.async('string')).not.toContain('calcChain');
    expect(await savedZip.file('[Content_Types].xml')!.async('string')).not.toContain('calcChain');

    const reparsed = await parseXlsx(savedBytes);
    expect(reparsed.sheets[0].cells['1:1']?.raw).toBe('999');
    expect(reparsed.sheets[0].cells['2:1']?.raw).toBe('=A3*2');
    expect(reparsed.sheets[0].cells['3:1']?.raw).toBe('=A4*2');
    expect(evaluateCellValue(reparsed.sheets[0], 2, 1)).toBe('40');
    expect(evaluateCellValue(reparsed.sheets[0], 3, 1)).toBe('60');
  });

  it('sets fullCalcOnLoad when an untouched sheet has cross-sheet formulas without calcChain.xml and suggests safe copy names', async () => {
    const workbook = new ExcelJS.Workbook();
    const s1 = workbook.addWorksheet('원본데이터');
    s1.getCell('A1').value = 100;
    const s2 = workbook.addWorksheet('요약');
    s2.getCell('A1').value = { formula: '원본데이터!A1*2', result: 200 };
    const origBytes = new Uint8Array(await workbook.xlsx.writeBuffer());
    const origZip = await JSZip.loadAsync(origBytes);
    expect(origZip.file('xl/calcChain.xml')).toBeNull();

    const model = await parseXlsx(origBytes);
    model.sheets[0].cells['0:0'] = { ...model.sheets[0].cells['0:0'], raw: '250' };
    const savedBytes = await serializeXlsx(model);
    const savedZip = await JSZip.loadAsync(savedBytes);
    expect(await savedZip.file('xl/workbook.xml')!.async('string')).toContain('fullCalcOnLoad="1"');
    expect(await savedZip.file('xl/worksheets/sheet2.xml')!.async('base64')).toBe(
      await origZip.file('xl/worksheets/sheet2.xml')!.async('base64'),
    );

    expect(suggestEditedCopyName('budget.xlsx')).toBe('budget-edited.xlsx');
    expect(suggestEditedCopyName('budget-edited.xlsx')).toBe('budget-edited.xlsx');
    expect(suggestEditedCopyName('report.v1.docx')).toBe('report.v1-edited.docx');
  });

  it('round-trips CSV with commas and quotes properly escaped', () => {
    const csvBytes = new TextEncoder().encode('이름,설명\n"김,민서","""OpenDocs"" 테스트"');
    const wb = parseDelimitedText(csvBytes, ',');
    expect(wb.sheets[0].cells['1:0']?.raw).toBe('김,민서');
    expect(wb.sheets[0].cells['1:1']?.raw).toBe('"OpenDocs" 테스트');

    const out = serializeCsv(wb);
    const reparsed = parseDelimitedText(out, ',');
    expect(reparsed.sheets[0].cells['1:0']?.raw).toBe('김,민서');
    expect(reparsed.sheets[0].cells['1:1']?.raw).toBe('"OpenDocs" 테스트');
  });

  it('round-trips PPTX slides, shapes, tables, and clean speaker notes', async () => {
    const bytes = await serializePptx({
      aspectRatio: '16:9',
      activeSlideIndex: 0,
      slides: [
        {
          id: 'slide-1',
          background: '#FFFFFF',
          elements: [
            {
              id: 'e1',
              type: 'text',
              x: 10,
              y: 12,
              w: 80,
              h: 16,
              text: '발표 제목 테스트',
              fontSize: 32,
              bold: true,
              color: '#0F172A',
            },
            {
              id: 'e2',
              type: 'shape',
              shapeKind: 'ellipse',
              x: 75,
              y: 10,
              w: 15,
              h: 20,
              fill: '#DBEAFE',
            },
            {
              id: 'e3',
              type: 'table',
              x: 10,
              y: 38,
              w: 80,
              h: 36,
              tableRows: [
                ['구분', '목표'],
                ['데스크톱', 'macOS/Win'],
              ],
            },
          ],
          notes: '발표자 메모 확인',
        },
      ],
    });
    expect(await detectDocumentFormat('deck.bin', bytes)).toBe('pptx');

    const parsed = await parsePptx(bytes);
    expect(parsed.slides).toHaveLength(1);
    expect(parsed.slides[0].elements.some((el) => el.text?.includes('발표 제목 테스트'))).toBe(
      true,
    );
    expect(parsed.slides[0].elements.some((el) => el.type === 'shape' && el.shapeKind === 'ellipse')).toBe(
      true,
    );
    const tbl = parsed.slides[0].elements.find((el) => el.type === 'table');
    expect(tbl?.tableRows?.[1]?.[1]).toBe('macOS/Win');
    expect(parsed.slides[0].notes).toBe('발표자 메모 확인');
  });

  it('round-trips PDF with page insertion, rotation, and annotations', async () => {
    const baseBytes = await createBlankPdfBytes('Test PDF');
    expect(await detectDocumentFormat('file.bin', baseBytes)).toBe('pdf');

    const model = await parsePdf(baseBytes);
    expect(model.pages).toHaveLength(2);

    model.pages[0].rotation = 90;
    model.pages.push({ id: 'blank-1', sourceIndex: -1, rotation: 0 });
    model.annotations.push({
      id: 'a1',
      pageId: model.pages[0].id,
      type: 'text',
      x: 0.1,
      y: 0.2,
      text: 'Approved',
      fontSize: 14,
      color: '#DC2626',
    });
    model.annotations.push({
      id: 'a2',
      pageId: model.pages[0].id,
      type: 'highlight',
      x: 0.1,
      y: 0.3,
      w: 0.4,
      h: 0.04,
      color: '#FACC15',
    });
    model.annotations.push({
      id: 'a3',
      pageId: model.pages[0].id,
      type: 'whiteout',
      x: 0.1,
      y: 0.4,
      w: 0.3,
      h: 0.04,
      text: 'Replaced Text',
      fontSize: 12,
      color: '#18181B',
    });

    const savedBytes = await serializePdf(model);
    const loaded = await PDFDocument.load(savedBytes);
    expect(loaded.getPageCount()).toBe(3);
    expect(loaded.getPage(0).getRotation().angle).toBe(90);
  });

  it('converts across Markdown, DOCX, HWPX, XLSX, PPTX, JSON, HTML, and PDF', async () => {
    const mdDoc = await createSampleDocument('markdown');
    expect(getConversionTargets(mdDoc).map((t) => t.target)).toEqual(
      expect.arrayContaining(['docx', 'hwpx', 'pdf', 'html', 'text']),
    );
    const mdToDocx = await convertDocumentToTarget(mdDoc, 'docx');
    expect(await detectDocumentFormat('out.docx', mdToDocx.bytes)).toBe('docx');
    const mdToHwpx = await convertDocumentToTarget(mdDoc, 'hwpx');
    expect(await detectDocumentFormat('out.hwpx', mdToHwpx.bytes)).toBe('hwpx');
    const mdToHtml = await convertDocumentToTarget(mdDoc, 'html');
    expect(new TextDecoder().decode(mdToHtml.bytes)).toContain('<h1>OpenDocs 제품 기획안</h1>');
    const mdToPdf = await convertDocumentToTarget(mdDoc, 'pdf');
    expect((await PDFDocument.load(mdToPdf.bytes)).getPageCount()).toBeGreaterThanOrEqual(1);

    const docxDoc = await createSampleDocument('docx');
    const docxToMd = await convertDocumentToTarget(docxDoc, 'markdown');
    const docxMdText = new TextDecoder().decode(docxToMd.bytes);
    expect(docxMdText).toContain('# 2026년 4분기 프로젝트 보고서');
    expect(docxMdText).toContain('| 단계 | 내용 | 상태 |');
    const docxToPdf = await convertDocumentToTarget(docxDoc, 'pdf');
    expect((await PDFDocument.load(docxToPdf.bytes)).getPageCount()).toBeGreaterThanOrEqual(1);

    const xlsxDoc = await createSampleDocument('xlsx');
    const xlsxToMd = await convertDocumentToTarget(xlsxDoc, 'markdown');
    expect(new TextDecoder().decode(xlsxToMd.bytes)).toContain('클라우드 서버');
    const xlsxToJson = await convertDocumentToTarget(xlsxDoc, 'json');
    expect(JSON.parse(new TextDecoder().decode(xlsxToJson.bytes)).sheets).toHaveLength(2);
    const xlsxToHtml = await convertDocumentToTarget(xlsxDoc, 'html');
    expect(new TextDecoder().decode(xlsxToHtml.bytes)).toContain('<table');
    const xlsxToDocx = await convertDocumentToTarget(xlsxDoc, 'docx');
    expect((await parseDocx(xlsxToDocx.bytes)).html).toContain('클라우드 서버');
    const xlsxToPdf = await convertDocumentToTarget(xlsxDoc, 'pdf');
    expect((await PDFDocument.load(xlsxToPdf.bytes)).getPageCount()).toBeGreaterThanOrEqual(1);

    const pptxDoc = await createSampleDocument('pptx');
    const pptxToMd = await convertDocumentToTarget(pptxDoc, 'markdown');
    const pptxMd = new TextDecoder().decode(pptxToMd.bytes);
    expect(pptxMd).toContain('## Slide 1');
    expect(pptxMd).toContain('> Notes:');
    const pptxToDocx = await convertDocumentToTarget(pptxDoc, 'docx');
    expect((await parseDocx(pptxToDocx.bytes)).html).toContain('OpenDocs 통합 문서 플랫폼');
    const pptxToPdf = await convertDocumentToTarget(pptxDoc, 'pdf');
    expect((await PDFDocument.load(pptxToPdf.bytes)).getPageCount()).toBe(2);

    const jsonRows = JSON.stringify([
      { 지역: '서울', 매출: 2840 },
      { 지역: '부산', 매출: 1360 },
    ]);
    const jsonTableDoc = await openDocumentFromBytes(
      'sales.json',
      new TextEncoder().encode(jsonRows),
      { forceFormat: 'json' },
    );
    expect(getConversionTargets(jsonTableDoc).map((t) => t.target)).toEqual(
      expect.arrayContaining(['xlsx', 'csv']),
    );
    const jsonToXlsx = await convertDocumentToTarget(jsonTableDoc, 'xlsx');
    const parsedFromJson = await parseXlsx(jsonToXlsx.bytes);
    expect(parsedFromJson.sheets[0].cells['1:0']?.raw).toBe('서울');
    const jsonToCsv = await convertDocumentToTarget(jsonTableDoc, 'csv');
    expect(new TextDecoder().decode(jsonToCsv.bytes)).toContain('서울,2840');
  });

  it('builds configurable printable HTML with @page settings, merged/multi-sheet tables, and slide notes', async () => {
    const xlsxDoc = await createSampleDocument('xlsx');
    if (xlsxDoc.payload.kind === 'spreadsheet') {
      xlsxDoc.payload.data.sheets[0].merges = [{ sRow: 0, sCol: 0, eRow: 0, eCol: 1 }];
    }
    const singleSheetHtml = buildPrintableHtml(xlsxDoc, {
      paperSize: 'Letter',
      orientation: 'landscape',
      marginMm: 10,
      scalePercent: 90,
      spreadsheetScope: 'active',
      showGridlines: false,
    });
    expect(singleSheetHtml).toContain('size: Letter landscape;');
    expect(singleSheetHtml).toContain('margin: 10mm;');
    expect(singleSheetHtml).toContain('zoom: 0.9;');
    expect(singleSheetHtml).toContain('colspan="2"');
    expect(singleSheetHtml).toContain('class="grid-off"');
    expect(singleSheetHtml).not.toContain('팀원 목록');

    const allSheetsHtml = buildPrintableHtml(xlsxDoc, { spreadsheetScope: 'all', showGridlines: true });
    expect(allSheetsHtml).toContain('class="grid-on"');
    expect(allSheetsHtml).toContain('월별 예산');
    expect(allSheetsHtml).toContain('팀원 목록');

    const pptxDoc = await createSampleDocument('pptx');
    if (pptxDoc.payload.kind === 'presentation') {
      pptxDoc.payload.data.aspectRatio = '4:3';
    }
    const slidesWithNotes = buildPrintableHtml(pptxDoc, { includeSlideNotes: true });
    expect(slidesWithNotes).toContain('aspect-ratio:4 / 3');
    expect(slidesWithNotes).toContain('발표자 노트:');
    expect(slidesWithNotes).toContain('첫 번째 표지 슬라이드입니다');
  });

  it('evaluates cross-sheet formulas, SUMIFS/COUNTIFS/INDEX/MATCH/IFNA/math/text functions, number formats, and row/col edits', () => {
    const wb: WorkbookModel = {
      activeSheetIndex: 0,
      sheets: [
        {
          id: 's1',
          name: 'Summary',
          rowCount: 15,
          colCount: 8,
          colWidths: { 0: 140, 1: 110 },
          merges: [{ sRow: 0, sCol: 0, eRow: 0, eCol: 1 }],
          cells: {
            '0:0': { raw: "='월별 예산'!B2" },
            '1:0': { raw: "=SUM('월별 예산'!B2:B4)" },
            '2:0': { raw: "=SUMIFS('월별 예산'!C2:C5, '월별 예산'!A2:A5, \"클라우드\", '월별 예산'!B2:B5, \">=100\")" },
            '3:0': { raw: "=COUNTIFS('월별 예산'!A2:A5, \"클라우드\", '월별 예산'!B2:B5, \">=100\")" },
            '4:0': { raw: "=INDEX('월별 예산'!C2:C5, MATCH(\"인건비\", '월별 예산'!A2:A5, 0))" },
            '5:0': { raw: '=IFNA(VLOOKUP("미존재", A1:B2, 2, FALSE), "없음")' },
            '6:0': { raw: '=MOD(17, 5)' },
            '7:0': { raw: '=POWER(2, 5)' },
            '8:0': { raw: '=TRIM("  Open   Docs  ")' },
            '9:0': { raw: '=MID("OpenDocs", 5, 4)' },
            '10:0': { raw: '=SUBSTITUTE("2026-01-01", "-", "/")' },
            '11:0': { raw: '=INDEX(B2:B4, 2)*2' },
            '12:1': { raw: '50' },
          },
        },
        {
          id: 's2',
          name: '월별 예산',
          rowCount: 10,
          colCount: 5,
          cells: {
            '0:0': { raw: 'cross-sheet-same-coord' },
            '1:0': { raw: '클라우드' },
            '1:1': { raw: '120' },
            '1:2': { raw: '300' },
            '2:0': { raw: '클라우드' },
            '2:1': { raw: '80' },
            '2:2': { raw: '150' },
            '3:0': { raw: '인건비' },
            '3:1': { raw: '200' },
            '3:2': { raw: '950' },
            '4:0': { raw: '클라우드' },
            '4:1': { raw: '150' },
            '4:2': { raw: '420' },
          },
        },
      ],
    };
    // Add literal refs for B3 (=row 2, col 1 -> 25) used by INDEX(B2:B4, 2)*2
    wb.sheets[0].cells['2:1'] = { raw: '25' };

    expect(evaluateCellValue(wb.sheets[0], 0, 0, new Set(), wb)).toBe('120');
    expect(evaluateCellValue(wb.sheets[0], 1, 0, new Set(), wb)).toBe('400');
    expect(evaluateCellValue(wb.sheets[0], 2, 0, new Set(), wb)).toBe('720');
    expect(evaluateCellValue(wb.sheets[0], 3, 0, new Set(), wb)).toBe('2');
    expect(evaluateCellValue(wb.sheets[0], 4, 0, new Set(), wb)).toBe('950');
    expect(evaluateCellValue(wb.sheets[0], 5, 0, new Set(), wb)).toBe('없음');
    expect(evaluateCellValue(wb.sheets[0], 6, 0, new Set(), wb)).toBe('2');
    expect(evaluateCellValue(wb.sheets[0], 7, 0, new Set(), wb)).toBe('32');
    expect(evaluateCellValue(wb.sheets[0], 8, 0, new Set(), wb)).toBe('Open Docs');
    expect(evaluateCellValue(wb.sheets[0], 9, 0, new Set(), wb)).toBe('Docs');
    expect(evaluateCellValue(wb.sheets[0], 10, 0, new Set(), wb)).toBe('2026/01/01');
    expect(evaluateCellValue(wb.sheets[0], 11, 0, new Set(), wb)).toBe('50');

    expect(formatCellDisplay('1234567', 'number')).toBe('1,234,567');
    expect(formatCellDisplay('15000', 'currency_krw')).toBe('₩15,000');
    expect(formatCellDisplay('42.5', 'currency_usd')).toBe('$42.50');
    expect(formatCellDisplay('0.125', 'percent')).toBe('12.5%');

    const withInsertedRow = insertSheetRow(wb.sheets[0], 2);
    expect(withInsertedRow.rowCount).toBe(16);
    expect(withInsertedRow.cells['3:1']?.raw).toBe('25');
    expect(withInsertedRow.cells['2:1']).toBeUndefined();
    const withDeletedRow = deleteSheetRow(withInsertedRow, 2);
    expect(withDeletedRow.cells['2:1']?.raw).toBe('25');

    const withInsertedCol = insertSheetCol(wb.sheets[0], 1);
    expect(withInsertedCol.colWidths?.[2]).toBe(110);
    expect(withInsertedCol.merges?.[0]).toEqual({ sRow: 0, sCol: 0, eRow: 0, eCol: 2 });
    const withDeletedCol = deleteSheetCol(withInsertedCol, 1);
    expect(withDeletedCol.colWidths?.[1]).toBe(110);
    expect(withDeletedCol.merges?.[0]).toEqual({ sRow: 0, sCol: 0, eRow: 0, eCol: 1 });
  });

  it('serializes font sizes, horizontal rules, and code blocks in DOCX; round-trips PPTX shape text; and embeds PDF signatures', async () => {
    const docxBytes = await serializeDocx(
      '<p><span style="font-size: 18pt">강조 제목</span></p><hr /><pre><code>const x = 1;</code></pre>',
    );
    const docxZip = await JSZip.loadAsync(docxBytes);
    const docXml = await docxZip.file('word/document.xml')!.async('string');
    expect(docXml).toContain('w:sz w:val="36"');
    expect(docXml).toContain('pBdr');
    expect(docXml).toContain('const x = 1;');

    const pptxBytes = await serializePptx({
      aspectRatio: '16:9',
      activeSlideIndex: 0,
      slides: [
        {
          id: 's1',
          background: '#FFFFFF',
          notes: '',
          elements: [
            {
              id: 'shape-1',
              type: 'shape',
              shapeKind: 'roundRect',
              x: 20,
              y: 25,
              w: 40,
              h: 22,
              fill: '#DBEAFE',
              borderColor: '#1D4ED8',
              text: '핵심 요약 도형',
              fontSize: 16,
              bold: true,
              align: 'center',
              color: '#0F172A',
            },
          ],
        },
      ],
    });
    const parsedPptx = await parsePptx(pptxBytes);
    const shapeEl = parsedPptx.slides[0].elements.find((e) => e.text === '핵심 요약 도형');
    expect(shapeEl).toBeDefined();
    expect(shapeEl?.type).toBe('shape');
    expect(shapeEl?.fill).toBe('#DBEAFE');

    const blankPdf = await createBlankPdfBytes('Signature Test');
    const pdfModel = await parsePdf(blankPdf);
    pdfModel.annotations.push({
      id: 'sig-1',
      pageId: pdfModel.pages[0].id,
      type: 'signature',
      x: 0.65,
      y: 0.78,
      w: 0.24,
      h: 0.1,
      color: '#18181B',
      imageDataUrl: TINY_PNG_DATA_URL,
    });
    const signedPdfBytes = await serializePdf(pdfModel);
    const loadedSigned = await PDFDocument.load(signedPdfBytes);
    expect(loadedSigned.getPageCount()).toBe(2);
    expect(signedPdfBytes.byteLength).toBeGreaterThan(blankPdf.byteLength);
  });

  it('round-trips HWPX font-size, line-height, horizontal rules, and code blocks cleanly', async () => {
    const html = `
      <p style="line-height: 1.8"><span style="font-size: 18pt">확대 본문</span></p>
      <hr />
      <pre><code>const hwpx = true;</code></pre>
    `;
    const bytes = await serializeHwpx(html);
    const parsed = await parseHwpx(bytes);
    expect(parsed.html).toContain('font-size: 18pt');
    expect(parsed.html).toContain('line-height: 1.8');
    expect(parsed.html).toContain('<hr />');
    expect(parsed.html).toContain('<pre><code>const hwpx = true;</code></pre>');
  });

  it('renders PPTX slide elements (shapes, tables, images), structures extracted PDF text, and evaluates arithmetic without eval', async () => {
    const richDeckDoc = await openDocumentFromBytes(
      'layout.pptx',
      await serializePptx({
        aspectRatio: '16:9',
        activeSlideIndex: 0,
        slides: [
          {
            id: 's1',
            background: '#FFFFFF',
            notes: 'Speaker memo',
            elements: [
              {
                id: 'e1',
                type: 'shape',
                shapeKind: 'ellipse',
                x: 8,
                y: 12,
                w: 30,
                h: 22,
                fill: '#DBEAFE',
                borderColor: '#1D4ED8',
                text: 'Shape Badge',
                fontSize: 16,
                align: 'center',
                color: '#0F172A',
              },
              {
                id: 'e2',
                type: 'table',
                x: 42,
                y: 12,
                w: 48,
                h: 30,
                tableRows: [
                  ['Item', 'Qty'],
                  ['Widget', '5'],
                ],
              },
              {
                id: 'e3',
                type: 'image',
                x: 10,
                y: 50,
                w: 25,
                h: 25,
                imageDataUrl: TINY_PNG_DATA_URL,
              },
            ],
          },
        ],
      }),
    );
    const pptxPdf = await convertDocumentToTarget(richDeckDoc, 'pdf');
    const loadedPdf = await PDFDocument.load(pptxPdf.bytes);
    expect(loadedPdf.getPageCount()).toBe(1);

    const structuredHtml = pdfExtractedPagesToHtml([
      {
        page: 1,
        text: [
          '1. 사업 개요',
          '',
          '본 문서는 오프라인 문서 엔진 테스트용',
          '연속 본문 단락입니다.',
          '',
          '• 첫 번째 항목',
          '• 두 번째 항목',
          '',
          '항목\t수량\t상태',
          '서버\t3대\t정상',
        ].join('\n'),
      },
    ]);
    expect(structuredHtml).toContain('<h3>1. 사업 개요</h3>');
    expect(structuredHtml).toContain('<p>본 문서는 오프라인 문서 엔진 테스트용 연속 본문 단락입니다.</p>');
    expect(structuredHtml).toContain('<ul><li>첫 번째 항목</li><li>두 번째 항목</li></ul>');
    expect(structuredHtml).toContain('<table><tbody><tr><th>항목</th>');

    const mathWb: WorkbookModel = {
      activeSheetIndex: 0,
      sheets: [
        {
          id: 'm1',
          name: 'Math',
          rowCount: 6,
          colCount: 3,
          cells: {
            '0:0': { raw: '=-(3+4)*2' },
            '1:0': { raw: '=(100+50)*20%' },
            '2:0': { raw: '=10/0' },
          },
        },
      ],
    };
    expect(evaluateCellValue(mathWb.sheets[0], 0, 0, new Set(), mathWb)).toBe('-14');
    expect(evaluateCellValue(mathWb.sheets[0], 1, 0, new Set(), mathWb)).toBe('30');
    expect(evaluateCellValue(mathWb.sheets[0], 2, 0, new Set(), mathWb)).toBe('#ERR');
  });

  it('shifts relative/absolute formula refs and computes fill series accurately', () => {
    expect(shiftFormulaRefs('=SUM(A1:B2)+$C$1+Sheet2!D4+"A1"+LOG10(E5)', 2, 1)).toBe(
      '=SUM(B3:C4)+$C$1+Sheet2!E6+"A1"+LOG10(F7)',
    );
    expect(shiftFormulaRefs("='Revenue Data'!$A2+B$3", 3, 2)).toBe("='Revenue Data'!$A5+D$3");
    expect(shiftFormulaRefs('=A1', -5, -3)).toBe('=A1');
    expect(shiftFormulaRefs('plain text', 2, 2)).toBe('plain text');

    expect(computeFillSeries(['10', '20'], 3)).toEqual(['30', '40', '50']);
    expect(computeFillSeries(['1.1', '1.2'], 2)).toEqual(['1.3', '1.4']);
    expect(computeFillSeries(['Q1', 'Q2'], 3)).toEqual(['Q1', 'Q2', 'Q1']);
  });
});
