import { describe, expect, it } from 'vitest';
import { link, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import ExcelJS from 'exceljs';
import { createSampleDocument, serializeDocumentToBytes } from '../../formats';
import { parseLegacySpreadsheet } from '../../formats/spreadsheet';
import { parsePptx } from '../../formats/pptx';
import {
  applyPatchOps,
  diffDocuments,
  inspectDocument,
  readDocumentSlice,
  searchDocument,
  validateDocument,
} from '../engine';
import { executeMcpTool, handleMcpRequest } from '../mcpServer';

function mcpResult<T>(res: { result?: unknown } | null | undefined): T {
  expect(res?.result).toBeDefined();
  return res!.result as T;
}

describe('OpenDocs AI Agent Engine & MCP Protocol', () => {
  it('inspects, reads, searches, patches, diffs, and validates HWPX documents', async () => {
    const doc = await createSampleDocument('hwpx');
    const info = inspectDocument(doc);
    expect(info.format).toBe('hwpx');
    expect((info.summary.tableCount as number) >= 1).toBe(true);

    const hits = searchDocument(doc, '한컴오피스');
    expect(hits.length).toBeGreaterThan(0);

    const { document: edited, appliedCount } = applyPatchOps(doc, [
      { op: 'set_header', text: '에이전트 개정판' },
      { op: 'set_table_cell', tableIndex: 0, row: 1, col: 2, text: '검증 완료' },
      { op: 'add_table_row', tableIndex: 0, cells: ['AI 자동화', '에이전트팀', 'MCP 연동'] },
      { op: 'insert_block', afterIndex: 0, markdown: '## 에이전트 요약\n자동으로 추가된 섹션입니다.' },
    ]);
    expect(appliedCount).toBe(4);

    const diff = diffDocuments(doc, edited);
    expect(diff.changed).toBe(true);
    expect(diff.changes.some((c) => c.location === 'header' && c.after === '에이전트 개정판')).toBe(true);

    const md = readDocumentSlice(edited, { format: 'markdown' });
    expect(md).toContain('검증 완료');
    expect(md).toContain('AI 자동화');
    expect(md).toContain('에이전트 요약');

    const validation = await validateDocument(edited);
    expect(validation.valid).toBe(true);
    expect(validation.metrics.serializedFormat).toBe('hwpx');
  });

  it('patches XLSX with cells, ranges, merges and catches formula errors in validation', async () => {
    const doc = await createSampleDocument('xlsx');
    const { document: edited } = applyPatchOps(doc, [
      { op: 'set_range', start: 'A6', values: [['신규 인프라', '4', '50000', '=B6*C6']] },
      { op: 'merge_cells', range: 'A8:D8' },
      { op: 'set_cell', cell: 'A8', value: '비고: 자동 집계' },
    ]);

    const md = readDocumentSlice(edited, { format: 'markdown' });
    expect(md).toContain('신규 인프라');
    expect(md).toContain('200000');

    const okReport = await validateDocument(edited);
    expect(okReport.valid).toBe(true);

    // Introduce intentional circular reference and confirm validator catches it
    const { document: broken } = applyPatchOps(edited, [
      { op: 'set_cell', cell: 'E1', value: '=E2' },
      { op: 'set_cell', cell: 'E2', value: '=E1' },
    ]);
    const badReport = await validateDocument(broken);
    expect(badReport.valid).toBe(false);
    expect(badReport.errors.some((e) => e.includes('#CYCLE!'))).toBe(true);
  });

  it('patches PPTX slides, PDF pages/whiteout, and JSON paths cleanly', async () => {
    const pptx = await createSampleDocument('pptx');
    const { document: pptxEdited } = applyPatchOps(pptx, [
      { op: 'replace_text', slide: 1, find: 'OpenDocs', replace: 'OpenDocs AI' },
      { op: 'add_slide', title: '에이전트 결론', body: '자동화 완료', notes: '최종 요약' },
    ]);
    expect(inspectDocument(pptxEdited).summary.slideCount).toBe(3);
    expect(readDocumentSlice(pptxEdited, { slide: 3 })).toContain('에이전트 결론');

    const pdf = await createSampleDocument('pdf');
    const { document: pdfEdited } = applyPatchOps(pdf, [
      { op: 'pdf_add_whiteout', page: 1, x: 0.1, y: 0.2, w: 0.3, h: 0.04, text: 'Updated' },
      { op: 'pdf_rotate_page', page: 1, degrees: 90 },
      { op: 'pdf_insert_blank_page', afterPage: 2 },
    ]);
    const pdfValidation = await validateDocument(pdfEdited);
    expect(pdfValidation.valid).toBe(true);
    expect(pdfValidation.metrics.pdfPages).toBe(3);

    const jsonDoc = await createSampleDocument('json');
    const { document: jsonEdited } = applyPatchOps(jsonDoc, [
      { op: 'set_json_path', path: 'agentNative', value: true },
      { op: 'set_json_path', path: 'platforms[0]', value: 'web-agent' },
    ]);
    const parsedJson = JSON.parse(readDocumentSlice(jsonEdited, { format: 'text' }));
    expect(parsedJson.agentNative).toBe(true);
    expect(parsedJson.platforms[0]).toBe('web-agent');
  });

  it('never treats a hard link to the input as a separate conversion or rebuilt copy', async () => {
    const tmpDir = await mkdtemp(path.join(os.tmpdir(), 'opendocs-alias-'));
    try {
      const { bytes } = await serializeDocumentToBytes(await createSampleDocument('hwpx'));
      const source = path.join(tmpDir, 'original.hwpx');
      const outputPath = path.join(tmpDir, 'alias.hwpx');
      await writeFile(source, bytes);
      await link(source, outputPath);
      await expect(executeMcpTool('opendocs_edit', {
        path: source, outputPath, ops: [{op:'insert_block',afterIndex:0,markdown:'새 문장'}],
      })).rejects.toThrow(/다른 파일/);
      await expect(executeMcpTool('opendocs_convert', {inputPath:source,outputPath})).rejects.toThrow(/다른 파일/);
      expect(Buffer.from(bytes).equals(await readFile(source))).toBe(true);
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  });

  it('handles full MCP JSON-RPC lifecycle (initialize, tools/list, edit dryRun & save, convert, diff)', async () => {
    const tmpDir = await mkdtemp(path.join(os.tmpdir(), 'opendocs-mcp-'));
    try {
      const sample = await createSampleDocument('hwpx');
      const { bytes } = await serializeDocumentToBytes(sample);
      const hwpxPath = path.join(tmpDir, 'report.hwpx');
      const editedPath = path.join(tmpDir, 'report-v2.hwpx');
      const docxPath = path.join(tmpDir, 'report-v2.docx');
      await writeFile(hwpxPath, bytes);

      const initRes = await handleMcpRequest({ id: 1, method: 'initialize' });
      expect(mcpResult<{ serverInfo: { name: string } }>(initRes).serverInfo.name).toBe('opendocs');

      const listRes = await handleMcpRequest({ id: 2, method: 'tools/list' });
      const tools = mcpResult<{ tools: Array<{ name: string }> }>(listRes).tools;
      expect(tools.map((t) => t.name)).toContain('opendocs_edit');

      const editRes = await handleMcpRequest({
        id: 3,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: hwpxPath,
            outputPath: editedPath,
            ops: [{ op: 'replace_text', find: '한컴오피스', replace: '한컴오피스 2026' }],
          },
        },
      });
      const editText = mcpResult<{ content: Array<{ text: string }> }>(editRes).content[0].text;
      const editJson = JSON.parse(editText);
      expect(editJson.validation.valid).toBe(true);
      expect(editJson.diff.changed).toBe(true);

      const convRes = await handleMcpRequest({
        id: 4,
        method: 'tools/call',
        params: {
          name: 'opendocs_convert',
          arguments: { inputPath: editedPath, outputPath: docxPath },
        },
      });
      const convJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(convRes).content[0].text,
      );
      expect(convJson.toFormat).toBe('docx');

      const diffRes = await handleMcpRequest({
        id: 5,
        method: 'tools/call',
        params: {
          name: 'opendocs_diff',
          arguments: { pathA: hwpxPath, pathB: editedPath },
        },
      });
      const diffJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(diffRes).content[0].text,
      );
      expect(diffJson.changed).toBe(true);
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  });

  it('patches split HWPX runs, preserves border styles and rolls back from the backup', async () => {
    const tmpDir = await mkdtemp(path.join(os.tmpdir(), 'opendocs-inplace-'));
    try {
      const hwpxSample = await createSampleDocument('hwpx');
      const { bytes: baseHwpx } = await serializeDocumentToBytes(hwpxSample);
      const hZip = await JSZip.loadAsync(baseHwpx);
      let secXml = await hZip.file('Contents/section0.xml')!.async('string');
      secXml = secXml.replace(
        '한컴오피스 호환 확인',
        '</hp:t></hp:run><hp:run charPrIDRef="0"><hp:t>한컴</hp:t></hp:run><hp:run charPrIDRef="0"><hp:t>오피스 호환 확인',
      );
      secXml = secXml.replace('borderFillIDRef="3"', 'borderFillIDRef="99"');
      hZip.file('Contents/section0.xml', secXml);
      const hwpxPath = path.join(tmpDir, 'official.hwpx');
      await writeFile(hwpxPath, await hZip.generateAsync({ type: 'uint8array' }));

      const hEditRes = await handleMcpRequest({
        id: 10,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: hwpxPath,
            ops: [{ op: 'replace_text', find: '한컴오피스', replace: '한글 2026' }],
          },
        },
      });
      const hEdit = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(hEditRes).content[0].text,
      );
      expect(hEdit.patchMode).toBe('in-place-xml');
      expect(hEdit.backupPath).toContain('.opendocs-history');

      // Verify custom borderFillIDRef="99" survived completely untouched
      const afterHwpxZip = await JSZip.loadAsync(await readFile(hwpxPath));
      const afterSecXml = await afterHwpxZip.file('Contents/section0.xml')!.async('string');
      expect(afterSecXml).toContain('borderFillIDRef="99"');
      expect(afterSecXml).toContain('한글 2026');

      // Test rollback restores original content
      const rbRes = await handleMcpRequest({
        id: 11,
        method: 'tools/call',
        params: { name: 'opendocs_rollback', arguments: { path: hwpxPath } },
      });
      const rbJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(rbRes).content[0].text,
      );
      expect(rbJson.restoredPath).toBe(hwpxPath);
      const restoredZip = await JSZip.loadAsync(await readFile(hwpxPath));
      const restoredSec = await restoredZip.file('Contents/section0.xml')!.async('string');
      expect(restoredSec).not.toContain('한글 2026');
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  });

  it('patches split DOCX runs in place without replacing cell shading', async () => {
    const tmpDir = await mkdtemp(path.join(os.tmpdir(), 'opendocs-docx-inplace-'));
    try {
      const docxSample = await createSampleDocument('docx');
      const { bytes: baseDocx } = await serializeDocumentToBytes(docxSample);
      const dZip = await JSZip.loadAsync(baseDocx);
      let dXml = await dZip.file('word/document.xml')!.async('string');
      dXml = dXml.replace('OpenDocs', '</w:t></w:r><w:r><w:t>Open</w:t></w:r><w:r><w:t>Docs');
      dXml = dXml.replace('<w:tc>', '<w:tc><w:tcPr><w:shd w:val="clear" w:fill="FFEEAA"/></w:tcPr>');
      dZip.file('word/document.xml', dXml);
      const docxPath = path.join(tmpDir, 'contract.docx');
      await writeFile(docxPath, await dZip.generateAsync({ type: 'uint8array' }));

      const dEditRes = await handleMcpRequest({
        id: 12,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: docxPath,
            ops: [{ op: 'replace_text', find: 'OpenDocs', replace: 'OpenDocs Enterprise' }],
          },
        },
      });
      const dEdit = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(dEditRes).content[0].text,
      );
      expect(dEdit.patchMode).toBe('in-place-xml');
      const afterDocxZip = await JSZip.loadAsync(await readFile(docxPath));
      const afterDocXml = await afterDocxZip.file('word/document.xml')!.async('string');
      expect(afterDocXml).toContain('FFEEAA');
      expect(afterDocXml).toContain('OpenDocs Enterprise');
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  });

  it('patches PPTX slide text in place', async () => {
    const tmpDir = await mkdtemp(path.join(os.tmpdir(), 'opendocs-pptx-inplace-'));
    try {
      const pptxPath = path.join(tmpDir, 'deck.pptx');
      await handleMcpRequest({
        id: 13,
        method: 'tools/call',
        params: { name: 'opendocs_create', arguments: { outputPath: pptxPath } },
      });
      const pEditRes = await handleMcpRequest({
        id: 14,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: pptxPath,
            ops: [{ op: 'replace_text', slide: 1, find: 'OpenDocs 통합 문서 플랫폼', replace: 'OpenDocs Studio' }],
          },
        },
      });
      const pEdit = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(pEditRes).content[0].text,
      );
      expect(pEdit.patchMode).toBe('in-place-xml');
      // Fitting can split the title across several XML runs.
      const saved = await parsePptx(Uint8Array.from(await readFile(pptxPath)));
      const titles = saved.slides[0].elements.map(element => element.text);
      expect(titles).toContain('OpenDocs Studio');
      expect(titles).not.toContain('OpenDocs 통합 문서 플랫폼');
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  });

  it('supports Node PDF body text extraction, Korean fontkit annotation embedding, merge, split, and ODS parsing', async () => {
    const tmpDir = await mkdtemp(path.join(os.tmpdir(), 'opendocs-pdf-ods-'));
    try {
      const pdfA = path.join(tmpDir, 'a.pdf');
      const pdfB = path.join(tmpDir, 'b.pdf');
      const mergedPdf = path.join(tmpDir, 'merged.pdf');
      const splitPdf = path.join(tmpDir, 'split.pdf');

      await handleMcpRequest({
        id: 20,
        method: 'tools/call',
        params: { name: 'opendocs_create', arguments: { outputPath: pdfA, title: 'Alpha Report' } },
      });
      await handleMcpRequest({
        id: 21,
        method: 'tools/call',
        params: { name: 'opendocs_create', arguments: { outputPath: pdfB, title: 'Beta Report' } },
      });

      // Read & search real PDF body text in Node
      const readRes = await handleMcpRequest({
        id: 22,
        method: 'tools/call',
        params: { name: 'opendocs_read', arguments: { path: pdfA, page: 1 } },
      });
      const readJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(readRes).content[0].text,
      );
      expect(readJson.content).toContain('Alpha Report');

      const searchRes = await handleMcpRequest({
        id: 23,
        method: 'tools/call',
        params: { name: 'opendocs_search', arguments: { path: pdfA, query: 'Alpha' } },
      });
      const searchJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(searchRes).content[0].text,
      );
      expect(searchJson.count).toBeGreaterThan(0);

      // Embed real Korean text annotation into PDF in Node via @pdf-lib/fontkit
      const koEditRes = await handleMcpRequest({
        id: 24,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: pdfA,
            ops: [{ op: 'pdf_add_text', page: 1, x: 0.1, y: 0.3, text: '한글 검토 승인 완료' }],
          },
        },
      });
      const koEdit = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(koEditRes).content[0].text,
      );
      expect(koEdit.validation.valid).toBe(true);

      // Verify Korean text was actually embedded as vector text extractable by pdfjs!
      const readAfterKo = await handleMcpRequest({
        id: 25,
        method: 'tools/call',
        params: { name: 'opendocs_read', arguments: { path: pdfA, page: 1 } },
      });
      const readAfterKoJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(readAfterKo).content[0].text,
      );
      expect(readAfterKoJson.content).toContain('한글 검토 승인 완료');

      // Merge 2 PDFs (2 + 2 = 4 pages) then split pages "1,3" -> 2 pages
      const mergeRes = await handleMcpRequest({
        id: 26,
        method: 'tools/call',
        params: {
          name: 'opendocs_pdf_merge',
          arguments: { inputPaths: [pdfA, pdfB], outputPath: mergedPdf },
        },
      });
      const mergeJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(mergeRes).content[0].text,
      );
      expect(mergeJson.pageCount).toBe(4);

      await handleMcpRequest({
        id: 27,
        method: 'tools/call',
        params: {
          name: 'opendocs_pdf_split',
          arguments: { inputPath: mergedPdf, pages: '1,3', outputPath: splitPdf },
        },
      });
      const splitVal = await handleMcpRequest({
        id: 28,
        method: 'tools/call',
        params: { name: 'opendocs_validate', arguments: { path: splitPdf } },
      });
      const splitValJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(splitVal).content[0].text,
      );
      expect(splitValJson.metrics.pdfPages).toBe(2);

      // Zero-vulnerability ODS XML parser test
      const odsZip = new JSZip();
      odsZip.file(
        'content.xml',
        `<?xml version="1.0" encoding="UTF-8"?>
        <office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
          <office:body><office:spreadsheet>
            <table:table table:name="매출">
              <table:table-row>
                <table:table-cell table:number-columns-spanned="2"><text:p>분기 요약</text:p></table:table-cell>
                <table:covered-table-cell/>
              </table:table-row>
              <table:table-row>
                <table:table-cell><text:p>항목</text:p></table:table-cell>
                <table:table-cell office:value="500"><text:p>500</text:p></table:table-cell>
              </table:table-row>
            </table:table>
          </office:spreadsheet></office:body>
        </office:document-content>`,
      );
      const odsBytes = await odsZip.generateAsync({ type: 'uint8array' });
      const odsWb = await parseLegacySpreadsheet(odsBytes);
      expect(odsWb.sheets[0].name).toBe('매출');
      expect(odsWb.sheets[0].cells['1:1']?.raw).toBe('500');
      expect(odsWb.sheets[0].merges).toEqual([{ sRow: 0, sCol: 0, eRow: 0, eCol: 1 }]);
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  });

  it('patches XLSX in-place via MCP preserving shapes/borders/numFmts/printerSettings and blocks unsafe lossy overwrites', async () => {
    const tmpDir = await mkdtemp(path.join(os.tmpdir(), 'opendocs-xlsx-inplace-'));
    try {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('예산', {
        pageSetup: { paperSize: 9, orientation: 'portrait' },
      });
      ws.getCell('A1').value = '항목';
      ws.getCell('B1').value = '수량';
      ws.getCell('C1').value = '단가';
      ws.getCell('D1').value = '합계';
      ws.getCell('A2').value = '서버';
      ws.getCell('B2').value = 2;
      ws.getCell('C2').value = 50000;
      ws.getCell('D2').value = { formula: 'B2*C2', result: 100000 };
      ws.getCell('C2').numFmt = '#,##0"원"';
      ws.getCell('D2').numFmt = '#,##0"원"';
      ws.getCell('B2').border = { bottom: { style: 'medium' } };

      const baseZip = await JSZip.loadAsync(new Uint8Array(await wb.xlsx.writeBuffer()));
      baseZip.file(
        'xl/drawings/drawing1.xml',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>',
      );
      baseZip.file('xl/printerSettings/printerSettings1.bin', new Uint8Array([1, 2, 3, 4]));
      baseZip.file(
        'xl/worksheets/_rels/sheet1.xml.rels',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' +
          '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings" Target="../printerSettings/printerSettings1.bin"/>' +
          '</Relationships>',
      );
      let wsXml = await baseZip.file('xl/worksheets/sheet1.xml')!.async('string');
      wsXml = wsXml.replace(
        '</sheetData>',
        '<row r="5"><c r="F5"><f t="array" ref="F5:F5">SUM(B2:B2)</f><v>2</v></c></row></sheetData>',
      );
      wsXml = wsXml.replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>');
      baseZip.file('xl/worksheets/sheet1.xml', wsXml);
      let ctXml = await baseZip.file('[Content_Types].xml')!.async('string');
      ctXml = ctXml.replace(
        '</Types>',
        '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>' +
          '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
      );
      baseZip.file('[Content_Types].xml', ctXml);

      const origBytes = await baseZip.generateAsync({ type: 'uint8array' });
      const xlsxPath = path.join(tmpDir, 'budget.xlsx');
      const copyOutPath = path.join(tmpDir, 'budget-rebuilt.xlsx');
      await writeFile(xlsxPath, origBytes);

      // 1. Surgical cell + range edit -> in-place-xml, zero warnings, original parts intact
      const okRes = await handleMcpRequest({
        id: 40,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: xlsxPath,
            ops: [
              { op: 'set_cell', sheet: '예산', cell: 'B2', value: '5' },
              { op: 'set_range', sheet: '예산', start: 'A3', values: [['네트워크', '3', '10000', '=B3*C3']] },
            ],
          },
        },
      });
      const okJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(okRes).content[0].text,
      );
      expect(okJson.patchMode).toBe('in-place-xml');
      expect(okJson.warnings).toBeUndefined();
      expect(okJson.validation.valid).toBe(true);

      const patchedZip = await JSZip.loadAsync(await readFile(xlsxPath));
      expect(await patchedZip.file('xl/styles.xml')?.async('base64')).toBe(
        await baseZip.file('xl/styles.xml')?.async('base64'),
      );
      expect(await patchedZip.file('xl/drawings/drawing1.xml')?.async('base64')).toBe(
        await baseZip.file('xl/drawings/drawing1.xml')?.async('base64'),
      );
      expect(await patchedZip.file('xl/printerSettings/printerSettings1.bin')?.async('base64')).toBe(
        await baseZip.file('xl/printerSettings/printerSettings1.bin')?.async('base64'),
      );
      const verifyWb = new ExcelJS.Workbook();
      const diskBytes = await readFile(xlsxPath);
      await verifyWb.xlsx.load(
        diskBytes.buffer.slice(diskBytes.byteOffset, diskBytes.byteOffset + diskBytes.byteLength) as ArrayBuffer,
      );
      const verifyWs = verifyWb.getWorksheet('예산')!;
      expect(verifyWs.getCell('B2').value).toBe(5);
      expect((verifyWs.getCell('D2').value as { result?: number }).result).toBe(250000);
      expect((verifyWs.getCell('D3').value as { result?: number }).result).toBe(30000);
      expect(verifyWs.getCell('D2').numFmt).toBe('#,##0"원"');
      expect(verifyWs.getCell('B2').border?.bottom?.style).toBe('medium');

      // 2. Dry-run of unsupported edit (style change) warns about model-rebuild & lostFeatures
      const dryLossyRes = await handleMcpRequest({
        id: 41,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: xlsxPath,
            dryRun: true,
            ops: [{ op: 'set_cell', sheet: '예산', cell: 'A2', value: '서버2', style: { bold: true } }],
          },
        },
      });
      const dryLossy = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(dryLossyRes).content[0].text,
      );
      expect(dryLossy.patchMode).toBe('model-rebuild');
      expect(dryLossy.lostFeatures).toEqual(
        expect.arrayContaining(['도형/이미지', '셀 테두리', '숫자 표시 형식', '프린터/인쇄 설정']),
      );
      expect(dryLossy.warnings.length).toBeGreaterThan(0);

      // 3. Direct overwrite with unsupported edit (add_sheet / array formula) is blocked by default
      const beforeBlockedBytes = new Uint8Array(await readFile(xlsxPath));
      const blockedRes = await handleMcpRequest({
        id: 42,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: xlsxPath,
            ops: [{ op: 'add_sheet', name: '요약' }],
          },
        },
      });
      expect(mcpResult<{ isError?: boolean }>(blockedRes).isError).toBe(true);
      expect(
        mcpResult<{ content: Array<{ text: string }> }>(blockedRes).content[0].text,
      ).toContain('원본 XLSX 서식 손실 방지');
      // Original file on disk must be untouched
      expect(Buffer.compare(Buffer.from(beforeBlockedBytes), await readFile(xlsxPath))).toBe(0);

      // Array formula cell edit is also blocked from lossy overwrite
      const arrayBlockedRes = await handleMcpRequest({
        id: 43,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: xlsxPath,
            ops: [{ op: 'set_cell', sheet: '예산', cell: 'F5', value: '99' }],
          },
        },
      });
      expect(mcpResult<{ isError?: boolean }>(arrayBlockedRes).isError).toBe(true);
      expect(
        mcpResult<{ content: Array<{ text: string }> }>(arrayBlockedRes).content[0].text,
      ).toContain('배열 수식');

      // 4. Safe separate outputPath succeeds with explicit warnings and leaves original untouched
      const safeOutRes = await handleMcpRequest({
        id: 44,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: xlsxPath,
            outputPath: copyOutPath,
            ops: [{ op: 'add_sheet', name: '요약' }],
          },
        },
      });
      const safeOut = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(safeOutRes).content[0].text,
      );
      expect(safeOut.patchMode).toBe('model-rebuild');
      expect(safeOut.savedPath).toBe(copyOutPath);
      expect(safeOut.warnings.length).toBeGreaterThan(0);
      expect(Buffer.compare(Buffer.from(beforeBlockedBytes), await readFile(xlsxPath))).toBe(0);

      // 5. Explicit allowLossyOverwrite: true permits overwrite with backup snapshot
      const forceRes = await handleMcpRequest({
        id: 45,
        method: 'tools/call',
        params: {
          name: 'opendocs_edit',
          arguments: {
            path: xlsxPath,
            allowLossyOverwrite: true,
            ops: [{ op: 'add_sheet', name: '강제추가' }],
          },
        },
      });
      const forceJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(forceRes).content[0].text,
      );
      expect(forceJson.patchMode).toBe('model-rebuild');
      expect(forceJson.backupPath).toContain('.opendocs-history');
      expect(forceJson.warnings.length).toBeGreaterThan(0);
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  }, 15000);

  it('blocks accidental model-rebuild overwrites on formatted DOCX, HWPX, and PPTX unless outputPath or allowLossyOverwrite is set', async () => {
    const tmpDir = await mkdtemp(path.join(os.tmpdir(), 'opendocs-office-guard-'));
    try {
      const cases: Array<{
        ext: 'docx' | 'hwpx' | 'pptx';
        ops: Array<Record<string, unknown>>;
      }> = [
        { ext: 'docx', ops: [{ op: 'insert_block', afterIndex: 0, markdown: '새 문단' }] },
        { ext: 'hwpx', ops: [{ op: 'insert_block', afterIndex: 0, markdown: '새 문단' }] },
        { ext: 'pptx', ops: [{ op: 'add_slide', title: '추가 슬라이드' }] },
      ];

      for (let i = 0; i < cases.length; i++) {
        const { ext, ops } = cases[i];
        const filePath = path.join(tmpDir, `sample.${ext}`);
        const copyPath = path.join(tmpDir, `sample-copy.${ext}`);
        await handleMcpRequest({
          id: 60 + i * 10,
          method: 'tools/call',
          params: { name: 'opendocs_create', arguments: { outputPath: filePath } },
        });
        const beforeBytes = new Uint8Array(await readFile(filePath));

        // 1. Dry-run reports model-rebuild + lostFeatures + warnings
        const dryRes = await handleMcpRequest({
          id: 61 + i * 10,
          method: 'tools/call',
          params: { name: 'opendocs_edit', arguments: { path: filePath, dryRun: true, ops } },
        });
        const dryJson = JSON.parse(
          mcpResult<{ content: Array<{ text: string }> }>(dryRes).content[0].text,
        );
        expect(dryJson.patchMode).toBe('model-rebuild');
        expect(dryJson.lostFeatures.length).toBeGreaterThan(0);
        expect(dryJson.warnings.length).toBeGreaterThan(0);

        // 2. Direct overwrite without --out or allowLossyOverwrite is blocked
        const blockedRes = await handleMcpRequest({
          id: 62 + i * 10,
          method: 'tools/call',
          params: { name: 'opendocs_edit', arguments: { path: filePath, ops } },
        });
        expect(mcpResult<{ isError?: boolean }>(blockedRes).isError).toBe(true);
        expect(
          mcpResult<{ content: Array<{ text: string }> }>(blockedRes).content[0].text,
        ).toContain(`원본 ${ext.toUpperCase()} 서식 손실 방지`);
        expect(Buffer.compare(Buffer.from(beforeBytes), await readFile(filePath))).toBe(0);

        // 3. Separate outputPath succeeds with warnings and preserves original
        const safeRes = await handleMcpRequest({
          id: 63 + i * 10,
          method: 'tools/call',
          params: {
            name: 'opendocs_edit',
            arguments: { path: filePath, outputPath: copyPath, ops },
          },
        });
        const safeJson = JSON.parse(
          mcpResult<{ content: Array<{ text: string }> }>(safeRes).content[0].text,
        );
        expect(safeJson.savedPath).toBe(copyPath);
        expect(safeJson.warnings.length).toBeGreaterThan(0);
        expect(Buffer.compare(Buffer.from(beforeBytes), await readFile(filePath))).toBe(0);

        // 4. Explicit allowLossyOverwrite succeeds with backup
        const allowRes = await handleMcpRequest({
          id: 64 + i * 10,
          method: 'tools/call',
          params: {
            name: 'opendocs_edit',
            arguments: { path: filePath, allowLossyOverwrite: true, ops },
          },
        });
        const allowJson = JSON.parse(
          mcpResult<{ content: Array<{ text: string }> }>(allowRes).content[0].text,
        );
        expect(allowJson.backupPath).toContain('.opendocs-history');
        expect(allowJson.warnings.length).toBeGreaterThan(0);
      }
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  }, 15000);

  it('converts across PDF, Markdown, DOCX, XLSX, HTML via MCP opendocs_convert with Korean text support', async () => {
    const tmpDir = await mkdtemp(path.join(os.tmpdir(), 'opendocs-convert-'));
    try {
      const mdPath = path.join(tmpDir, 'plan.md');
      const mdPdfPath = path.join(tmpDir, 'plan.pdf');
      const pdfMdPath = path.join(tmpDir, 'extracted.md');
      const pdfDocxPath = path.join(tmpDir, 'extracted.docx');
      const xlsxPath = path.join(tmpDir, 'sheet.xlsx');
      const xlsxHtmlPath = path.join(tmpDir, 'sheet.html');
      const xlsxMdPath = path.join(tmpDir, 'sheet.md');

      await writeFile(mdPath, '# 분기 보고서\n\n한글 문서 변환 테스트입니다.');
      const mdToPdfRes = await handleMcpRequest({
        id: 80,
        method: 'tools/call',
        params: { name: 'opendocs_convert', arguments: { inputPath: mdPath, outputPath: mdPdfPath } },
      });
      const mdToPdfJson = JSON.parse(
        mcpResult<{ content: Array<{ text: string }> }>(mdToPdfRes).content[0].text,
      );
      expect(mdToPdfJson.toFormat).toBe('pdf');

      // Extract back from generated PDF -> Markdown & DOCX
      const pdfToMdRes = await handleMcpRequest({
        id: 81,
        method: 'tools/call',
        params: { name: 'opendocs_convert', arguments: { inputPath: mdPdfPath, outputPath: pdfMdPath } },
      });
      expect(
        JSON.parse(mcpResult<{ content: Array<{ text: string }> }>(pdfToMdRes).content[0].text).toFormat,
      ).toBe('markdown');
      const extractedMd = await readFile(pdfMdPath, 'utf8');
      expect(extractedMd).toContain('분기 보고서');

      await handleMcpRequest({
        id: 82,
        method: 'tools/call',
        params: { name: 'opendocs_convert', arguments: { inputPath: mdPdfPath, outputPath: pdfDocxPath } },
      });
      const docxReadRes = await handleMcpRequest({
        id: 83,
        method: 'tools/call',
        params: { name: 'opendocs_read', arguments: { path: pdfDocxPath } },
      });
      expect(
        JSON.parse(mcpResult<{ content: Array<{ text: string }> }>(docxReadRes).content[0].text).content,
      ).toContain('분기 보고서');

      // XLSX -> HTML & Markdown
      await handleMcpRequest({
        id: 84,
        method: 'tools/call',
        params: { name: 'opendocs_create', arguments: { outputPath: xlsxPath } },
      });
      await handleMcpRequest({
        id: 85,
        method: 'tools/call',
        params: { name: 'opendocs_convert', arguments: { inputPath: xlsxPath, outputPath: xlsxHtmlPath } },
      });
      await handleMcpRequest({
        id: 86,
        method: 'tools/call',
        params: { name: 'opendocs_convert', arguments: { inputPath: xlsxPath, outputPath: xlsxMdPath } },
      });
      expect(await readFile(xlsxHtmlPath, 'utf8')).toContain('<table');
      expect(await readFile(xlsxMdPath, 'utf8')).toContain('클라우드 서버');
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  }, 15000);
});
