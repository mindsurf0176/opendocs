import { describe, expect, it } from 'vitest';
import { openDocumentFromBytes } from '../../formats';
import { serializeDocx } from '../../formats/docx';
import { serializeXlsx } from '../../formats/spreadsheet';
import { verifySavedDocument } from '../saveVerification';

describe('save read-back & reopen verification', () => {
  it('verifies reopened DOCX content and formatting when disk bytes match', async () => {
    const bytes = await serializeDocx('<h1>제목</h1><p><strong>중요</strong> 본문 내용</p>');
    const doc = await openDocumentFromBytes('report.docx', bytes);
    const report = await verifySavedDocument(doc, bytes, { source: 'disk', bytes: Uint8Array.from(bytes) }, 'docx');
    expect(report.status).toBe('verified');
    expect(report.byteMatched).toBe(true);
    expect(report.reopenedOk).toBe(true);
    expect(report.contentMatched).toBe(true);
    expect(report.formattingMatched).toBe(true);
  });

  it('flags checksum mismatch when read-back bytes differ from written bytes', async () => {
    const bytes = await serializeDocx('<p>원본</p>');
    const doc = await openDocumentFromBytes('report.docx', bytes);
    const corrupted = Uint8Array.from(bytes);
    corrupted[corrupted.length - 1] ^= 0xff;
    const report = await verifySavedDocument(doc, bytes, { source: 'disk', bytes: corrupted }, 'docx');
    expect(report.status).toBe('failed');
    expect(report.byteMatched).toBe(false);
    expect(report.reopenedOk).toBe(false);
  });

  it('verifies reopened XLSX values and styles and detects missing read-back cleanly', async () => {
    const bytes = await serializeXlsx({
      activeSheetIndex: 0,
      sheets: [{
        id: 's1',
        name: 'Sheet1',
        rowCount: 4,
        colCount: 4,
        cells: { '0:0': { raw: '합계', style: { bold: true, align: 'center' } }, '0:1': { raw: '=10+20' } },
      }],
    });
    const doc = await openDocumentFromBytes('budget.xlsx', bytes);
    const report = await verifySavedDocument(doc, bytes, { source: 'unavailable' }, 'xlsx');
    expect(report.status).toBe('verified');
    expect(report.readBackSource).toBe('unavailable');
    expect(report.byteMatched).toBeNull();
    expect(report.reopenedOk).toBe(true);
    expect(report.contentMatched).toBe(true);
    expect(report.formattingMatched).toBe(true);
  });

  it('still fails on disk checksum mismatch even when preopened matches expectedDoc', async () => {
    const bytes = await serializeDocx('<p>원본</p>');
    const doc = await openDocumentFromBytes('report.docx', bytes);
    const corrupted = Uint8Array.from(bytes);
    corrupted[corrupted.length - 1] ^= 0xff;
    const report = await verifySavedDocument(doc, bytes, { source: 'disk', bytes: corrupted }, 'docx', doc);
    expect(report.status).toBe('failed');
    expect(report.byteMatched).toBe(false);
    expect(report.reopenedOk).toBe(false);
  });

  it('verifies preopened doc without re-parsing and strips large data URLs during HTML fingerprinting', async () => {
    const bytes = await serializeDocx('<p>원본</p>');
    const doc = await openDocumentFromBytes('report.docx', bytes);
    const unchangedReport = await verifySavedDocument(doc, bytes, { source: 'disk', bytes: Uint8Array.from(bytes) }, 'docx', doc);
    expect(unchangedReport.status).toBe('verified');
    expect(unchangedReport.reopenedOk).toBe(true);

    const largeBase64 = 'A'.repeat(64 * 1024);
    const imgDocA = {
      ...doc,
      payload: {
        kind: 'rich' as const,
        data: {
          html: `<h1>제목</h1><p><strong>중요</strong> 본문</p><img src="data:image/png;base64,${largeBase64}">`,
          warnings: [],
          originalFormat: 'docx' as const,
        },
      },
    };
    const imgDocB = {
      ...doc,
      payload: {
        kind: 'rich' as const,
        data: {
          html: `<h1>제목</h1><p><strong>중요</strong> 본문</p><img src='data:image/png;base64,${largeBase64}'>`,
          warnings: [],
          originalFormat: 'docx' as const,
        },
      },
    };
    const preopenedReport = await verifySavedDocument(imgDocA, bytes, { source: 'unavailable' }, 'docx', imgDocB);
    expect(preopenedReport.status).toBe('verified');
    expect(preopenedReport.contentMatched).toBe(true);
    expect(preopenedReport.formattingMatched).toBe(true);
  });
});
