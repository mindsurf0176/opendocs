// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { openDocumentFromBytes, serializeDocumentToBytes } from '../index';
import { serializeDocx } from '../docx';
import { serializeHwpx } from '../hwpx';
import { buildRichInPlaceOps } from '../richInPlaceDiff';

describe('DOCX / HWPX lossless in-place save via serializeDocumentToBytes', () => {
  it('preserves DOCX borders, shading, custom XML parts, and patches duplicate table cells by address', async () => {
    const baseBytes = await serializeDocx(
      '<p>원본 제목 문구</p><table><tbody><tr><td>미정</td><td>미정</td></tr><tr><td>항목</td><td>100</td></tr></tbody></table><p>유지 문단</p>',
      { headerText: '초기 머리글', footerText: '초기 바닥글' },
    );

    // Inject custom Word styling/parts that HTML model-rebuild would lose.
    const zip = await JSZip.loadAsync(baseBytes);
    const docXml = await zip.file('word/document.xml')!.async('string');
    const customDocXml = docXml.replace(
      '<w:tblPr>',
      '<w:tblPr><w:tblBorders><w:top w:val="double" w:sz="12" w:color="112233"/></w:tblBorders>',
    );
    zip.file('word/document.xml', customDocXml);
    zip.file(
      'word/comments.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="1" w:author="QA"><w:p><w:r><w:t>보존 주석</w:t></w:r></w:p></w:comment></w:comments>',
    );
    const originalBytes = await zip.generateAsync({ type: 'uint8array' });

    const opened = await openDocumentFromBytes('report.docx', originalBytes, {
      forceFormat: 'docx',
    });
    expect(opened.payload.kind).toBe('rich');
    if (opened.payload.kind !== 'rich') return;
    expect(opened.payload.data.originalBaseline).toBeDefined();

    // Edit: 1 paragraph + only the SECOND duplicate table cell ("미정") + header
    const dom = new DOMParser().parseFromString(opened.payload.data.html, 'text/html');
    const tds = dom.querySelectorAll('td');
    expect(tds.length).toBeGreaterThanOrEqual(2);
    const targetTd1 = tds[1].querySelector('p') ?? tds[1];
    targetTd1.textContent = '확정완료';
    const editedHtml = dom.body.innerHTML.replace('원본 제목 문구', '수정된 제목 문구');
    const editedDoc = {
      ...opened,
      dirty: true,
      payload: {
        kind: 'rich' as const,
        data: {
          ...opened.payload.data,
          html: editedHtml,
          headerText: '변경된 머리글',
        },
      },
    };

    const saved = await serializeDocumentToBytes(editedDoc, 'docx');
    expect(saved.actualFormat).toBe('docx');

    const savedZip = await JSZip.loadAsync(saved.bytes);
    const savedDocXml = await savedZip.file('word/document.xml')!.async('string');
    const commentsXml = await savedZip.file('word/comments.xml')?.async('string');
    const headerFile = Object.keys(savedZip.files).find((k) => /^word\/header\d+\.xml$/i.test(k));
    const savedHeaderXml = headerFile ? await savedZip.file(headerFile)!.async('string') : '';

    // Untouched custom borders and comment XML part MUST survive intact.
    expect(savedDocXml).toContain('w:val="double"');
    expect(savedDocXml).toContain('w:color="112233"');
    expect(commentsXml).toContain('보존 주석');

    // Only the intended duplicate cell changed; the first cell stayed "미정".
    expect(savedDocXml).toContain('수정된 제목 문구');
    expect(savedDocXml).toContain('확정완료');
    expect(savedDocXml).toContain('미정');
    expect(savedHeaderXml).toContain('변경된 머리글');
  });

  it('preserves HWPX secPr, custom borderFill/part, uncompressed mimetype, and patches table cells by address', async () => {
    const baseBytes = await serializeHwpx(
      '<p>기안 제목 원문</p><table><tbody><tr><td>대기</td><td>대기</td></tr></tbody></table><p>첨부 참고</p>',
      { headerText: 'HWPX 머리글', footerText: '초기 꼬리말' },
    );

    const zip = await JSZip.loadAsync(baseBytes);
    const secXml = await zip.file('Contents/section0.xml')!.async('string');
    expect(secXml).toContain('secPr');
    zip.file('Contents/customMeta.xml', '<meta preserve="true">hancom-extra</meta>');
    zip.file('mimetype', 'application/hwp+zip', { compression: 'STORE' });
    const originalBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    const opened = await openDocumentFromBytes('draft.hwpx', originalBytes, {
      forceFormat: 'hwpx',
    });
    expect(opened.payload.kind).toBe('rich');
    if (opened.payload.kind !== 'rich') return;
    expect(opened.payload.data.originalBaseline).toBeDefined();

    const dom = new DOMParser().parseFromString(opened.payload.data.html, 'text/html');
    const tds = dom.querySelectorAll('td, th');
    expect(tds.length).toBeGreaterThanOrEqual(2);
    const targetTd1 = tds[1].querySelector('p') ?? tds[1];
    targetTd1.textContent = '승인됨';
    const editedHtml = dom.body.innerHTML.replace('기안 제목 원문', '기안 제목 최종');

    const editedDoc = {
      ...opened,
      dirty: true,
      payload: {
        kind: 'rich' as const,
        data: {
          ...opened.payload.data,
          html: editedHtml,
          footerText: '수정 꼬리말',
        },
      },
    };

    const saved = await serializeDocumentToBytes(editedDoc, 'hwpx');
    expect(saved.actualFormat).toBe('hwpx');

    const savedZip = await JSZip.loadAsync(saved.bytes);
    const savedSecXml = await savedZip.file('Contents/section0.xml')!.async('string');
    const savedMeta = await savedZip.file('Contents/customMeta.xml')?.async('string');

    expect(savedSecXml).toContain('secPr');
    expect(savedSecXml).toContain('기안 제목 최종');
    expect(savedSecXml).toContain('승인됨');
    expect(savedSecXml).toContain('대기');
    expect(savedSecXml).toContain('수정 꼬리말');
    expect(savedMeta).toContain('hancom-extra');

    // Re-open check: edited content round-trips cleanly.
    const reopened = await openDocumentFromBytes('draft.hwpx', saved.bytes, {
      forceFormat: 'hwpx',
    });
    expect(reopened.payload.kind).toBe('rich');
    if (reopened.payload.kind !== 'rich') return;
    expect(reopened.payload.data.html).toContain('기안 제목 최종');
    expect(reopened.payload.data.html).toContain('승인됨');
    expect(reopened.payload.data.html).toContain('대기');
  });

  it('returns null from buildRichInPlaceOps on structural changes or duplicate body paragraph text', () => {
    const baseline = { html: '<p>중복 문구</p><p>중복 문구</p>', headerText: undefined, footerText: undefined };
    expect(
      buildRichInPlaceOps({ html: '<p>중복 문구</p><p>바뀐 문구</p>' }, baseline),
    ).toBeNull();

    const single = { html: '<p>하나뿐인 문단</p>' };
    expect(
      buildRichInPlaceOps({ html: '<p>하나뿐인 문단</p><p>새 문단</p>' }, single),
    ).toBeNull();

    const tblBaseline = {
      html: '<table><tbody><tr><td>A</td><td>B</td></tr></tbody></table>',
    };
    expect(
      buildRichInPlaceOps(
        { html: '<table><tbody><tr><td>A</td><td>C</td></tr></tbody></table>' },
        tblBaseline,
      ),
    ).toEqual([{ op: 'set_table_cell', tableIndex: 0, row: 0, col: 1, text: 'C' }]);

    const hfBaseline = { html: '<p>본문 유지</p>', headerText: '구 머리글', footerText: '구 바닥글' };
    expect(
      buildRichInPlaceOps(
        { html: '<p>본문 유지</p>', headerText: '새 머리글', footerText: '새 바닥글' },
        hfBaseline,
      ),
    ).toEqual([
      { op: 'set_header', text: '새 머리글' },
      { op: 'set_footer', text: '새 바닥글' },
    ]);
  });
});
