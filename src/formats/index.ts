import type { DocumentFormat, OpenDocument } from '../types/document';
import { detectDocumentFormat, getExtension } from './registry';
import { parseTextDocument, serializeTextDocument } from './text';
import { parseDocx, serializeDocx } from './docx';
import { parseHwpx, serializeHwpx } from './hwpx';
import { parseLegacyHwp } from './hwp';
import {
  parseDelimitedText,
  parseLegacySpreadsheet,
  parseXlsx,
  serializeCsv,
  serializeXlsx,
} from './spreadsheet';
import { parsePptx, serializePptx } from './pptx';
import { createBlankPdfBytes, parsePdf, serializePdf } from './pdf';
import { createRichBaseline, prepareOriginal } from './richInPlaceDiff';

export function makeDocId(): string {
  return `doc-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

export async function openDocumentFromBytes(
  name: string,
  bytes: Uint8Array,
  options?: { id?: string; nativeHandle?: unknown; nativePath?: string; forceFormat?: DocumentFormat; layoutLocked?: boolean },
): Promise<OpenDocument> {
  const format = options?.forceFormat ?? (await detectDocumentFormat(name, bytes));
  if (['docx', 'xlsx', 'pptx', 'hwpx', 'hwp', 'xls'].includes(format)) {
    if (!bytes.length) throw Error(format.toUpperCase() + ' 파일이 비어 있습니다. 원본을 다시 받아 주세요.');
    try {
      return await openDetectedDocument(name, bytes, format, options);
    } catch (error) {
      if (error instanceof Error && /[가-힣]/.test(error.message)) throw error;
      throw Error(format.toUpperCase() + ' 문서를 읽지 못했습니다. 파일이 손상되었거나 암호로 보호되어 있는지 확인하고 원본 앱에서 다시 저장해 주세요.', { cause: error });
    }
  }
  return openDetectedDocument(name, bytes, format, options);
}

async function openDetectedDocument(name: string, bytes: Uint8Array, format: DocumentFormat,
  options: Parameters<typeof openDocumentFromBytes>[2]): Promise<OpenDocument> {
  const id = options?.id ?? makeDocId();
  const layoutLocked = options?.layoutLocked ?? true;

  if (
    format === 'markdown' ||
    format === 'text' ||
    format === 'code' ||
    format === 'json' ||
    format === 'yaml'
  ) {
    return {
      id,
      name,
      format,
      payload: { kind: 'text', data: parseTextDocument(name, bytes, format) },
      dirty: false,
      updatedAt: Date.now(),
      fileSize: bytes.byteLength,
      nativeHandle: options?.nativeHandle,
      nativePath: options?.nativePath,
    };
  }

  if (format === 'docx') {
    const parsed = await parseDocx(bytes);
    const data = { ...parsed, layoutLocked, originalBaseline: createRichBaseline(parsed) };
    return {
      id,
      name,
      format,
      payload: { kind: 'rich', data },
      dirty: false,
      updatedAt: Date.now(),
      fileSize: bytes.byteLength,
      nativeHandle: options?.nativeHandle,
      nativePath: options?.nativePath,
      protectOriginalOverwrite: Boolean(
        (options?.nativeHandle || options?.nativePath) && (data.preservedFeatures?.length ?? 0) > 0,
      ),
    };
  }

  if (format === 'hwpx') {
    const parsed = await parseHwpx(bytes);
    const data = { ...parsed, layoutLocked, originalBaseline: createRichBaseline(parsed) };
    return {
      id,
      name,
      format,
      payload: { kind: 'rich', data },
      dirty: false,
      updatedAt: Date.now(),
      fileSize: bytes.byteLength,
      nativeHandle: options?.nativeHandle,
      nativePath: options?.nativePath,
      protectOriginalOverwrite: Boolean(
        (options?.nativeHandle || options?.nativePath) && (data.preservedFeatures?.length ?? 0) > 0,
      ),
    };
  }

  if (format === 'hwp') {
    let parsed;
    try {
      const { parseNativeHwp } = await import('./nativeHwp');
      parsed = await parseNativeHwp(bytes);
    } catch {
      parsed = parseLegacyHwp(bytes);
      parsed.warnings = ['HWP 원본을 편집할 수 없어 읽기 전용으로 열었습니다.'];
    }
    return {
      id,
      name,
      format,
      payload: {
        kind: 'rich',
        data: { ...parsed, layoutLocked, originalBaseline: createRichBaseline(parsed) },
      },
      dirty: false,
      updatedAt: Date.now(),
      fileSize: bytes.byteLength,
      nativeHandle: options?.nativeHandle,
      nativePath: options?.nativePath,
    };
  }

  if (format === 'xlsx') {
    return {
      id,
      name,
      format,
      payload: { kind: 'spreadsheet', data: { ...await parseXlsx(bytes), layoutLocked } },
      dirty: false,
      updatedAt: Date.now(),
      fileSize: bytes.byteLength,
      nativeHandle: options?.nativeHandle,
      nativePath: options?.nativePath,
    };
  }

  if (format === 'xls') {
    return {
      id,
      name,
      format,
      payload: { kind: 'spreadsheet', data: await parseLegacySpreadsheet(bytes) },
      dirty: false,
      updatedAt: Date.now(),
      fileSize: bytes.byteLength,
      nativeHandle: options?.nativeHandle,
      nativePath: options?.nativePath,
    };
  }

  if (format === 'csv') {
    const ext = getExtension(name);
    const delimiter = ext === 'tsv' ? '\t' : ',';
    return {
      id,
      name,
      format,
      payload: { kind: 'spreadsheet', data: parseDelimitedText(bytes, delimiter) },
      dirty: false,
      updatedAt: Date.now(),
      fileSize: bytes.byteLength,
      nativeHandle: options?.nativeHandle,
      nativePath: options?.nativePath,
    };
  }

  if (format === 'pptx') {
    const data = { ...await parsePptx(bytes), layoutLocked };
    return {
      id,
      name,
      format,
      payload: { kind: 'presentation', data },
      dirty: false,
      updatedAt: Date.now(),
      fileSize: bytes.byteLength,
      nativeHandle: options?.nativeHandle,
      nativePath: options?.nativePath,
      protectOriginalOverwrite: Boolean(
        (options?.nativeHandle || options?.nativePath) && (data.preservedFeatures?.length ?? 0) > 0,
      ),
    };
  }

  if (format === 'pdf') {
    return {
      id,
      name,
      format,
      payload: { kind: 'pdf', data: { ...await parsePdf(bytes), layoutLocked } },
      dirty: false,
      updatedAt: Date.now(),
      fileSize: bytes.byteLength,
      nativeHandle: options?.nativeHandle,
      nativePath: options?.nativePath,
    };
  }

  // Safe fallback
  return {
    id,
    name,
    format: 'text',
    payload: { kind: 'text', data: parseTextDocument(name, bytes, 'text') },
    dirty: false,
    updatedAt: Date.now(),
    fileSize: bytes.byteLength,
    nativeHandle: options?.nativeHandle,
    nativePath: options?.nativePath,
  };
}

export async function serializeDocumentToBytes(
  doc: OpenDocument,
  targetFormat?: DocumentFormat,
  options?: { unicodeFontBytes?: Uint8Array; allowRebuild?: boolean; onFit?: (note:string)=>void },
): Promise<{ bytes: Uint8Array; actualFormat: DocumentFormat }> {
  const fmt = targetFormat ?? doc.format;

  if (doc.payload.kind === 'text') {
    return { bytes: serializeTextDocument(doc.payload.data), actualFormat: fmt };
  }

  if (doc.payload.kind === 'rich') {
    const data = doc.payload.data;
    const format = fmt;
    const original = data.originalBytes;
    const same = format === data.originalFormat;
    const hfOpts = {headerText:data.headerText, footerText:data.footerText};
    if (same && original && data.originalBaseline) {
      const patched = await prepareOriginal(data);
      if (patched) {
        if (patched.fitNote) options?.onFit?.(patched.fitNote);
        return {bytes:patched.bytes, actualFormat:format};
      }
    }
    if (format === 'hwp') {
      throw Error('HWP 원본을 안전하게 수정할 수 없습니다. 변경을 취소하거나 별도로 내보내세요.');
    }
    if (same && data.originalBytes && (original || doc.dirty) && !options?.allowRebuild) {
      throw new Error('이 편집은 원본 서식을 유지해 저장할 수 없습니다. 변환 사본으로 저장하세요.');
    }
    if (format === 'hwpx') return {bytes:await serializeHwpx(data.html, hfOpts), actualFormat:'hwpx'};
    if (fmt === 'markdown' || fmt === 'text') {
      const tmp = new DOMParser().parseFromString(doc.payload.data.html, 'text/html');
      const plain = tmp.body.textContent ?? '';
      return { bytes: new TextEncoder().encode(plain), actualFormat: fmt };
    }
    return { bytes: await serializeDocx(doc.payload.data.html, hfOpts), actualFormat: 'docx' };
  }

  if (doc.payload.kind === 'spreadsheet') {
    if (fmt === 'xls' && !options?.allowRebuild) {
      throw Error('XLS·ODS는 원본 저장을 지원하지 않습니다. XLSX 변환 사본을 별도로 저장하세요.');
    }
    if (fmt === 'csv') {
      return { bytes: serializeCsv(doc.payload.data), actualFormat: 'csv' };
    }
    return { bytes: await serializeXlsx(doc.payload.data, {allowRebuild:options?.allowRebuild,onFit:options?.onFit}), actualFormat: 'xlsx' };
  }

  if (doc.payload.kind === 'presentation') {
    return { bytes: await serializePptx(doc.payload.data, {allowRebuild:options?.allowRebuild,onFit:options?.onFit}), actualFormat: 'pptx' };
  }

  if (doc.payload.kind === 'pdf') {
    return {
      bytes: await serializePdf(doc.payload.data, {
        unicodeFontBytes: options?.unicodeFontBytes,
      }),
      actualFormat: 'pdf',
    };
  }

  throw new Error(`지원하지 않는 저장 포맷입니다: ${fmt}`);
}

export type SampleTemplateKey =
  | 'markdown'
  | 'docx'
  | 'hwpx'
  | 'xlsx'
  | 'csv'
  | 'pptx'
  | 'pdf'
  | 'json'
  | 'text';

export async function createSampleDocument(kind: SampleTemplateKey): Promise<OpenDocument> {
  if (kind === 'markdown') {
    const content = `# OpenDocs 제품 기획안

모든 종류의 문서를 **단일 워크스페이스**에서 열고 편집하기 위한 크로스플랫폼 문서 도구입니다.

## 지원 포맷
- **문서**: DOCX, HWPX, HWP(원본 직접 편집)
- **스프레드시트**: XLSX, XLS, CSV, TSV (수식 자동 계산)
- **프레젠테이션**: PPTX 슬라이드 편집 및 발표 모드
- **PDF**: 열람, 텍스트/하이라이트/펜 주석, 페이지 회전·재정렬·병합
- **개발·텍스트**: Markdown, JSON, YAML, 소스 코드

## 단축키
- \`Cmd/Ctrl + S\`: 현재 문서 저장
- \`Cmd/Ctrl + O\`: 로컬 파일 열기
`;
    const bytes = new TextEncoder().encode(content);
    return openDocumentFromBytes('제품-기획안.md', bytes, { layoutLocked: false, forceFormat: 'markdown' });
  }

  if (kind === 'text') {
    const content = `회의 메모 — 2026-12-08

1. 모든 문서 포맷을 단일 앱에서 오프라인 편집
2. 한글(.hwpx / .hwp), MS Office(.docx/.xlsx/.pptx), PDF, Markdown, 코드 지원
3. 모바일과 데스크톱에서 동일한 문서 경험 제공
`;
    const bytes = new TextEncoder().encode(content);
    return openDocumentFromBytes('회의-메모.txt', bytes, { layoutLocked: false, forceFormat: 'text' });
  }

  if (kind === 'csv') {
    const content = `지역,제품,판매량,매출(만원)
서울,OpenDocs Pro,142,2840
부산,OpenDocs Pro,68,1360
대전,OpenDocs Team,45,2250
제주,OpenDocs Pro,31,620
`;
    const bytes = new TextEncoder().encode(content);
    return openDocumentFromBytes('지역별-판매현황.csv', bytes, { layoutLocked: false, forceFormat: 'csv' });
  }

  if (kind === 'json') {
    const content = JSON.stringify(
      {
        app: 'OpenDocs',
        version: '0.2.1',
        platforms: ['web', 'macos', 'windows', 'linux', 'ios', 'android'],
        formats: ['md', 'txt', 'json', 'yaml', 'docx', 'hwpx', 'hwp', 'xlsx', 'csv', 'pptx', 'pdf'],
        offlineFirst: true,
      },
      null,
      2,
    );
    const bytes = new TextEncoder().encode(content);
    return openDocumentFromBytes('opendocs-config.json', bytes, { layoutLocked: false, forceFormat: 'json' });
  }

  if (kind === 'docx') {
    const html = `
      <h1>2026년 4분기 프로젝트 보고서</h1>
      <p>본 문서는 <strong>OpenDocs</strong>에서 생성된 표준 <em>OOXML(.docx)</em> 문서입니다. Word, LibreOffice, Pages와 호환됩니다.</p>
      <h2>주요 추진 현황</h2>
      <ul>
        <li><p>크로스플랫폼(데스크톱·모바일·웹) 통합 편집기 코어 구축</p></li>
        <li><p>DOCX · HWPX · XLSX · PPTX · PDF 오프라인 라운드트립 엔진 구현</p></li>
      </ul>
      <h2>마일스톤 요약</h2>
      <table>
        <tbody>
          <tr><th>단계</th><th>내용</th><th>상태</th></tr>
          <tr><td>1단계</td><td>포맷 감지 및 로컬 파서 구현</td><td>완료</td></tr>
          <tr><td>2단계</td><td>전용 편집기 UI 및 모바일 대응</td><td>진행 중</td></tr>
        </tbody>
      </table>
    `;
    const bytes = await serializeDocx(html, {
      headerText: 'OpenDocs 내부 보고서',
      footerText: '2026 Q4 · 대외비',
    });
    return openDocumentFromBytes('프로젝트-보고서.docx', bytes, { layoutLocked: false, forceFormat: 'docx' });
  }

  if (kind === 'hwpx') {
    const html = `
      <h1 style="text-align: center">업무 협조 요청서</h1>
      <p>표준 한글 문서 포맷(<strong>KS X 6101 OWPML .hwpx</strong>)을 브라우저와 모바일에서도 별도 뷰어 없이 직접 읽고 편집할 수 있습니다.</p>
      <h2>요청 사항</h2>
      <p>1. 프로젝트 산출물 포맷을 표준 HWPX 및 DOCX로 통일합니다.</p>
      <p>2. 수정 완료 후 상단 <strong>저장</strong> 버튼으로 즉시 .hwpx 파일을 내려받거나 덮어쓸 수 있습니다.</p>
      <table>
        <tbody>
          <tr><th>항목</th><th>담당 부서</th><th>비고</th></tr>
          <tr><td>문서 엔진 검토</td><td>플랫폼 개발팀</td><td>한컴오피스 호환 확인</td></tr>
          <tr><td>모바일 UX 테스트</td><td>디자인팀</td><td>iOS / Android 대응</td></tr>
          <tr><td colspan="2"><strong>종합 검토 완료 목표</strong></td><td>2026년 12월 말</td></tr>
        </tbody>
      </table>
    `;
    const bytes = await serializeHwpx(html, {
      headerText: '업무 협조 요청서 (HWPX)',
      footerText: 'OpenDocs 표준 문서',
    });
    return openDocumentFromBytes('업무-협조-요청서.hwpx', bytes, { layoutLocked: false, forceFormat: 'hwpx' });
  }

  if (kind === 'xlsx') {
    const bytes = await serializeXlsx({
      activeSheetIndex: 0,
      sheets: [
        {
          id: 'sheet-1',
          name: '월별 예산',
          rowCount: 30,
          colCount: 12,
          cells: {
            '0:0': { raw: '항목', style: { bold: true, bg: '#F1F5F9' } },
            '0:1': { raw: '수량', style: { bold: true, bg: '#F1F5F9', align: 'right' } },
            '0:2': { raw: '단가(원)', style: { bold: true, bg: '#F1F5F9', align: 'right' } },
            '0:3': { raw: '합계(수식)', style: { bold: true, bg: '#F1F5F9', align: 'right' } },
            '1:0': { raw: '클라우드 서버' },
            '1:1': { raw: '3', style: { align: 'right' } },
            '1:2': { raw: '120000', style: { align: 'right' } },
            '1:3': { raw: '=B2*C2', style: { align: 'right' } },
            '2:0': { raw: '디자인 라이선스' },
            '2:1': { raw: '5', style: { align: 'right' } },
            '2:2': { raw: '24000', style: { align: 'right' } },
            '2:3': { raw: '=B3*C3', style: { align: 'right' } },
            '3:0': { raw: '테스트 기기' },
            '3:1': { raw: '2', style: { align: 'right' } },
            '3:2': { raw: '450000', style: { align: 'right' } },
            '3:3': { raw: '=B4*C4', style: { align: 'right' } },
            '4:0': { raw: '총합계', style: { bold: true, bg: '#EFF6FF' } },
            '4:1': { raw: '=SUM(B2:B4)', style: { bold: true, bg: '#EFF6FF', align: 'right' } },
            '4:2': { raw: '=AVERAGE(C2:C4)', style: { bold: true, bg: '#EFF6FF', align: 'right' } },
            '4:3': { raw: '=SUM(D2:D4)', style: { bold: true, bg: '#EFF6FF', align: 'right' } },
          },
        },
        {
          id: 'sheet-2',
          name: '팀원 목록',
          rowCount: 25,
          colCount: 10,
          cells: {
            '0:0': { raw: '이름', style: { bold: true, bg: '#F1F5F9' } },
            '0:1': { raw: '역할', style: { bold: true, bg: '#F1F5F9' } },
            '1:0': { raw: '김민서' },
            '1:1': { raw: '제품 총괄' },
            '2:0': { raw: '이준호' },
            '2:1': { raw: '문서 엔진' },
          },
        },
      ],
    });
    return openDocumentFromBytes('예산-관리표.xlsx', bytes, { layoutLocked: false, forceFormat: 'xlsx' });
  }

  if (kind === 'pptx') {
    const bytes = await serializePptx({
      aspectRatio: '16:9',
      activeSlideIndex: 0,
      slides: [
        {
          id: 'slide-1',
          background: '#FFFFFF',
          elements: [
            {
              id: 'el-1',
              type: 'shape',
              x: 0,
              y: 0,
              w: 100,
              h: 8,
              fill: '#1D4ED8',
              shapeKind: 'rect',
            },
            {
              id: 'el-2',
              type: 'text',
              x: 8,
              y: 26,
              w: 84,
              h: 20,
              text: 'OpenDocs 통합 문서 플랫폼',
              fontSize: 36,
              bold: true,
              align: 'left',
              color: '#0F172A',
            },
            {
              id: 'el-3',
              type: 'text',
              x: 8,
              y: 48,
              w: 76,
              h: 18,
              text: 'DOCX · HWPX · XLSX · PPTX · PDF · Markdown을 하나의 앱에서 편집합니다.',
              fontSize: 18,
              align: 'left',
              color: '#475569',
            },
          ],
          notes: '첫 번째 표지 슬라이드입니다. 클릭해서 텍스트를 바로 수정하거나 요소를 드래그해 보세요.',
        },
        {
          id: 'slide-2',
          background: '#F8FAFC',
          elements: [
            {
              id: 'el-4',
              type: 'text',
              x: 8,
              y: 12,
              w: 84,
              h: 14,
              text: '핵심 아키텍처',
              fontSize: 28,
              bold: true,
              align: 'left',
              color: '#0F172A',
            },
            {
              id: 'el-5',
              type: 'text',
              x: 8,
              y: 32,
              w: 84,
              h: 46,
              text: '• 오프라인 클라이언트 파서로 외부 서버 업로드 없이 로컬 처리\n• 포맷별 전용 편집기로 문서·표·슬라이드·PDF 특성 보존\n• Web · Desktop(Tauri) · Mobile(iOS/Android) 단일 코드베이스',
              fontSize: 18,
              align: 'left',
              color: '#334155',
            },
          ],
          notes: '아키텍처 핵심 포인트 3가지를 설명합니다.',
        },
      ],
    });
    return openDocumentFromBytes('제품-소개서.pptx', bytes, { layoutLocked: false, forceFormat: 'pptx' });
  }

  // pdf
  const pdfBytes = await createBlankPdfBytes('OpenDocs Sample PDF');
  return openDocumentFromBytes('검토용-문서.pdf', pdfBytes, { layoutLocked: false, forceFormat: 'pdf' });
}
