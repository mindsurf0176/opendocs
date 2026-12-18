import { PDFDocument } from 'pdf-lib';
import { openDocumentFromBytes } from '../formats';
import { t } from '../i18n';
import type { DocumentFormat, OpenDocument } from '../types/document';
import { fileSha256, type SavedFileReadBack } from './fileSystem';

export interface SaveVerificationReport {
  status: 'verified' | 'warning' | 'failed';
  readBackSource: SavedFileReadBack['source'];
  byteMatched: boolean | null;
  reopenedOk: boolean;
  contentMatched: boolean;
  formattingMatched: boolean;
  warnings: string[];
  summary: string;
}

function normText(s: string): string {
  return s.normalize('NFC').replace(/\s+/g, '');
}

function stripDataUrls(html: string): string {
  return html.replace(/\bsrc\s*=\s*(?:"data:[^"]*"|'data:[^']*')/gi, 'src=""');
}

function htmlFormattingFingerprint(html: string) {
  const cleanHtml = stripDataUrls(html);
  if (typeof document === 'undefined') {
    return {
      bold: (cleanHtml.match(/<(?:strong|b)\b/gi) ?? []).length,
      italic: (cleanHtml.match(/<(?:em|i)\b/gi) ?? []).length,
      underline: (cleanHtml.match(/<u\b/gi) ?? []).length,
      tables: (cleanHtml.match(/<table\b/gi) ?? []).length,
      cells: (cleanHtml.match(/<(?:td|th)\b/gi) ?? []).length,
      headings: (cleanHtml.match(/<h[1-6]\b/gi) ?? []).length,
      images: (cleanHtml.match(/<img\b/gi) ?? []).length,
    };
  }
  const tpl = document.createElement('template');
  tpl.innerHTML = cleanHtml;
  const root = tpl.content;
  return {
    bold: root.querySelectorAll('strong, b').length,
    italic: root.querySelectorAll('em, i').length,
    underline: root.querySelectorAll('u').length,
    tables: root.querySelectorAll('table').length,
    cells: root.querySelectorAll('td, th').length,
    headings: root.querySelectorAll('h1, h2, h3, h4, h5, h6').length,
    images: root.querySelectorAll('img').length,
  };
}

function extractPlainFromHtml(html: string): string {
  const cleanHtml = stripDataUrls(html);
  if (typeof document === 'undefined') return normText(cleanHtml.replace(/<[^>]+>/g, ''));
  const tpl = document.createElement('template');
  tpl.innerHTML = cleanHtml;
  return normText(tpl.content.textContent ?? '');
}

export async function verifySavedDocument(
  expectedDoc: OpenDocument,
  writtenBytes: Uint8Array,
  readBack: SavedFileReadBack,
  actualFormat: DocumentFormat,
  preopened?: OpenDocument,
): Promise<SaveVerificationReport> {
  const warnings: string[] = [];
  let byteMatched: boolean | null = null;
  let actualBytes = writtenBytes;

  if (readBack.source !== 'unavailable') {
    if (!readBack.bytes || readBack.bytes.length !== writtenBytes.length) {
      return {
        status: 'failed',
        readBackSource: readBack.source,
        byteMatched: false,
        reopenedOk: false,
        contentMatched: false,
        formattingMatched: false,
        warnings: [t('저장된 파일 크기가 기록한 내용과 다릅니다.', 'Saved file size does not match written bytes.')],
        summary: t('저장 파일 크기 불일치 · 다시 저장하세요.', 'Saved file size mismatch · please save again.'),
      };
    }
    const [expectedHash, actualHash] = await Promise.all([
      fileSha256(writtenBytes),
      fileSha256(readBack.bytes),
    ]);
    if (expectedHash !== actualHash) {
      return {
        status: 'failed',
        readBackSource: readBack.source,
        byteMatched: false,
        reopenedOk: false,
        contentMatched: false,
        formattingMatched: false,
        warnings: [t('디스크에서 다시 읽은 파일 해시가 일치하지 않습니다.', 'Re-read file checksum mismatch.')],
        summary: t('저장 파일 무결성 검증 실패', 'Saved file checksum verification failed.'),
      };
    }
    byteMatched = true;
    actualBytes = readBack.bytes;
  }

  if (preopened === expectedDoc) {
    return {
      status: 'verified',
      readBackSource: readBack.source,
      byteMatched,
      reopenedOk: true,
      contentMatched: true,
      formattingMatched: true,
      warnings: [],
      summary: readBack.source === 'unavailable'
        ? t('메모리 재열기 검증 통과 · 내용·서식 일치', 'In-memory reopen verified · content & formatting match')
        : t('디스크 재열기 검증 통과 · 내용·서식 일치', 'Reopened from disk · content & formatting verified'),
    };
  }

  let reopened: OpenDocument;
  try {
    if (actualFormat === 'pdf') {
      const pdfDoc = await PDFDocument.load(actualBytes, { ignoreEncryption: true });
      const pages = pdfDoc.getPageCount();
      if (expectedDoc.payload.kind === 'pdf' && pages !== expectedDoc.payload.data.pages.length) {
        warnings.push(t(`PDF 쪽 수 불일치 (${expectedDoc.payload.data.pages.length} → ${pages})`,
          `PDF page count mismatch (${expectedDoc.payload.data.pages.length} → ${pages})`));
      }
      const sameFormat = expectedDoc.format === actualFormat;
      const pageCountOk = expectedDoc.payload.kind !== 'pdf' || pages === expectedDoc.payload.data.pages.length;
      return {
        status: warnings.length ? 'warning' : 'verified',
        readBackSource: readBack.source,
        byteMatched,
        reopenedOk: true,
        contentMatched: sameFormat ? pageCountOk : true,
        formattingMatched: pageCountOk,
        warnings,
        summary: warnings.length
          ? warnings[0]
          : readBack.source === 'unavailable'
            ? t('메모리 PDF 재열기 검증 통과', 'In-memory PDF reopen verified')
            : t('저장 PDF 디스크 재열기 검증 통과', 'Saved PDF reopened and verified on disk'),
      };
    }
    reopened = preopened ?? await openDocumentFromBytes(expectedDoc.name, actualBytes, { forceFormat: actualFormat });
  } catch (err) {
    return {
      status: 'failed',
      readBackSource: readBack.source,
      byteMatched,
      reopenedOk: false,
      contentMatched: false,
      formattingMatched: false,
      warnings: [err instanceof Error ? err.message : t('저장한 파일을 다시 열 수 없습니다.', 'Could not reopen saved file.')],
      summary: t('저장 후 재열기 실패 · 다른 이름으로 저장하세요.', 'Could not reopen saved file · save a copy.'),
    };
  }

  let contentMatched = true;
  let formattingMatched = true;

  if (expectedDoc.payload.kind === reopened.payload.kind) {
    const a = expectedDoc.payload;
    const b = reopened.payload;

    if (a.kind === 'text' && b.kind === 'text') {
      if (a.data.content.replace(/\r\n/g, '\n') !== b.data.content.replace(/\r\n/g, '\n')) {
        contentMatched = false;
        warnings.push(t('다시 연 텍스트 본문이 다릅니다.', 'Reopened text content differs.'));
      }
      if (actualFormat === 'json') {
        try { JSON.parse(b.data.content); }
        catch {
          formattingMatched = false;
          warnings.push(t('저장된 JSON 구문이 올바르지 않습니다.', 'Saved JSON is invalid.'));
        }
      }
    } else if (a.kind === 'rich' && b.kind === 'rich') {
      const textA = a.data.native?.paragraphs.length
        ? normText(a.data.native.paragraphs.map(p => p.text).join(''))
        : extractPlainFromHtml(a.data.html);
      const textB = b.data.native?.paragraphs.length
        ? normText(b.data.native.paragraphs.map(p => p.text).join(''))
        : extractPlainFromHtml(b.data.html);
      if (textA !== textB) {
        contentMatched = false;
        warnings.push(t('다시 연 문서 본문 내용이 일부 다릅니다.', 'Reopened document text differs.'));
      }
      if (normText(a.data.headerText ?? '') !== normText(b.data.headerText ?? '') ||
          normText(a.data.footerText ?? '') !== normText(b.data.footerText ?? '')) {
        formattingMatched = false;
        warnings.push(t('머리말 또는 꼬리말이 저장본과 다릅니다.', 'Header or footer changed after reopen.'));
      }
      const fpA = htmlFormattingFingerprint(a.data.html);
      const fpB = htmlFormattingFingerprint(b.data.html);
      if (fpA.tables !== fpB.tables || fpA.cells !== fpB.cells) {
        formattingMatched = false;
        warnings.push(t(`표 구조 차이 (${fpA.tables}표/${fpA.cells}셀 → ${fpB.tables}표/${fpB.cells}셀)`,
          `Table structure changed (${fpA.tables}/${fpA.cells} → ${fpB.tables}/${fpB.cells})`));
      }
      if (fpA.bold !== fpB.bold || fpA.italic !== fpB.italic || fpA.underline !== fpB.underline || fpA.headings !== fpB.headings) {
        formattingMatched = false;
        warnings.push(t('일부 글자 서식(굵게·기울임·밑줄·제목) 차이가 감지되었습니다.', 'Inline text formatting changed after reopen.'));
      }
    } else if (a.kind === 'spreadsheet' && b.kind === 'spreadsheet') {
      if (a.data.sheets.length !== b.data.sheets.length) {
        contentMatched = false;
        warnings.push(t(`시트 수 차이 (${a.data.sheets.length} → ${b.data.sheets.length})`,
          `Sheet count changed (${a.data.sheets.length} → ${b.data.sheets.length})`));
      } else {
        for (let i = 0; i < a.data.sheets.length; i++) {
          const sa = a.data.sheets[i], sb = b.data.sheets[i];
          if (sa.name !== sb.name) {
            formattingMatched = false;
            warnings.push(t(`시트 이름 차이: ${sa.name} → ${sb.name}`, `Sheet renamed: ${sa.name} → ${sb.name}`));
          }
          const keys = new Set([...Object.keys(sa.cells), ...Object.keys(sb.cells)]);
          for (const key of keys) {
            const ca = sa.cells[key];
            const cb = sb.cells[key];
            const ra = ca?.raw ?? '';
            const rb = cb?.raw ?? '';
            if (ra !== rb) {
              contentMatched = false;
              warnings.push(t(`${sa.name} 시트 셀 내용 차이`, `Cell value mismatch in sheet ${sa.name}`));
              break;
            }
            if (actualFormat === 'xlsx') {
              const styleKey = (s?: typeof ca.style) => JSON.stringify([s?.bold ?? false, s?.italic ?? false, s?.align ?? '', s?.color ?? '', s?.bg ?? '', s?.numFmt ?? 'general']);
              if (styleKey(ca?.style) !== styleKey(cb?.style)) {
                formattingMatched = false;
                warnings.push(t(`${sa.name} 시트 셀 서식 차이`, `Cell style mismatch in sheet ${sa.name}`));
                break;
              }
            }
          }
          if (actualFormat === 'xlsx') {
            if (JSON.stringify(sa.merges ?? []) !== JSON.stringify(sb.merges ?? [])) {
              formattingMatched = false;
              warnings.push(t(`${sa.name} 시트 병합 셀 차이`, `Merged cell mismatch in sheet ${sa.name}`));
            }
          }
        }
      }
    } else if (a.kind === 'presentation' && b.kind === 'presentation') {
      if (a.data.slides.length !== b.data.slides.length) {
        contentMatched = false;
        warnings.push(t(`슬라이드 수 차이 (${a.data.slides.length} → ${b.data.slides.length})`,
          `Slide count changed (${a.data.slides.length} → ${b.data.slides.length})`));
      } else {
        for (let i = 0; i < a.data.slides.length; i++) {
          const sa = a.data.slides[i], sb = b.data.slides[i];
          if (normText(sa.notes) !== normText(sb.notes)) {
            contentMatched = false;
            warnings.push(t(`슬라이드 ${i + 1} 발표자 노트 차이`, `Slide ${i + 1} notes mismatch`));
          }
          if (sa.elements.length !== sb.elements.length) {
            formattingMatched = false;
            warnings.push(t(`슬라이드 ${i + 1} 개체 수 차이 (${sa.elements.length} → ${sb.elements.length})`,
              `Slide ${i + 1} object count mismatch (${sa.elements.length} → ${sb.elements.length})`));
          } else {
            for (let j = 0; j < sa.elements.length; j++) {
              const ea = sa.elements[j], eb = sb.elements[j];
              if (normText(ea.text ?? '') !== normText(eb.text ?? '')) {
                contentMatched = false;
                warnings.push(t(`슬라이드 ${i + 1} 텍스트 차이`, `Slide ${i + 1} text mismatch`));
                break;
              }
              if (Math.abs(ea.x - eb.x) > 1.5 || Math.abs(ea.y - eb.y) > 1.5 || Math.abs(ea.w - eb.w) > 1.5 || Math.abs(ea.h - eb.h) > 1.5) {
                formattingMatched = false;
                warnings.push(t(`슬라이드 ${i + 1} 개체 배치 차이`, `Slide ${i + 1} object geometry mismatch`));
                break;
              }
            }
          }
        }
      }
    }
  }

  const status = !contentMatched || !formattingMatched || warnings.length ? 'warning' : 'verified';
  const summary = status === 'verified'
    ? readBack.source === 'unavailable'
      ? t('메모리 재열기 검증 통과 · 내용·서식 일치', 'In-memory reopen verified · content & formatting match')
      : t('디스크 재열기 검증 통과 · 내용·서식 일치', 'Reopened from disk · content & formatting verified')
    : warnings[0];

  return {
    status,
    readBackSource: readBack.source,
    byteMatched,
    reopenedOk: true,
    contentMatched,
    formattingMatched,
    warnings,
    summary,
  };
}
