import { t } from '../i18n';
import type { OpenDocument, DocumentPayload } from '../types/document';
import { readWorkspaceDoc, type RecentDoc } from './storage';

function valid(payload: DocumentPayload, doc: OpenDocument) {
  if (doc.payload.kind !== payload.kind) return false;
  switch (payload.kind) {
    case 'rich': {
      const { html, native, originalFormat, warnings } = payload.data;
      return typeof html === 'string' && originalFormat === doc.format && Array.isArray(warnings) &&
        (!native || (Array.isArray(native.paragraphs) && Array.isArray(native.commands) &&
          native.paragraphs.every(p => typeof p.text === 'string' && typeof p.id === 'string')));
    }
    case 'spreadsheet':
      return Array.isArray(payload.data.sheets) && !!payload.data.sheets[payload.data.activeSheetIndex] &&
        payload.data.sheets.every(s => Number.isSafeInteger(s.rowCount) && Number.isSafeInteger(s.colCount) &&
          typeof s.name === 'string' && Object.values(s.cells).every(c => typeof c.raw === 'string'));
    case 'presentation':
      return Array.isArray(payload.data.slides) && !!payload.data.slides[payload.data.activeSlideIndex] &&
        payload.data.slides.every(s => Array.isArray(s.elements) && typeof s.notes === 'string');
    case 'pdf':
      return payload.data.sourceBytes instanceof Uint8Array && Array.isArray(payload.data.pages) &&
        payload.data.pages.length > 0 && Array.isArray(payload.data.annotations) &&
        payload.data.pages.every(p => Number.isSafeInteger(p.sourceIndex) && p.sourceIndex >= -1);
    case 'text': return typeof payload.data.content === 'string' && typeof payload.data.language === 'string';
  }
}

// Always parse the actual baseline first. A rejected export must still be editable.
export async function recoverDocument(item: RecentDoc, version?: number) {
  const row = await readWorkspaceDoc(item.id, version);
  const expected = version === undefined ? item : item.versions.find(v => v.version === version);
  const invalid = () => new Error(t('복원할 문서를 확인하지 못했습니다. 다른 버전을 선택하세요.', 'Cannot verify this document. Choose another version.'));
  if (!expected || (row.version !== undefined && row.version !== expected.version) ||
      row.updatedAt !== expected.updatedAt || row.format !== expected.format || row.name !== expected.name ||
      row.fileSize !== expected.fileSize || row.draft !== expected.draft) throw invalid();
  const source = row.source ?? row.bytes;
  const { detectDocumentFormat, FORMAT_REGISTRY } = await import('../formats/registry');
  const format = row.format;
  const kind = FORMAT_REGISTRY[format]?.editorKind;
  const detected = await detectDocumentFormat(row.name, source);
  if (!kind || (format !== detected && !(kind === 'text' && FORMAT_REGISTRY[detected]?.editorKind === 'text')) ||
      (['docx', 'pptx', 'xlsx', 'hwpx'].includes(format) && (source[0] !== 80 || source[1] !== 75)) ||
      (format === 'pdf' && !new TextDecoder().decode(source.subarray(0, 1024)).includes('%PDF-')) ||
      (format === 'hwp' && (source[0] !== 208 || source[1] !== 207))) throw invalid();
  const { openDocumentFromBytes } = await import('../formats');
  const copy = version !== undefined;
  const doc = await openDocumentFromBytes(copy ? t('복원본-', 'Recovered-') + row.name : row.name, source.slice(), {
    id: copy ? undefined : item.id, forceFormat: format, layoutLocked: row.layoutLocked,
  });
  if (doc.payload.kind !== kind) throw invalid();
  if (row.edits) {
    if (!valid(row.edits, doc)) throw invalid();
    doc.payload = row.edits;
  }
  doc.dirty = copy || !!row.draft;
  return { doc, source, convertedHangulCopy: row.convertedHangulCopy, version: copy ? 0 : item.version };
}

