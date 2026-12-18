import type { OpenDocument } from '../types/document';
import type { OfficeLayoutFormat } from './officeLayout';
import { getExtension } from '../formats/registry';

export type FixedPrintSource = { format: OfficeLayoutFormat | 'hwp' | 'hwpx' | 'pdf'; bytes: Uint8Array }
  | { format: 'xlsx' | 'ods'; bytes: Uint8Array; activeSheet?: string };

export function getOriginalPrintSource(doc: OpenDocument): FixedPrintSource | undefined {
  if (doc.payload.kind === 'rich') {
    const { originalFormat, originalBytes } = doc.payload.data;
    if (doc.format === originalFormat && originalBytes) return { format: originalFormat, bytes: originalBytes };
  }
  if (doc.format === 'pptx' && doc.payload.kind === 'presentation' && doc.payload.data.originalBytes) {
    return { format: 'pptx', bytes: doc.payload.data.originalBytes };
  }
  if (doc.payload.kind === 'spreadsheet' && doc.payload.data.originalBytes) {
    const format = doc.format === 'xls' && getExtension(doc.name) === 'ods' ? 'ods' : doc.format;
    if (format === 'xlsx' || format === 'ods') {
      const { originalBytes, sheets, activeSheetIndex } = doc.payload.data;
      return { format, bytes: originalBytes, activeSheet: sheets[activeSheetIndex]?.name };
    }
  }
  if (doc.payload.kind === 'pdf') return { format: 'pdf', bytes: doc.payload.data.savedPrintBytes ?? doc.payload.data.sourceBytes };
}

/** The same bytes as a normal save. Comparison and print never opt into a lossy rebuild. */
export async function currentPrintSource(doc: OpenDocument): Promise<FixedPrintSource> {
  const source = getOriginalPrintSource(doc);
  if (!source || source.format === 'ods' || source.format !== doc.format) throw Error('원본 양식을 찾을 수 없습니다.');
  if (!doc.dirty) return source;
  const { serializeDocumentToBytes } = await import('../formats');
  const { bytes, actualFormat } = await serializeDocumentToBytes(doc, source.format, { allowRebuild: false });
  if (actualFormat !== source.format) throw Error('원래 형식으로 저장할 수 없습니다.');
  return { ...source, bytes };
}
