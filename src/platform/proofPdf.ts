import { PDFDict, PDFDocument, PDFName, PDFNumber, PDFRawStream } from 'pdf-lib';
import { inspectPdfOriginal } from '../formats/pdfOriginal';
import { t } from '../i18n';
import { checkpoint, digest, type RecordItem, type Warn } from './proofPackage';

export async function inspectPdf(bytes: Uint8Array, signal: AbortSignal, record: RecordItem, warn: Warn) {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const count = doc.getPageCount();
  const original = inspectPdfOriginal(doc, bytes);
  if (original.restricted) return { count, original };
  const name = PDFName.of;
  const hashes = new WeakMap<PDFRawStream, string>();
  for (let i = 0; i < Math.min(count, 300); i++) {
    if (i % 10 === 0) await checkpoint(signal);
    const page = doc.getPage(i);
    const target = { page: i + 1 };
    const label = t('쪽 ', 'Page ') + target.page + ' · ';
    record(label + t('용지·잘림 영역', 'Paper/crop box'), JSON.stringify([page.getMediaBox(), page.getCropBox(), page.getRotation().angle]), target);
    const resources = page.node.Resources();
    const fonts = resources?.lookupMaybe(name('Font'), PDFDict);
    for (const [key, ref] of fonts?.entries() ?? []) {
      const font = doc.context.lookupMaybe(ref, PDFDict);
      const family = font?.get(name('BaseFont'))?.toString();
      const descriptor = font?.lookupMaybe(name('FontDescriptor'), PDFDict);
      const embedded = descriptor && ['FontFile','FontFile2','FontFile3'].some(id => descriptor.has(name(id)));
      record(label + t('글꼴 ', 'Font ') + key, family ?? '?', target);
      if (!embedded) warn(t('PDF 글꼴 포함 미확인 · 대체 가능성 ', 'PDF embedding unverified · possible fallback ') + (family ?? key), target);
    }
    const objects = resources?.lookupMaybe(name('XObject'), PDFDict);
    for (const [key, ref] of objects?.entries() ?? []) {
      signal.throwIfAborted();
      const stream = doc.context.lookup(ref);
      if (!(stream instanceof PDFRawStream) || stream.dict.get(name('Subtype')) !== name('Image')) continue;
      let hash = hashes.get(stream);
      if (!hash && crypto.subtle) {
        hash = await digest(stream.getContents());
        hashes.set(stream, hash);
      }
      if (!hash) warn(t('PDF 이미지 해시 미확인', 'PDF image hash unavailable'), target);
      record(label + t('이미지 ', 'Image ') + key, stream.getContentsSize() + ' B · ' + (hash ?? '?'), target);
    }
    for (const [index, ref] of (page.node.Annots()?.asArray() ?? []).entries()) {
      const annotation = doc.context.lookupMaybe(ref, PDFDict);
      const flags = annotation?.lookupMaybe(name('F'), PDFNumber)?.asNumber() ?? 0;
      record(label + t('주석 표시·인쇄 ', 'Annotation display/print ') + (index + 1), String(flags), target);
      if ((flags & 35) || !(flags & 4)) warn(t('숨김 또는 인쇄 제외 주석 확인 · ', 'Review hidden or non-printing annotation · ') + (index + 1), target);
    }
  }
  warn(t('PDF 표 구조·중첩 이미지·내장 글꼴 전체는 미확인', 'PDF table structure, nested images and full font embedding unverified'));
  return { count, original };
}
