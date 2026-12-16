import type { PDFDocument, PDFFont } from 'pdf-lib';
import { pdfFontkit } from './pdfFontkit';

/** Use a supplied font on Node or the bundled, embeddable face in the app.
 * Font files from the device library are never copied into PDFs. */
export async function embedUnicode(doc: PDFDocument, source?: Uint8Array) {
  if (!source && !import.meta.env.SSR && import.meta.env.MODE !== 'test') {
    source = await (await import('../platform/documentFonts')).pdfKoreanBytes();
  }
  if (!source) return;
  doc.registerFontkit(pdfFontkit);
  const font = await doc.embedFont(source, { subset: true });
  const supported = new Set(font.getCharacterSet());
  return (text: string): PDFFont | undefined =>
    Array.from(text).every(c => c === '\n' || c === '\r' || supported.has(c.codePointAt(0)!)) ? font : undefined;
}
