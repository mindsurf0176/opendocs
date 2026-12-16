import type { PDFDocument, PDFFont, PDFPage } from 'pdf-lib';
import type { PrintTextRun } from './officeLayout';

export interface OfficePrintPage {
  widthPt: number;
  heightPt: number;
  imageWidthPt: number;
  imageHeightPt: number;
  dataUrl: string;
  textRuns?: readonly PrintTextRun[];
}

async function createPrintFont(pdf: PDFDocument): Promise<PDFFont> {
  const [{ pdfFontkit }, { default: fontUrl }] = await Promise.all([
    import('../formats/pdfFontkit'), import('../assets/fonts/NotoSansKR-PrintText.woff?url'),
  ]);
  const response = await fetch(fontUrl);
  if (!response.ok) throw new Error('Print text font unavailable');
  pdf.registerFontkit(pdfFontkit);
  return pdf.embedFont(await response.arrayBuffer(), { subset: true });
}

async function addSearchText(page: PDFPage, font: PDFFont, coverage: ReadonlySet<number>, runs: readonly PrintTextRun[], width: number, height: number) {
  const { beginText, endText, popGraphicsState, pushGraphicsState, setFontAndSize, setTextMatrix,
    setTextRenderingMode, showText, TextRenderingMode } = await import('pdf-lib');
  const key = page.node.newFontDictionary(font.name, font.ref);
  page.pushOperators(pushGraphicsState(), beginText(), setTextRenderingMode(TextRenderingMode.Invisible));
  for (const run of runs) {
    const { text, x, y, width: w, height: h, angle = 0 } = run;
    if (!text.trim() || ![x, y, w, h, angle].every(Number.isFinite) || w <= 0 || h <= 0 ||
      x < -0.5 || x >= width || y < -0.5 || y >= height) continue;
    // Missing glyphs must not produce spurious search hits or prevent exporting the page.
    const safe = Array.from(text.replace(/\s/g, ' '), (char) => coverage.has(char.codePointAt(0)!) ? char : ' ').join('');
    if (!safe.trim()) continue;
    const size = Math.max(0.5, h * 0.8);
    const natural = font.widthOfTextAtSize(safe, size);
    if (!Number.isFinite(natural) || natural <= 0) continue;
    const stretch = Math.min(w, width - x) / natural;
    const cos = Math.cos(angle);
    const sin = Math.sin(angle);
    page.pushOperators(setFontAndSize(key, size),
      setTextMatrix(stretch * cos, -stretch * sin, sin, cos, x - sin * size, height - y - cos * size),
      showText(font.encodeText(safe)));
  }
  page.pushOperators(endText(), popGraphicsState());
}

export async function createOriginalOfficePrintPdf(pages: readonly OfficePrintPage[]): Promise<Uint8Array> {
  const { PDFDocument } = await import('pdf-lib');
  const pdf = await PDFDocument.create();
  const font = pages.some((page) => page.textRuns?.some((run) => run.text.trim())) ? await createPrintFont(pdf) : undefined;
  const coverage = font && new Set(font.getCharacterSet());
  for (const { widthPt, heightPt, imageWidthPt, imageHeightPt, dataUrl, textRuns } of pages) {
    const image = await pdf.embedPng(dataUrl);
    const page = pdf.addPage([widthPt, heightPt]);
    page.drawImage(image, {
      x: (widthPt - imageWidthPt) / 2, y: (heightPt - imageHeightPt) / 2,
      width: imageWidthPt, height: imageHeightPt,
    });
    if (font && coverage && textRuns?.length) await addSearchText(page, font, coverage, textRuns, widthPt, heightPt);
  }
  return pdf.save();
}

export async function selectPdfPages(bytes: Uint8Array, indices: number[]) {
  const { PDFDocument } = await import('pdf-lib');
  const source = await PDFDocument.load(bytes, { updateMetadata: false });
  const output = await PDFDocument.create();
  for (const page of await output.copyPages(source, indices)) output.addPage(page);
  return output.save();
}
