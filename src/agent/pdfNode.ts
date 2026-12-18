import { createRequire } from 'node:module';
import { pdfResources } from '../platform/pdfResources';
import { uniquePdfText } from '../formats/pdfText';
import { access, readFile } from 'node:fs/promises';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';

let cachedFontBytes: Uint8Array | null | undefined;

const CANDIDATE_FONT_PATHS = [
  // macOS built-in single-face Korean TrueType fonts
  '/System/Library/Fonts/Supplemental/AppleGothic.ttf',
  '/System/Library/Fonts/Supplemental/AppleMyungjo.ttf',
  // Linux common Korean fonts
  '/usr/share/fonts/truetype/nanum/NanumGothic.ttf',
  '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.otf',
  '/usr/share/fonts/truetype/noto/NotoSansKR-Regular.ttf',
  // Windows Korean system font
  'C:\\Windows\\Fonts\\malgun.ttf',
];

/**
 * Resolves a local Unicode/Korean TTF/OTF font for pdf-lib fontkit vector text embedding
 * in Node.js CLI / MCP contexts. Respects OPENDOCS_PDF_FONT env var first.
 */
export async function loadSystemUnicodeFontBytes(): Promise<Uint8Array | undefined> {
  if (cachedFontBytes !== undefined) return cachedFontBytes ?? undefined;

  const candidates = [
    ...(process.env.OPENDOCS_PDF_FONT ? [process.env.OPENDOCS_PDF_FONT] : []),
    ...CANDIDATE_FONT_PATHS,
  ];

  for (const fontPath of candidates) {
    try {
      await access(fontPath);
      const buf = await readFile(fontPath);
      cachedFontBytes = new Uint8Array(buf);
      return cachedFontBytes;
    } catch {
      // Try next candidate
    }
  }

  cachedFontBytes = null;
  return undefined;
}

export interface PdfExtractedPage {
  page: number;
  text: string;
}

/**
 * Extracts real body text from every page of a PDF inside Node.js CLI / MCP
 * using pdfjs-dist legacy build (no browser DOM or web worker required).
 */
export async function extractPdfPagesText(bytes: Uint8Array): Promise<PdfExtractedPage[]> {
  const loadingTask = pdfjsLib.getDocument({
    data: new Uint8Array(bytes),
    useSystemFonts: true,
    ...pdfResources(createRequire(import.meta.url).resolve('pdfjs-dist/package.json').replace(/package\.json$/, '')),
    disableFontFace: true,
    verbosity: 0,
  });

  const pdfDoc = await loadingTask.promise;
  const pages: PdfExtractedPage[] = [];
  try {
    for (let p = 1; p <= pdfDoc.numPages; p++) {
      const page = await pdfDoc.getPage(p);
      try {
        const content = await page.getTextContent();
        const text = uniquePdfText(content.items)
          .map(item => item.str)
          .join(' ')
          .replace(/\s+/g, ' ')
          .trim();
        pages.push({ page: p, text });
      } finally {
        page.cleanup();
      }
    }
  } finally {
    await pdfDoc.destroy();
  }
  return pages;
}
