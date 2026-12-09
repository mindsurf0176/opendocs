import JSZip from 'jszip';
import type { DocumentFormat, FormatMetadata } from '../types/document';

export const FORMAT_REGISTRY: Record<DocumentFormat, FormatMetadata> = {
  markdown: {
    format: 'markdown',
    label: 'Markdown',
    shortLabel: 'MD',
    editorKind: 'text',
    extensions: ['md', 'markdown', 'mdx'],
    mimeTypes: ['text/markdown'],
    accentHex: '#475569',
    saveExtension: 'md',
  },
  text: {
    format: 'text',
    label: 'Plain Text',
    shortLabel: 'TXT',
    editorKind: 'text',
    extensions: ['txt', 'log', 'env', 'ini', 'cfg'],
    mimeTypes: ['text/plain'],
    accentHex: '#64748b',
    saveExtension: 'txt',
  },
  json: {
    format: 'json',
    label: 'JSON',
    shortLabel: 'JSON',
    editorKind: 'text',
    extensions: ['json', 'jsonc'],
    mimeTypes: ['application/json'],
    accentHex: '#0f766e',
    saveExtension: 'json',
  },
  yaml: {
    format: 'yaml',
    label: 'YAML',
    shortLabel: 'YAML',
    editorKind: 'text',
    extensions: ['yaml', 'yml'],
    mimeTypes: ['application/yaml', 'text/yaml'],
    accentHex: '#0f766e',
    saveExtension: 'yaml',
  },
  code: {
    format: 'code',
    label: 'Code',
    shortLabel: 'CODE',
    editorKind: 'text',
    extensions: [
      'ts',
      'tsx',
      'js',
      'jsx',
      'mjs',
      'cjs',
      'py',
      'html',
      'htm',
      'css',
      'scss',
      'xml',
      'svg',
      'sql',
      'sh',
      'rs',
      'go',
      'java',
      'c',
      'cpp',
      'h',
      'swift',
      'kt',
      'toml',
    ],
    mimeTypes: ['text/javascript', 'text/html', 'text/css', 'application/xml'],
    accentHex: '#334155',
    saveExtension: 'txt',
  },
  docx: {
    format: 'docx',
    label: 'Word 문서',
    shortLabel: 'DOCX',
    editorKind: 'rich',
    extensions: ['docx'],
    mimeTypes: ['application/vnd.openxmlformats-officedocument.wordprocessingml.document'],
    accentHex: '#2563eb',
    saveExtension: 'docx',
  },
  hwpx: {
    format: 'hwpx',
    label: '한글 문서 (HWPX)',
    shortLabel: 'HWPX',
    editorKind: 'rich',
    extensions: ['hwpx'],
    mimeTypes: ['application/hwp+zip', 'application/vnd.hancom.hwpx'],
    accentHex: '#0284c7',
    saveExtension: 'hwpx',
  },
  hwp: {
    format: 'hwp',
    label: '한글 구형 (HWP)',
    shortLabel: 'HWP',
    editorKind: 'rich',
    extensions: ['hwp'],
    mimeTypes: ['application/x-hwp', 'application/vnd.hancom.hwp'],
    accentHex: '#0369a1',
    saveExtension: 'hwpx',
    saveNotice: '구형 바이너리 .hwp는 편집 후 표준 .hwpx 또는 .docx로 저장됩니다.',
  },
  xlsx: {
    format: 'xlsx',
    label: 'Excel 스프레드시트',
    shortLabel: 'XLSX',
    editorKind: 'spreadsheet',
    extensions: ['xlsx'],
    mimeTypes: ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'],
    accentHex: '#059669',
    saveExtension: 'xlsx',
  },
  xls: {
    format: 'xls',
    label: '레거시 스프레드시트',
    shortLabel: 'XLS',
    editorKind: 'spreadsheet',
    extensions: ['xls', 'ods'],
    mimeTypes: ['application/vnd.ms-excel', 'application/vnd.oasis.opendocument.spreadsheet'],
    accentHex: '#047857',
    saveExtension: 'xlsx',
    saveNotice: '레거시 스프레드시트는 저장 시 표준 .xlsx로 변환됩니다.',
  },
  csv: {
    format: 'csv',
    label: 'CSV / TSV 표',
    shortLabel: 'CSV',
    editorKind: 'spreadsheet',
    extensions: ['csv', 'tsv'],
    mimeTypes: ['text/csv', 'text/tab-separated-values'],
    accentHex: '#10b981',
    saveExtension: 'csv',
  },
  pptx: {
    format: 'pptx',
    label: 'PowerPoint 프레젠테이션',
    shortLabel: 'PPTX',
    editorKind: 'presentation',
    extensions: ['pptx'],
    mimeTypes: ['application/vnd.openxmlformats-officedocument.presentationml.presentation'],
    accentHex: '#d97706',
    saveExtension: 'pptx',
  },
  pdf: {
    format: 'pdf',
    label: 'PDF 문서',
    shortLabel: 'PDF',
    editorKind: 'pdf',
    extensions: ['pdf'],
    mimeTypes: ['application/pdf'],
    accentHex: '#dc2626',
    saveExtension: 'pdf',
  },
};

export const ALL_ACCEPTED_EXTENSIONS = Object.values(FORMAT_REGISTRY)
  .flatMap((m) => m.extensions)
  .map((ext) => `.${ext}`)
  .join(',');

export function getExtension(filename: string): string {
  const parts = filename.toLowerCase().split('.');
  return parts.length > 1 ? parts[parts.length - 1] : '';
}

export function detectFormatByExtension(filename: string): DocumentFormat | null {
  const ext = getExtension(filename);
  if (!ext) return null;
  for (const meta of Object.values(FORMAT_REGISTRY)) {
    if (meta.extensions.includes(ext)) {
      return meta.format;
    }
  }
  return null;
}

/**
 * Inspects file magic bytes first, then ZIP entries if applicable, falling back to extension.
 */
export async function detectDocumentFormat(
  filename: string,
  bytes: Uint8Array,
): Promise<DocumentFormat> {
  // %PDF-
  if (
    bytes.length >= 5 &&
    bytes[0] === 0x25 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x44 &&
    bytes[3] === 0x46 &&
    bytes[4] === 0x2d
  ) {
    return 'pdf';
  }

  // OLE2 Compound File Binary (D0 CF 11 E0 A1 B1 1A E1) -> HWP 5.x or XLS
  if (
    bytes.length >= 8 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0
  ) {
    const ext = getExtension(filename);
    if (ext === 'xls') return 'xls';
    return 'hwp';
  }

  // ZIP container (PK\x03\x04) -> inspect internal entries for DOCX / XLSX / PPTX / HWPX
  if (
    bytes.length >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04
  ) {
    try {
      const zip = await JSZip.loadAsync(bytes);
      const names = Object.keys(zip.files);
      if (names.some((n) => n === 'word/document.xml' || n.startsWith('word/'))) {
        return 'docx';
      }
      if (names.some((n) => n === 'xl/workbook.xml' || n.startsWith('xl/'))) {
        return 'xlsx';
      }
      if (names.some((n) => n === 'ppt/presentation.xml' || n.startsWith('ppt/'))) {
        return 'pptx';
      }
      if (
        names.some(
          (n) =>
            n === 'Contents/header.xml' ||
            n === 'Contents/section0.xml' ||
            n.toLowerCase() === 'contents/content.hpf',
        )
      ) {
        return 'hwpx';
      }
      if (names.includes('content.xml')) {
        return 'xls';
      }
    } catch {
      // Fallback to extension below
    }
  }

  return detectFormatByExtension(filename) ?? 'text';
}

export function getFormatMeta(format: DocumentFormat): FormatMetadata {
  return FORMAT_REGISTRY[format];
}

export function replaceExtension(filename: string, newExt: string): string {
  const cleanExt = newExt.replace(/^\./, '');
  const idx = filename.lastIndexOf('.');
  if (idx <= 0) return `${filename}.${cleanExt}`;
  return `${filename.slice(0, idx)}.${cleanExt}`;
}

export function suggestEditedCopyName(filename: string): string {
  const idx = filename.lastIndexOf('.');
  const stem = idx > 0 ? filename.slice(0, idx) : filename;
  const ext = idx > 0 ? filename.slice(idx) : '';
  if (/-edited$/i.test(stem)) return filename;
  return `${stem}-edited${ext}`;
}
