import { boundedEntry } from '../formats/zipEntry';
import type { OpenDocument } from '../types/document';
import { fileSha256, isIosTauriRuntime, isTauriRuntime } from './fileSystem';
import { currentPrintSource, getOriginalPrintSource } from './printExport';

const hangul = { name: '한컴 한글', provider: 'HWPFrame.HwpObject' };
export const originalApps = {
  docx: { name: 'Microsoft Word', provider: 'Word.Application' },
  xlsx: { name: 'Microsoft Excel', provider: 'Excel.Application' },
  pptx: { name: 'Microsoft PowerPoint', provider: 'PowerPoint.Application' },
  hwpx: hangul,
  hwp: hangul,
};
export type OriginalFormat = keyof typeof originalApps;
export interface RenderSource {
  format: OriginalFormat;
  bytes: Uint8Array;
}
export type RenderEngine = 'office' | 'libreoffice';
export interface ApplicationOutput {
  origin: 'direct' | 'bundle' | 'reference';
  pdf: Uint8Array;
  engine?: RenderEngine;
  // The exact input that produced a direct output or matched a bundle.
  // Standalone PDFs deliberately have neither a source nor an engine.
  source?: RenderSource;
}

export function engineName(format: OriginalFormat, engine: RenderEngine = 'office') {
  return engine === 'libreoffice' ? 'LibreOffice' : originalApps[format].name;
}

export function supportsLibreOffice(format: OriginalFormat) {
  return format === 'docx' || format === 'xlsx' || format === 'pptx';
}

export async function libreOfficeAvailable(format: OriginalFormat) {
  if (!supportsLibreOffice(format) || !isTauriRuntime() || isIosTauriRuntime()) return false;
  const { invoke } = await import('@tauri-apps/api/core');
  return (await invoke<boolean>('libreoffice_renderer_available', { format })) === true;
}
const limit = 64 * 1024 * 1024;
export const bundleLimit = limit + 65536;
const tooLarge = '64 MB 이하의 문서와 PDF를 사용하세요.';
const invalidBundle = '올바른 원본 앱 출력 묶음이 아닙니다.';

export function isOriginalFormat(format: string): format is OriginalFormat {
  return Object.hasOwn(originalApps, format);
}

export function supportsOriginalApp(doc: OpenDocument) {
  return isOriginalFormat(doc.format) && getOriginalPrintSource(doc)?.format === doc.format;
}

// Keep the same serialized bytes for the preview, the copy and the bundle.
// Never request a model rebuild or a change of format when a patch fails.
export async function renderSource(doc: OpenDocument): Promise<RenderSource> {
  const original = getOriginalPrintSource(doc);
  const format = doc.format;
  if (!original || !isOriginalFormat(format) || format !== original.format) {
    throw Error('이 문서의 원본을 찾을 수 없습니다.');
  }
  const { bytes } = await currentPrintSource(doc);
  if (bytes.byteLength > limit) throw Error(tooLarge);
  return { format, bytes };
}

export async function originalRendererAvailable(format: OriginalFormat) {
  if (!isTauriRuntime() || isIosTauriRuntime()) return false;
  const { invoke } = await import('@tauri-apps/api/core');
  return (await invoke<boolean>('original_renderer_available', { format })) === true;
}

function checkPdf(bytes: Uint8Array) {
  if (bytes.byteLength > limit) throw Error(tooLarge);
  if (new TextDecoder().decode(bytes.subarray(0, 5)) !== '%PDF-') throw Error('PDF 형식을 확인하세요.');
  return bytes;
}

async function checkOfficeResources(source: RenderSource) {
  if (source.format === 'hwp' || source.format === 'hwpx') return;
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(source.bytes);
  const part = { docx: 'word/document.xml', xlsx: 'xl/workbook.xml', pptx: 'ppt/presentation.xml' }[
    source.format
  ];
  if (!zip.file(part) || !zip.file('[Content_Types].xml')) throw Error('Office 문서 형식을 확인하세요.');
  const warning = '매크로나 외부 자료가 연결된 문서는 원본 앱에서 직접 PDF로 저장하세요.';
  let remaining = 16 * 1024 * 1024;
  for (const entry of Object.values(zip.files)) {
    if (/(^|\/)vbaProject\.bin$|^xl\/(connections\.xml$|externalLinks\/|queryTables\/)/i.test(entry.name))
      throw Error(warning);
    if (entry.name !== '[Content_Types].xml' && !/\.rels$/i.test(entry.name)) continue;
    const bytes = await boundedEntry(entry, remaining);
    remaining -= bytes.length;
    const xml = new DOMParser().parseFromString(
      new TextDecoder('utf-8', { fatal: true }).decode(bytes),
      'application/xml',
    );
    if (xml.doctype || xml.querySelector('parsererror'))
      throw Error('문서 연결 정보를 확인할 수 없습니다.');
    for (const node of xml.querySelectorAll('*')) {
      if (
        /macroEnabled/i.test(node.getAttribute('ContentType') ?? '') ||
        (node.getAttribute('TargetMode')?.toLowerCase() === 'external' &&
          !node.getAttribute('Type')?.endsWith('/hyperlink'))
      ) {
        throw Error(warning);
      }
    }
  }
}

export async function renderOriginalPdf(
  source: RenderSource,
  signal?: AbortSignal,
  engine: RenderEngine = 'office',
): Promise<ApplicationOutput> {
  if (engine === 'libreoffice' && !supportsLibreOffice(source.format))
    throw Error('이 형식은 LibreOffice 출력을 지원하지 않습니다.');
  if (!isTauriRuntime() || isIosTauriRuntime())
    throw Error('이 기기에서는 원본 앱을 직접 실행할 수 없습니다.');
  if (source.bytes.byteLength > limit) throw Error(tooLarge);
  await checkOfficeResources(source);
  const { invoke } = await import('@tauri-apps/api/core');
  signal?.throwIfAborted();
  const raw = await invoke<ArrayBuffer>('render_original_pdf', source.bytes, {
    headers: { 'x-opendocs-format': source.format, 'x-opendocs-engine': engine },
  });
  signal?.throwIfAborted();
  return { origin: 'direct', engine, source, pdf: checkPdf(new Uint8Array(raw)) };
}

export async function createRenderBundle(source: RenderSource, pdf: Uint8Array, engine: RenderEngine = 'office') {
  if (engine === 'libreoffice' && !supportsLibreOffice(source.format)) throw Error(invalidBundle);
  const { default: JSZip } = await import('jszip');
  const zip = new JSZip();
  zip.file(
    'render.json',
    JSON.stringify({
      version: 1,
      format: source.format,
      provider: engine === 'libreoffice' ? 'LibreOffice' : originalApps[source.format].provider,
      sourceSha256: await fileSha256(source.bytes),
      pdfSha256: await fileSha256(checkPdf(pdf)),
    }),
  );
  zip.file('output.pdf', pdf);
  return zip.generateAsync({ type: 'uint8array', compression: 'STORE' });
}

// SHA-256 binds both files to the manifest. A manifest is not a signature.
// A plain PDF has no such binding and always stays a user-selected reference.
export async function importApplicationOutput(
  bytes: Uint8Array,
  getSource: () => Promise<RenderSource>,
): Promise<ApplicationOutput> {
  if (bytes.byteLength > bundleLimit) throw Error(tooLarge);
  if (bytes[0] === 0x25) return { origin: 'reference', pdf: checkPdf(bytes) };
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(bytes).catch(() => {
    throw Error(invalidBundle);
  });
  const manifest = zip.file('render.json');
  const file = zip.file('output.pdf');
  if (!manifest || !file || Object.keys(zip.files).length !== 2) throw Error(invalidBundle);
  const data = await boundedEntry(manifest, 4096);
  let info;
  try {
    info = JSON.parse(new TextDecoder().decode(data));
  } catch {
    throw Error(invalidBundle);
  }
  const source = await getSource();
  const libre = info?.provider === 'LibreOffice' && supportsLibreOffice(source.format);
  if (
    info?.version !== 1 ||
    info.format !== source.format ||
    (!libre && info.provider !== originalApps[source.format].provider)
  )
    throw Error(invalidBundle);
  if (info.sourceSha256 !== (await fileSha256(source.bytes)))
    throw Error('현재 문서와 다른 파일에서 만든 출력 묶음입니다.');
  const pdf = checkPdf(await boundedEntry(file, limit));
  if (info.pdfSha256 !== (await fileSha256(pdf))) throw Error('묶음의 PDF가 기록된 해시와 일치하지 않습니다.');
  return { origin: 'bundle', pdf, source, engine: libre ? 'libreoffice' : 'office' };
}
