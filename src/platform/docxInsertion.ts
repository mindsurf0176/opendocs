import JSZip from 'jszip';
import { anchorParagraph } from '../formats/nativeRich';
import { parsePackageXml, serializeXmlDoc, writePackagePart } from '../formats/packageXml';
import { boundedEntry } from '../formats/zipEntry';
import { loadOfficeLayout, scaleLayoutRun, type OfficeLayout, type PrintTextRun } from './officeLayout';

const part = 'word/document.xml';
const marker = '\u200b';
// Bound both the archive and its expanded payload. Image-heavy forms routinely
// exceed 8 MiB without having a large XML document.
const MiB = 1024 * 1024;
export const docxInsertionLimits = { archive: 64 * MiB, expanded: 192 * MiB, xml: 4 * MiB, blanks: 16_384 } as const;

function continuedCell(p: Element) {
  for (let tc = p.parentElement; tc; tc = tc.parentElement) {
    if (tc.localName !== 'tc') continue;
    const props = Array.from(tc.children).find(el => el.localName === 'tcPr');
    if (Array.from(props?.children ?? []).some(el =>
      ['vMerge', 'hMerge'].includes(el.localName) &&
      Array.from(el.attributes).find(a => a.localName === 'val')?.value !== 'restart')) return true;
  }
  return false;
}

/** The Word renderer omits empty lines. Ask it for their positions on an
 * isolated, in-memory copy. Never expose the copy to the editor or save path. */
async function measureCopy(bytes: Uint8Array, signal: AbortSignal) {
  if (signal.aborted || bytes.byteLength > docxInsertionLimits.archive) return;
  const zip = await JSZip.loadAsync(bytes);
  if (signal.aborted) return;
  let expanded = 0;
  for (const file of Object.values(zip.files)) {
    // JSZip's central directory sizes are available before decompression.
    const size = (file as JSZip.JSZipObject & { _data?: { uncompressedSize?: number } })._data?.uncompressedSize ?? 0;
    expanded += size;
    if (!Number.isSafeInteger(expanded) || expanded > docxInsertionLimits.expanded) return;
  }
  const entry = zip.file(part);
  if (!entry || signal.aborted) return;
  const xml = parsePackageXml(new TextDecoder().decode(await boundedEntry(entry, docxInsertionLimits.xml, signal)));
  const ns = xml.documentElement.namespaceURI;
  if (!ns || xml.documentElement.localName !== 'document') return;
  const keys = new Set<string>();
  const paragraphs = Array.from(xml.getElementsByTagNameNS(ns, 'p'));
  for (const p of paragraphs) {
    if (signal.aborted) return;
    if (p.parentElement?.localName !== 'tc' && p.parentElement?.localName !== 'body') continue;
    // A continuation belongs to the restart cell; it is never a second field.
    if (continuedCell(p)) continue;
    // Exclude fields, breaks, anchored objects, wrappers and protected text.
    if (Array.from(p.children).some(child => child.localName !== 'pPr' &&
        (child.localName !== 'r' || Array.from(child.children).some(item =>
          item.localName !== 'rPr' && (item.localName !== 't' || item.textContent))))) continue;
    const anchor = anchorParagraph(p, part);
    if (anchor.locked || anchor.text || !anchor.layoutKey) continue;
    if (keys.has(anchor.layoutKey) || keys.size >= docxInsertionLimits.blanks) return;
    keys.add(anchor.layoutKey);
    const run = xml.createElementNS(ns, 'w:r');
    const text = xml.createElementNS(ns, 'w:t');
    text.textContent = marker;
    run.append(text);
    p.append(run);
  }
  if (!keys.size || signal.aborted) return;
  writePackagePart(zip, part, serializeXmlDoc(xml));
  const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }, () => {
    if (signal.aborted) throw signal.reason ?? new Error('Measurement cancelled');
  });
  return { data, keys };
}

async function samePixels(a: HTMLCanvasElement, b: HTMLCanvasElement, signal: AbortSignal) {
  if (!a.width || !a.height || a.width !== b.width || a.height !== b.height) return false;
  const left = a.getContext('2d');
  const right = b.getContext('2d');
  if (!left || !right) return false;
  for (let y = 0; y < a.height; y += 96) {
    if (signal.aborted) return false;
    const h = Math.min(96, a.height - y);
    const before = new Uint32Array(left.getImageData(0, y, a.width, h).data.buffer);
    const after = new Uint32Array(right.getImageData(0, y, a.width, h).data.buffer);
    for (let i = 0; i < before.length; i++) if (before[i] !== after[i]) return false;
    if (y % 384 === 0) await new Promise<void>(resolve => setTimeout(resolve, 0));
  }
  return true;
}

/** Accept only zero-width markers at their exact source paths when the page
 * count, paper size and every painted pixel are unchanged. Failures leave
 * regular click targets and the form field picker available. */
export async function docxInsertionLines(
  bytes: Uint8Array, sourceLayout: Pick<OfficeLayout, 'count' | 'pageSize'>, page: number, width: number, dpr: number,
  original: HTMLCanvasElement, signal: AbortSignal,
): Promise<PrintTextRun[]> {
  const session = createDocxInsertionSession(bytes);
  const cancel = () => session.destroy();
  signal.addEventListener('abort', cancel, { once: true });
  try {
    return await session.lines(sourceLayout, page, width, dpr, original, signal);
  } finally {
    signal.removeEventListener('abort', cancel);
    session.destroy();
  }
}

/** One lazy copy and renderer per immutable source/font session, shared across
 * page and zoom changes. Its own queue never holds up the visible renderer. */
export function createDocxInsertionSession(bytes: Uint8Array) {
  const lifetime = new AbortController();
  let pending: Promise<{ layout: OfficeLayout; keys: Set<string> } | undefined> | undefined;
  let measured: OfficeLayout | undefined;
  let queue: Promise<unknown> = Promise.resolve();
  let idle: ReturnType<typeof setTimeout> | undefined;
  const release = () => {
    measured?.destroy();
    measured = undefined;
    pending = undefined;
  };
  const prepare = () => pending ??= (async () => {
    const copy = await measureCopy(bytes, lifetime.signal);
    if (!copy || lifetime.signal.aborted) return;
    const layout = await loadOfficeLayout('docx', copy.data);
    if (lifetime.signal.aborted) { layout.destroy(); return; }
    measured = layout;
    return { layout, keys: copy.keys };
  })();
  async function measure(
    sourceLayout: Pick<OfficeLayout, 'count' | 'pageSize'>, page: number, width: number, dpr: number,
    original: HTMLCanvasElement, signal: AbortSignal,
  ): Promise<PrintTextRun[]> {
    const cancelled = () => signal.aborted || lifetime.signal.aborted;
    if (cancelled() || original.width * original.height > 8_000_000 || width <= 0 || dpr <= 0 ||
        !Number.isFinite(width + dpr) || !Number.isInteger(page) || page < 0 || page >= sourceLayout.count) return [];
    const paper = sourceLayout.pageSize(page);
    const pixels = width * width * dpr * dpr * paper.heightPt / paper.widthPt;
    if (!Number.isFinite(pixels) || pixels <= 0 || pixels > 8_000_000) return [];
    const count = sourceLayout.count;
    const copy = await prepare();
    if (cancelled() || !copy) return [];
    const { layout } = copy;
    const canvas = document.createElement('canvas');
    try {
      if (cancelled() || layout.count !== count) return [];
      const size = layout.pageSize(page);
      if (size.widthPt !== paper.widthPt || size.heightPt !== paper.heightPt) return [];
      await layout.render(canvas, page, width, dpr);
      if (cancelled() || layout.hasMissingParts?.()) return [];
      const lines: PrintTextRun[] = [];
      const factor = width / size.widthPt;
      const seen = new Set<string>();
      for (const run of await layout.textRuns?.(page) ?? []) {
        const source = run.docx?.source;
        if (source?.story !== 'body' || !copy.keys.has(source.path.join('/'))) continue;
        const key = source.path.join('/');
        if (seen.has(key)) return [];
        seen.add(key);
        if (run.text !== marker || run.width !== 0 || run.height <= 0 || (source.path.length >= 4 && !run.cell)) continue;
        lines.push(scaleLayoutRun({ ...run, text: '', docx: { ...run.docx, clusterBoxes: [] } }, factor));
      }
      return lines.length && !cancelled() && await samePixels(original, canvas, signal) && !cancelled() ? lines : [];
    } finally {
      canvas.width = canvas.height = 0;
    }
  }
  return {
    lines(...args: Parameters<typeof measure>) {
      clearTimeout(idle);
      const result = queue.then(() => measure(...args));
      const tail = result.catch(() => {});
      queue = tail;
      // The probe owns a second complete Word renderer. Keep it for quick
      // page/zoom changes, then discard it once the last request settles.
      void tail.then(() => {
        if (queue === tail && !lifetime.signal.aborted && measured) idle = setTimeout(release, 15_000);
      });
      return result;
    },
    destroy() {
      clearTimeout(idle);
      lifetime.abort();
      bytes = new Uint8Array();
      // A running renderer owns its resources until it settles.
      void queue.finally(release);
    },
  };
}
