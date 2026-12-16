import type { HwpDocument } from '@rhwp/core';
import JSZip from 'jszip';
import { boundedEntry } from '../formats/zipEntry';

const keyMap = {
  left: 'marginLeft', right: 'marginRight', top: 'marginTop', bottom: 'marginBottom',
  header: 'marginHeader', footer: 'marginFooter', gutter: 'marginGutter',
} as const;

function units(node: Element, key: string) {
  const value = node.getAttribute(key);
  return value && /^\d{1,7}$/.test(value) ? Number(value) : undefined;
}

// rhwp can fall back to A4 when a section defines its paper without a column
// control. Change only the in-memory layout, never the source package or the
// control indices used to address tables in the original XML.
export async function applyHwpxPaper(doc: HwpDocument, bytes: Uint8Array, signal?: AbortSignal) {
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b || typeof DOMParser === 'undefined') return;
  signal?.throwIfAborted();
  const zip = await JSZip.loadAsync(bytes);
  const sections = zip.file(/^Contents\/section\d+\.xml$/i);
  if (sections.length !== doc.getSectionCount()) return;
  for (let index = 0; index < sections.length; index++) {
    signal?.throwIfAborted();
    const file = zip.file('Contents/section' + index + '.xml') ?? zip.file('contents/section' + index + '.xml');
    if (!file) continue;
    // Avoid a second unbounded expansion of large sections. Most documents
    // include colPr and need neither a DOM parse nor another layout pass.
    const raw = await boundedEntry(file, 4 * 1024 * 1024, signal).catch(() => undefined);
    signal?.throwIfAborted();
    if (!raw) continue;
    const xml = new TextDecoder().decode(raw);
    if (!xml.includes('pagePr') || /<(?:[\w.-]+:)?colPr\b/.test(xml) || xml.includes('<!DOCTYPE')) continue;
    const root = new DOMParser().parseFromString(xml, 'application/xml').documentElement;
    const pages = root.getElementsByTagNameNS('*', 'pagePr');
    if (root.localName !== 'sec' || pages.length !== 1) continue;
    const page = pages[0], section = page.parentElement;
    if (section?.localName !== 'secPr' || section.parentElement?.localName !== 'run' ||
        section.parentElement.parentElement !== root.firstElementChild || root.firstElementChild?.localName !== 'p') continue;
    const width = units(page, 'width'), height = units(page, 'height');
    const orientation = page.getAttribute('landscape');
    if (!width || !height || width > 720000 || height > 720000 ||
        (orientation !== 'WIDELY' && orientation !== 'NARROWLY')) continue;
    const current = JSON.parse(doc.getPageDef(index));
    const next = { ...current, width, height, landscape: orientation === 'NARROWLY' };
    const margins = Array.from(page.children).find(node => node.localName === 'margin');
    if (margins) {
      for (const [attr, key] of Object.entries(keyMap)) {
        const value = units(margins, attr);
        if (value !== undefined) next[key] = value;
      }
    }
    if (next.marginLeft + next.marginRight >= (next.landscape ? height : width) ||
        next.marginTop + next.marginBottom >= (next.landscape ? width : height)) continue;
    if (Object.keys(next).every(key => next[key] === current[key])) continue;
    doc.setPageDef(index, JSON.stringify(next));
    const loaded = JSON.parse(doc.getPageDef(index));
    if (loaded.width !== width || loaded.height !== height || loaded.landscape !== next.landscape) {
      throw Error('한글 문서의 원래 용지 크기를 확인하지 못했습니다.');
    }
  }
}
