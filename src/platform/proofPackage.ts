import JSZip from 'jszip';
import { t } from '../i18n';
import type { FileSnapshot, ProofTarget } from './saveComparison';

export const MiB = 1024 * 1024;
export class TooLarge extends Error {}
export async function checkpoint(signal?: AbortSignal) {
  await new Promise(resolve => setTimeout(resolve, 0));
  signal?.throwIfAborted();
}

export type RecordItem = (location: string, value: string, target?: ProofTarget) => void;
export type Warn = (label: string, target?: ProofTarget) => void;

// Bound directory parsing before JSZip allocates objects. Reject ZIP64, split
// archives, ambiguous duplicate paths and inconsistent directory lengths.
function directory(bytes: Uint8Array) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (i: number) => view.getUint16(i, true);
  const u32 = (i: number) => view.getUint32(i, true);
  let end = bytes.length - 22;
  while (end >= Math.max(0, bytes.length - 65557) && u32(end) !== 0x06054b50) end--;
  if (end < Math.max(0, bytes.length - 65557) || end + 22 + u16(end + 20) !== bytes.length) throw Error();
  const count = u16(end + 10);
  let pos = u32(end + 16);
  if (count > 2000 || u32(end + 4) || u16(end + 8) !== count || pos + u32(end + 12) !== end) throw new TooLarge();
  let total = 0;
  for (let i = 0; i < count; i++) {
    if (pos + 46 > end || u32(pos) !== 0x02014b50) throw Error();
    const size = u32(pos + 24);
    if ((total += size) > 48 * MiB || size > 24 * MiB || u16(pos + 28) > 1024 || u32(pos + 42) >= pos) throw new TooLarge();
    pos += 46 + u16(pos + 28) + u16(pos + 30) + u16(pos + 32);
  }
  if (pos !== end) throw Error();
  return count;
}

const crcTable = Uint32Array.from({ length: 256 }, (_, n) => {
  for (let i = 0; i < 8; i++) n = (n >>> 1) ^ (n & 1 ? 0xedb88320 : 0);
  return n;
});

// A directory can lie about its expanded sizes. Never accumulate unchecked
// decompression output or hand it off to the full document parser.
async function checkedBytes(entry: JSZip.JSZipObject, signal?: AbortSignal) {
  const part = entry as JSZip.JSZipObject & {
    _data: { uncompressedSize: number; crc32: number };
    internalStream(type: 'uint8array'): JSZip.JSZipStreamHelper<Uint8Array>;
  };
  if (!('_data' in part) || part._data.uncompressedSize === undefined) {
    // JSZip stores zero-length entries as an empty promise.
    if ((await entry.async('uint8array')).length) throw Error();
    return new Uint8Array();
  }
  const size = part._data.uncompressedSize;
  const xml = /\.(xml|rels|hpf)$/i.test(entry.name);
  if (size < 0 || size > (xml ? 6 : 24) * MiB) throw new TooLarge();
  const bytes = new Uint8Array(size);
  let pos = 0, crc = -1;
  await new Promise<void>((resolve, reject) => {
    const stream = part.internalStream('uint8array');
    stream.on('data', chunk => {
      if (signal?.aborted || pos + chunk.length > size) {
        stream.pause();
        reject(signal?.reason ?? new TooLarge());
        return;
      }
      bytes.set(chunk, pos);
      pos += chunk.length;
      for (const byte of chunk) crc = crcTable[(crc ^ byte) & 255] ^ (crc >>> 8);
    }).on('error', reject).on('end', () => {
      if (pos !== size || (~crc >>> 0) !== (part._data.crc32 >>> 0)) reject(Error());
      else resolve();
    }).resume();
  });
  return bytes;
}

export async function digest(bytes: Uint8Array) {
  const result = await crypto.subtle.digest('SHA-256', bytes as Uint8Array<ArrayBuffer>);
  return Array.from(new Uint8Array(result), b => b.toString(16).padStart(2, '0')).join('');
}

function category(el: Element) {
  const tag = el.localName;
  if (/^(vanish|webHidden|specVanish|hide|hidden)$/.test(tag) && !/^(0|false|off)$/.test(el.getAttribute('w:val') ?? '') ||
    /^(1|true|hidden|veryHidden)$/.test(el.getAttribute('hidden') ?? el.getAttribute('state') ?? '') ||
    el.getAttribute('show') === '0' || el.getAttribute('ht') === '0' || el.getAttribute('width') === '0' && tag === 'col')
    return t('숨김', 'Hidden');
  if (/^(rFonts|font|fontRef|latin|ea|cs|sz|fontSz|fontface|charPr|rPr|xf|name)$/.test(tag)) return t('글꼴·스타일', 'Font/style');
  if (/^(tbl|table|tblGrid|gridCol|tcW|trHeight|tblW|cellSz|cellSpan|gridSpan|vMerge|mergeCell|tc|tr|col|row)$/.test(tag))
    return t('표·행·열', 'Table/row/column');
  if (/^(pic|blip|img|imagedata|image|srcRect|imgClip|drawing)$/.test(tag) || el.getAttribute('Type')?.endsWith('/image'))
    return t('이미지', 'Image');
  if (/^(pgMar|margin|pageMargins|cellMargin|tblCellMar|indMargin)$/.test(tag)) return t('여백', 'Margins');
  if (/^(pageSetup|printOptions|brk|pageBreakBefore|definedName|rowBreaks|colBreaks)$/.test(tag)) return t('인쇄 영역·설정', 'Print area/settings');
  if (/^(pgSz|pagePr|sldSz|off|ext|pos|position|posOffset|spacing|ind|br|bodyPr|lineSeg|lineseg|xfrm|anchor|extent|sectPr)$/.test(tag))
    return t('배치', 'Layout');
}

function inspectXml(path: string, bytes: Uint8Array, record: RecordItem, warn: Warn, fonts: Set<string>) {
  const xml = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  if (/<!DOCTYPE|<!ENTITY/i.test(xml) || (xml.match(/</g)?.length ?? 0) > 150000) throw new TooLarge();
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw Error();
  const slide = path.match(/^ppt\/slides\/slide(\d+)\.xml$/);
  const target = slide ? { slide: Number(slide[1]) } : undefined;
  const counts = new Map<string, number>();
  const walker = doc.createTreeWalker(doc, NodeFilter.SHOW_ELEMENT);
  while (walker.nextNode()) {
    const el = walker.currentNode as Element;
    const label = category(el);
    if (!label) continue;
    const key = label + ' · ' + path + ' · ' + el.localName;
    const n = (counts.get(key) ?? 0) + 1;
    counts.set(key, n);
    const attrs = Array.from(el.attributes).filter(a => !a.name.startsWith('xmlns'));
    const text = /^(definedName|posOffset)$/.test(el.localName) ? el.textContent : '';
    const value = attrs.map(a => a.name + '=' + a.value).sort().join(' ') + (text ?? '');
    record(key + ' ' + n, value || el.localName, target);
    if (label === t('숨김', 'Hidden')) warn(label + ' · ' + path + ' · ' + value.slice(0, 120), target);
    if (el.getAttribute('name') === '_xlnm.Print_Area') warn(t('인쇄 영역 확인 · ', 'Review print area · ') + text?.slice(0, 120));
    for (const attr of attrs) {
      if (!path.includes('/theme/') && fonts.size < 128 && attr.value.length <= 100 && !attr.value.startsWith('+') &&
        (['ascii','hAnsi','eastAsia','typeface','face'].includes(attr.localName) ||
        el.localName === 'name' && el.parentElement?.localName === 'font' && attr.localName === 'val')) fonts.add(attr.value);
    }
  }
}

export async function checkPackage(file: FileSnapshot, signal?: AbortSignal, record?: RecordItem, warn: Warn = () => {}) {
  if (!['xlsx', 'pptx', 'hwpx', 'docx'].includes(file.format) && !(file.format === 'xls' && file.bytes[0] === 80)) return;
  const count = directory(file.bytes);
  const zip = await JSZip.loadAsync(file.bytes);
  const files = Object.values(zip.files);
  if (files.length !== count) throw Error();
  const fonts = new Set<string>();
  for (const entry of files) {
    signal?.throwIfAborted();
    if (entry.dir) continue;
    if (entry.unsafeOriginalName && entry.unsafeOriginalName !== entry.name) throw Error();
    const bytes = await checkedBytes(entry, signal);
    if (/\.(xml|rels|hpf)$/i.test(entry.name)) {
      inspectXml(entry.name, bytes, record ?? (() => {}), warn, fonts);
    } else if (record && /(^|\/)(media|BinData|Pictures)\//i.test(entry.name)) {
      record(t('이미지·미디어 · ', 'Image/media · ') + entry.name, bytes.length + ' B · ' + await digest(bytes));
    }
  }
  if (record && fonts.size) {
    if (!document.fonts) return warn(t('기기 글꼴 대체 여부 미확인', 'Device font substitution unverified'));
    const ctx = document.createElement('canvas').getContext('2d');
    if (!ctx) return warn(t('기기 글꼴 측정 불가', 'Device font metrics unavailable'));
    const { localFamily } = await import('./localFonts');
    const { resolveHangulFonts } = await import('./documentFonts');
    const width = (stack: string) => {
      ctx.font = '48px ' + stack;
      return ctx.measureText('한글 양식 가나다 Wwi1 01234').width;
    };
    for (const name of fonts) {
      if (!name || localFamily(name) || /["\\\r\n]/.test(name)) continue;
      if (['serif','monospace','sans-serif'].some(base => width('"' + name + '", ' + base) !== width(base))) continue;
      const family = resolveHangulFonts({ embeddedFamilies: [], requests: [{ source: name, primary: [] }] }, () => false).replace.get(name);
      warn(t('기기 글꼴 미확인 · 대체 가능성 ', 'Device font unconfirmed · possible substitution ') + name + (family ? ' → ' + family : ''));
    }
  }
}
