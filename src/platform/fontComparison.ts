import { useSyncExternalStore } from 'react';
import JSZip from 'jszip';
import { t } from '../i18n';
import type { OpenDocument } from '../types/document';
import { bundledFontFor } from './documentFonts';
import { suggestBundledFont, type FontSuggestion } from './fontSuggestions';
import { fontKey, getLocalFonts, localFamily } from './localFonts';
import { parsePackageXml } from '../formats/packageXml';
import { boundedEntry } from '../formats/zipEntry';

export interface DocumentFontUsage {
  name: string;
  status: 'local' | 'bundled-substitute' | 'system-or-missing';
  activeTarget?: string;
  suggestion?: FontSuggestion;
}

export interface FontPreviewMetrics {
  sampleText: string;
  fontSizePx: number;
  columnWidthPx: number;
  beforeWidthPx: number;
  afterWidthPx: number;
  widthDeltaPct: number;
  beforeLines: number;
  afterLines: number;
  ascentDeltaPx: number;
  descentDeltaPx: number;
}

const previewOverrides = new Map<string, { source: string; target: string }>();
const previewListeners = new Set<() => void>();
let previewVersion = 0;

function notifyPreviewListeners() {
  previewVersion++;
  previewListeners.forEach((fn) => fn());
}

export function getPreviewFontOverrides(): ReadonlyArray<{ source: string; target: string }> {
  return [...previewOverrides.values()];
}

export function getPreviewFontOverride(source: string): string | undefined {
  return previewOverrides.get(fontKey(source))?.target;
}

export function setPreviewFontOverride(source: string, target: string | null) {
  const key = fontKey(source);
  if (!key) return;
  if (!target || !target.trim()) {
    if (!previewOverrides.delete(key)) return;
  } else {
    const cleanSource = source.trim();
    const cleanTarget = target.trim();
    const existing = previewOverrides.get(key);
    if (existing?.target === cleanTarget) return;
    previewOverrides.set(key, { source: cleanSource, target: cleanTarget });
  }
  notifyPreviewListeners();
}

export function clearPreviewFontOverrides() {
  if (!previewOverrides.size) return;
  previewOverrides.clear();
  notifyPreviewListeners();
}

export function subscribePreviewFonts(listener: () => void) {
  previewListeners.add(listener);
  return () => { previewListeners.delete(listener); };
}

export function useFontPreviewVersion(): number {
  return useSyncExternalStore(subscribePreviewFonts, () => previewVersion, () => 0);
}

const MAX_FONT_SCAN_BYTES = 24 * 1024 * 1024;
const GENERIC_FONT = /^(?:serif|sans-serif|monospace|cursive|fantasy|system-ui|inherit|initial|unset)$/i;

function addFontName(set: Set<string>, raw: string | null | undefined) {
  if (!raw) return;
  const clean = raw.replace(/^["']|["']$/g, '').trim();
  if (!clean || clean.length > 100 || GENERIC_FONT.test(clean) || /^[\d.+_-]+$/.test(clean)) return;
  set.add(clean);
}

function collectFontAttributes(xmlText: string, tagsAndAttrs: Array<[string, string[]]>, out: Set<string>) {
  const doc = parsePackageXml(xmlText);
  if (doc.getElementsByTagName('parsererror').length) return;
  for (const [tag, attrs] of tagsAndAttrs) {
    for (const el of Array.from(doc.getElementsByTagNameNS('*', tag))) {
      for (const attr of attrs) {
        addFontName(out, el.getAttribute(attr) ?? el.getAttributeNS('*', attr));
      }
    }
  }
}

export async function inspectPackageFontNames(format: 'docx' | 'hwpx' | 'pptx' | 'xlsx', bytes: Uint8Array): Promise<string[]> {
  if (!bytes.length || bytes.length > MAX_FONT_SCAN_BYTES) return [];
  const names = new Set<string>();
  const controller = new AbortController();
  const zip = await JSZip.loadAsync(bytes).catch(() => null);
  if (!zip) return [];

  const readXml = async (path: string) => {
    const entry = zip.files[path];
    if (!entry || entry.dir) return '';
    const data = await boundedEntry(entry, 4 * 1024 * 1024, controller.signal);
    return new TextDecoder().decode(data);
  };

  if (format === 'docx') {
    for (const path of ['word/fontTable.xml', 'word/styles.xml', 'word/document.xml', 'word/theme/theme1.xml']) {
      const text = await readXml(path).catch(() => '');
      if (!text) continue;
      collectFontAttributes(text, [
        ['font', ['w:name', 'name']],
        ['rFonts', ['w:ascii', 'ascii', 'w:eastAsia', 'eastAsia', 'w:hAnsi', 'hAnsi', 'w:cs', 'cs']],
        ['latin', ['typeface']],
        ['ea', ['typeface']],
      ], names);
    }
  } else if (format === 'hwpx') {
    const header = await readXml('Contents/header.xml').catch(() => '');
    if (header) {
      collectFontAttributes(header, [['font', ['face']], ['fontface', ['lang']]], names);
    }
  } else if (format === 'pptx') {
    const paths = Object.keys(zip.files)
      .filter((p) => /^(?:ppt\/theme\/theme\d+\.xml|ppt\/slides\/slide\d+\.xml|ppt\/slideMasters\/slideMaster\d+\.xml)$/i.test(p))
      .slice(0, 12);
    for (const path of paths) {
      const text = await readXml(path).catch(() => '');
      if (!text) continue;
      collectFontAttributes(text, [['latin', ['typeface']], ['ea', ['typeface']], ['cs', ['typeface']]], names);
    }
  } else if (format === 'xlsx') {
    const styles = await readXml('xl/styles.xml').catch(() => '');
    if (styles) {
      collectFontAttributes(styles, [['name', ['val']]], names);
    }
  }
  return [...names].slice(0, 64);
}

export function classifyDocumentFonts(names: readonly string[]): DocumentFontUsage[] {
  const seen = new Set<string>();
  const rows: DocumentFontUsage[] = [];
  for (const raw of names) {
    const name = raw.trim();
    const key = fontKey(name);
    if (!key || seen.has(key)) continue;
    seen.add(key);
    const local = localFamily(name);
    const preview = getPreviewFontOverride(name);
    const bundled = bundledFontFor(name);
    if (local) {
      rows.push({ name, status: 'local', activeTarget: preview ?? local });
    } else if (bundled) {
      rows.push({ name, status: 'bundled-substitute', activeTarget: preview ?? bundled, suggestion: suggestBundledFont([name]) });
    } else {
      rows.push({ name, status: 'system-or-missing', activeTarget: preview, suggestion: suggestBundledFont([name]) });
    }
  }
  return rows;
}

export async function inspectActiveDocumentFonts(doc: OpenDocument | null | undefined): Promise<DocumentFontUsage[]> {
  if (!doc) return [];
  const names = new Set<string>();
  if (doc.payload.kind === 'rich') {
    const { originalFormat, originalBytes, html } = doc.payload.data;
    if (originalBytes && (originalFormat === 'docx' || originalFormat === 'hwpx')) {
      for (const f of await inspectPackageFontNames(originalFormat, originalBytes)) names.add(f);
    }
    if (!names.size && html) {
      for (const match of html.matchAll(/font-family\s*:\s*([^;"']+)/gi)) {
        for (const part of match[1].split(',')) addFontName(names, part);
      }
    }
  } else if (doc.payload.kind === 'presentation' && doc.payload.data.originalBytes) {
    for (const f of await inspectPackageFontNames('pptx', doc.payload.data.originalBytes)) names.add(f);
  } else if (doc.payload.kind === 'spreadsheet' && doc.format === 'xlsx' && doc.payload.data.originalBytes) {
    for (const f of await inspectPackageFontNames('xlsx', doc.payload.data.originalBytes)) names.add(f);
  }
  return classifyDocumentFonts([...names]);
}

export function extractFontSampleExcerpt(doc: OpenDocument | null | undefined): string {
  const fallback = t(
    '가나다라마바사 대한민국 계약서·신청서 작성 예문 1,234,567원 ABCabc 2026-12-18',
    'The quick brown fox jumps over 1,234,567 lazy dogs · 한글 글꼴 비교 예문 2026',
  );
  if (!doc) return fallback;
  let text = '';
  if (doc.payload.kind === 'rich') {
    if (doc.payload.data.native?.paragraphs.length) {
      text = doc.payload.data.native.paragraphs.map(p => p.text.trim()).filter(Boolean).slice(0, 3).join(' ');
    } else {
      text = doc.payload.data.html.replace(/<[^>]+>/g, ' ');
    }
  } else if (doc.payload.kind === 'presentation') {
    text = doc.payload.data.slides.flatMap(s => s.elements.map(e => e.text ?? '')).filter(Boolean).slice(0, 4).join(' ');
  } else if (doc.payload.kind === 'spreadsheet') {
    const first = doc.payload.data.sheets[0];
    if (first) text = Object.values(first.cells).map(c => c.raw).filter(Boolean).slice(0, 8).join(' ');
  } else if (doc.payload.kind === 'text') {
    text = doc.payload.data.content;
  }
  const normalized = text.replace(/\s+/g, ' ').trim().slice(0, 140);
  return normalized.length >= 6 ? normalized : fallback;
}

function estimateLines(text: string, measure: (segment: string) => number, maxWidth: number): number {
  const limit = Math.max(40, maxWidth);
  let lines = 1;
  let current = '';
  for (const ch of text) {
    if (ch === '\n') {
      lines++;
      current = '';
      continue;
    }
    const candidate = current + ch;
    if (current && measure(candidate) > limit) {
      lines++;
      current = ch.trim() ? ch : '';
    } else {
      current = candidate;
    }
  }
  return lines;
}

export function formatFontStack(family: string): string {
  const clean = family.replace(/["\\\r\n;{}]/g, '').trim() || 'sans-serif';
  if (GENERIC_FONT.test(clean)) return clean;
  return `"${clean}", sans-serif`;
}

let sharedMeasureCtx: CanvasRenderingContext2D | null | undefined;
function getMeasureContext(): CanvasRenderingContext2D | null {
  if (typeof document === 'undefined') return null;
  if (sharedMeasureCtx === undefined) {
    const canvas = document.createElement('canvas');
    canvas.width = 1;
    canvas.height = 1;
    sharedMeasureCtx = canvas.getContext('2d');
  }
  return sharedMeasureCtx;
}

export function measureSubstituteMetrics(
  originalFamily: string,
  substituteFamily: string,
  sampleText: string,
  fontSizePx = 16,
  columnWidthPx = 360,
): FontPreviewMetrics {
  const text = sampleText || '한글 Abc 123';
  const ctx = getMeasureContext();
  const measureFor = (family: string) => {
    const stack = formatFontStack(family);
    const localMatch = getLocalFonts().find(f => fontKey(f.family) === fontKey(family) || f.names.some(n => fontKey(n) === fontKey(family)));
    const fontPrefix = localMatch ? `${localMatch.style} ${localMatch.weight} ` : '';
    return (segment: string) => {
      if (!ctx) return segment.length * fontSizePx * 0.56;
      ctx.font = `${fontPrefix}${fontSizePx}px ${stack}`;
      const metrics = ctx.measureText(segment);
      const w = metrics.width;
      if (Number.isFinite(w) && w > 0) return w;
      return segment.length * fontSizePx * 0.56;
    };
  };

  const measureBefore = measureFor(originalFamily);
  const measureAfter = measureFor(substituteFamily);
  const beforeWidthPx = measureBefore(text);
  const afterWidthPx = measureAfter(text);
  const widthDeltaPct = beforeWidthPx > 0 ? ((afterWidthPx - beforeWidthPx) / beforeWidthPx) * 100 : 0;

  let ascentDeltaPx = 0;
  let descentDeltaPx = 0;
  if (ctx) {
    ctx.font = `${fontSizePx}px ${formatFontStack(originalFamily)}`;
    const mA = ctx.measureText(text);
    ctx.font = `${fontSizePx}px ${formatFontStack(substituteFamily)}`;
    const mB = ctx.measureText(text);
    if (typeof mA.actualBoundingBoxAscent === 'number' && typeof mB.actualBoundingBoxAscent === 'number') {
      ascentDeltaPx = mB.actualBoundingBoxAscent - mA.actualBoundingBoxAscent;
    }
    if (typeof mA.actualBoundingBoxDescent === 'number' && typeof mB.actualBoundingBoxDescent === 'number') {
      descentDeltaPx = mB.actualBoundingBoxDescent - mA.actualBoundingBoxDescent;
    }
  }

  return {
    sampleText: text,
    fontSizePx,
    columnWidthPx,
    beforeWidthPx,
    afterWidthPx,
    widthDeltaPct,
    beforeLines: estimateLines(text, measureBefore, columnWidthPx),
    afterLines: estimateLines(text, measureAfter, columnWidthPx),
    ascentDeltaPx,
    descentDeltaPx,
  };
}
