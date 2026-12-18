import type { fontResolver } from '@silurus/ooxml/docx';
import type { HwpDocument } from '@rhwp/core';

import { activateFont, fontKey, getLocalFonts, localFamily } from './localFonts';
import { getPreviewFontOverrides } from './fontComparison';

// The only font sources are fixed app assets and explicitly imported files.
const bundled = {
  'OpenDocs Myeongjo': {
    names: ['함초롬바탕', 'HCR Batang', '한컴바탕', 'Haansoft Batang', '바탕', 'Batang', '나눔명조', 'Nanum Myeongjo'],
    files: ['NanumMyeongjo-Regular.ttf'],
  },
  'OpenDocs Gothic': {
    names: ['함초롬돋움', 'HCR Dotum', '한컴돋움', 'Haansoft Dotum', '돋움', 'Dotum', '굴림', 'Gulim',
      '맑은 고딕', 'Malgun Gothic', '나눔고딕', 'Nanum Gothic', '본고딕', 'Noto Sans KR'],
    files: ['NotoSansKR-PrintText.woff'],
  },
  'OpenDocs Carlito': {
    names: ['Calibri', 'Calibri Light', 'Carlito'],
    files: ['Carlito-Regular.ttf', 'Carlito-Bold.ttf', 'Carlito-Italic.ttf', 'Carlito-BoldItalic.ttf'],
  },
  'OpenDocs Caladea': {
    names: ['Cambria', 'Caladea'],
    files: ['Caladea-Regular.ttf', 'Caladea-Bold.ttf', 'Caladea-Italic.ttf', 'Caladea-BoldItalic.ttf'],
  },
};
type Family = keyof typeof bundled;
const families = Object.keys(bundled) as Family[];
const substitutions = families.flatMap(use => bundled[use].names.map(name => ({ for: name, use })));
const lookup = new Map(substitutions.map(entry => [entry.for.toLowerCase(), entry.use]));
export function bundledFontFor(name: string) {
  return lookup.get(fontKey(name));
}

type Asset = { data: ArrayBuffer; weight: string; style: string };
const buffers = new Map<Family, Promise<Asset[]>>();
const assets = import.meta.env.SSR ? {} : import.meta.glob<string>('../assets/fonts/*.{woff,ttf}', {
  query: '?url', import: 'default',
});

function fontBytes(family: Family) {
  let data = buffers.get(family);
  if (!data) {
    data = Promise.all(bundled[family].files.map(async file => {
      const url = await assets['../assets/fonts/' + file]();
      const response = await fetch(url);
      if (!response.ok) throw Error('앱 글꼴을 열 수 없습니다.');
      return { data: await response.arrayBuffer(), weight: file.includes('Bold') ? '700' : '400',
        style: file.includes('Italic') ? 'italic' : 'normal' };
    })).catch(error => {
      buffers.delete(family);
      throw error;
    });
    buffers.set(family, data);
  }
  return data;
}

// The shipped, embeddable typeface is separate from private device fonts.
export async function pdfKoreanBytes() {
  return new Uint8Array((await fontBytes('OpenDocs Gothic'))[0].data);
}

// The renderer assigns a new numeric alias each time the same local font
// loads. Compare its stable family and the full authored stack, not that ID.
export function comparableFont(font: string) {
  return font.replace(/["']?ooxml-font-source-\d+-\d+["']?,\s*(?=["']?OpenDocs (?:Myeongjo|Gothic|Carlito|Caladea|Local [0-9a-f]{20})\b)/gi, '');
}

// Use the factory from each format's own entry point. It owns the font-source registry.
// A resolver runs on demand and accepts bytes even when the WebView uses tauri://.
export function officeOptions(resolve: typeof fontResolver) {
  const local = getLocalFonts();
  const overrides = getPreviewFontOverrides();
  const custom = new Map(local.flatMap(font => font.names.map(name => [name, font.family] as const)));
  const overridePairs = overrides.map(({ source, target }) => ({ for: source, use: target }));
  const overrideSources = new Set(overrides.map(o => fontKey(o.source)));
  const aliases = [...custom].filter(([name]) => !overrideSources.has(fontKey(name))).map(([name, use]) => ({ for: name, use }));
  const replacements = [...overridePairs, ...aliases, ...substitutions.filter(entry => !localFamily(entry.for) && !overrideSources.has(fontKey(entry.for)))];
  return {
    workerTimeoutMs: 15_000,
    cjkFallback: 'kr' as const,
    fonts: [resolve(async ({ authoredFamilies, fallbackFamilies }, { signal }) => {
      const requested = new Set([...authoredFamilies, ...fallbackFamilies].map(fontKey));
      for (const { source, target } of overrides) {
        if (requested.has(fontKey(source))) requested.add(fontKey(target));
      }
      const result = [];
      for (const font of local) {
        if (!requested.has(fontKey(font.family)) && !font.names.some(name => requested.has(fontKey(name)))) continue;
        const { data } = await activateFont(font);
        signal.throwIfAborted();
        result.push({ family: font.family, weight: font.weight, style: font.style, data: data.slice(0) });
      }
      for (const family of families) {
        if (!requested.has(family.toLowerCase()) &&
            !bundled[family].names.some(name => requested.has(fontKey(name)) && !localFamily(name))) continue;
        for (const { data, weight, style } of await fontBytes(family)) {
          signal.throwIfAborted();
          // The parser can transfer and detach its input.
          result.push({ family, weight, style, data: data.slice(0) });
        }
      }
      return result;
    }, { substitutions: replacements })],
  };
}

interface Plan {
  embeddedFamilies: string[];
  requests: { source: string; primary: string[]; substitute?: string[]; hancomMissingDefault?: string[] }[];
}
export function resolveHangulFonts(plan: Plan, installed: (name: string) => boolean) {
  const embedded = new Set(plan.embeddedFamilies.map(name => name.toLowerCase()));
  const missing = new Set<string>();
  const replace = new Map<string, string>();
  for (const { source, primary, substitute = [], hancomMissingDefault = [] } of plan.requests.slice(0, 256)) {
    if (!source || /^(?:serif|sans-serif|monospace|system-ui)$/i.test(source)) continue;
    const available = (name: string) => embedded.has(name.toLowerCase()) || installed(name);
    if ([source, ...primary].some(available)) continue;
    const local = [source, ...primary].map(localFamily).find(Boolean);
    if (local) {
      replace.set(source, local);
      continue;
    }
    missing.add(source);
    const family = lookup.get(source.trim().toLowerCase());
    if (family && ![...substitute, ...hancomMissingDefault].some(available)) replace.set(source, family);
  }
  return { missing: [...missing], replace };
}

// FontFaceSet.check() alone reports success even for unknown local families.
function fontProbe(ctx: CanvasRenderingContext2D) {
  const sample = '한글 글꼴 확인 가나다 읽기 Wwi1 01234';
  const cache = new Map<string, boolean>();
  const width = (stack: string) => {
    ctx.font = '48px ' + stack;
    return ctx.measureText(sample).width;
  };
  const stacks = ['serif', 'sans-serif', 'monospace'].map(base => ({ base, width: width(base) }));
  return (name: string) => {
    if (!cache.has(name)) {
      const quoted = name.replace(/["\\\r\n]/g, '');
      cache.set(name, stacks.some(s => Math.abs(width(`"${quoted}", ${s.base}`) - s.width) > 0.01));
    }
    return cache.get(name)!;
  };
}

const loaded = new Map<Family, Promise<void>>();
function loadFace(family: Family) {
  let loading = loaded.get(family);
  if (!loading) {
    loading = fontBytes(family).then(async files => {
      const faces = await Promise.all(files.map(({ data, weight, style }) =>
        new FontFace(family, data, { weight, style }).load()));
      for (const face of faces) document.fonts.add(face);
    }).catch(error => {
      loaded.delete(family);
      throw error;
    });
    loaded.set(family, loading);
  }
  return loading;
}

async function loadFamily(family: string) {
  if (families.includes(family as Family)) return loadFace(family as Family);
  const local = getLocalFonts().filter(f => f.family === family);
  if (!local.length) throw Error('삭제한 글꼴입니다.');
  await Promise.all(local.map(activateFont));
}

// The spreadsheet page planner and cell-fit checks measure text on a separate
// canvas. Put the authored face first, including when it is installed locally.
export async function prepareSheetFonts(names: (string | undefined)[]) {
  if (import.meta.env.SSR || import.meta.env.MODE === 'test' || !document.fonts) return;
  for (const family of new Set(names.map(name => name && (localFamily(name) ?? lookup.get(fontKey(name)))))) {
    if (family) await loadFamily(family).catch(() => {});
  }
}

export function sheetFontStack(name: string) {
  const substitute = lookup.get(fontKey(name));
  const local = localFamily(name);
  const extra = local ? `"${local}", ` : substitute && loaded.has(substitute) ? `"${substitute}", ` : '';
  return `"${name}", ${extra}Arial, Helvetica, "Liberation Sans", sans-serif`;
}

// Only preview/verification instances get this environment. File writers keep
// the original names and metrics, and no installed face is registered over.
export async function prepareHangulFonts(doc: HwpDocument) {
  const empty = { missing: [] as string[], used: [] as string[] };
  if (import.meta.env.SSR || import.meta.env.MODE === 'test' || !document.fonts) return empty;
  try {
    const context = document.createElement('canvas').getContext('2d');
    if (!context) return empty;
    const { missing, replace } = resolveHangulFonts(JSON.parse(doc.getDocumentFontSelectionPlan()), fontProbe(context));
    for (const { source, target } of getPreviewFontOverrides()) {
      replace.set(source, target);
    }
    const used: string[] = [];
    for (const family of new Set(replace.values())) {
      try {
        await loadFamily(family);
        used.push(family);
      } catch {
        for (const [name, target] of replace) if (target === family && !missing.includes(name)) missing.push(name);
      }
    }
    if (used.length) {
      const substitutions = Object.fromEntries([...replace].filter(([, family]) => used.includes(family)));
      doc.setFontEnvironment(JSON.stringify({ id: 'opendocs-local', preserveSourceMetrics: true, substitutions }));
    }
    return { missing, used };
  } catch { return empty; }
}

// The print frame is a separate document. Its SVG text needs the same faces,
// even during an isolated print where there is no parent FontFaceSet.
export async function hangulPrintFontCss(used: readonly string[]) {
  const rules: string[] = [];
  const add = async (family: string, data: ArrayBuffer, weight = '400', style = 'normal') => {
    const url = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result));
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(new Blob([data]));
    });
    rules.push(`@font-face{font-family:"${family}";font-weight:${weight};font-style:${style};src:url("${url}")}`);
  };
  for (const family of used) {
    if (families.includes(family as Family)) {
      for (const { data, weight, style } of await fontBytes(family as Family)) await add(family, data, weight, style);
    } else for (const font of getLocalFonts().filter(f => f.family === family)) {
      await add(font.family, (await activateFont(font)).data, font.weight, font.style);
    }
  }
  return rules.join('\n');
}
