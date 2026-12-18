import { requiredXml } from './zipEntry';
import JSZip from 'jszip';
import { anchorParagraph, nativeDocument, type ParagraphAnchor } from './nativeRich';
import type { RichDocumentModel } from '../types/document';
import { inspectOfficePreservedFeatures } from './officeFeatures';

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

interface HwpxCharStyle {
  letterSpacing?: number;
  highlight?: boolean;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  height?: number; // in HWP units (1000 = 10pt)
  monospace?: boolean;
}

interface HwpxParaStyle {
  align?: 'left' | 'center' | 'right' | 'justify';
  lineHeight?: string;
  isRule?: boolean;
}

function getLocalElements(root: Document | Element, localName: string): Element[] {
  const out: Element[] = [];
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === localName) out.push(all[i]);
  }
  return out;
}

function getDirectChildren(el: Element, localName: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < el.children.length; i++) {
    if (el.children[i].localName === localName) out.push(el.children[i]);
  }
  return out;
}

function mimeFromExt(path: string): string {
  const ext = path.toLowerCase().split('.').pop() ?? '';
  if (ext === 'png') return 'image/png';
  if (ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
  if (ext === 'gif') return 'image/gif';
  if (ext === 'webp') return 'image/webp';
  return 'image/png';
}

export async function parseHwpx(bytes: Uint8Array): Promise<RichDocumentModel> {
  const warnings: string[] = [];
  const anchors: ParagraphAnchor[] = [];
  const zip = await JSZip.loadAsync(bytes);

  const charStyles = new Map<string, HwpxCharStyle>();
  const paraStyles = new Map<string, HwpxParaStyle>();
  const binDataMap = new Map<string, string>(); // binaryItemIDRef -> data URL

  // Parse Contents/content.hpf manifest for BinData image references
  const hpfFile = zip.file('Contents/content.hpf') ?? zip.file('contents/content.hpf');
  if (hpfFile) {
    const hpfXml = await hpfFile.async('string');
    const hpfDoc = new DOMParser().parseFromString(hpfXml, 'application/xml');
    for (const item of getLocalElements(hpfDoc, 'item')) {
      const id = item.getAttribute('id');
      const href = item.getAttribute('href');
      if (!id || !href) continue;
      if (/^BinData\//i.test(href) || /\.(png|jpe?g|gif|webp)$/i.test(href)) {
        const binFile = zip.file(href) ?? zip.file(`Contents/${href}`);
        if (binFile) {
          const b64 = await binFile.async('base64');
          const mime = item.getAttribute('media-type') || mimeFromExt(href);
          binDataMap.set(id, `data:${mime};base64,${b64}`);
        }
      }
    }
  }
  // Also index BinData/* by basename without extension as fallback
  for (const name of Object.keys(zip.files)) {
    if (/^BinData\/.+\.(png|jpe?g|gif|webp)$/i.test(name)) {
      const stem = name.replace(/^BinData\//i, '').replace(/\.[^.]+$/, '');
      if (!binDataMap.has(stem)) {
        const f = zip.file(name);
        if (f) {
          const b64 = await f.async('base64');
          binDataMap.set(stem, `data:${mimeFromExt(name)};base64,${b64}`);
        }
      }
    }
  }

  // Parse Contents/header.xml for font, borderFill, charPr & paraPr style definitions
  const headerFile = zip.file('Contents/header.xml') ?? zip.file('contents/header.xml');
  if (headerFile) {
    const headerXml = await headerFile.async('string');
    const headerDoc = new DOMParser().parseFromString(headerXml, 'application/xml');

    const monoFontIds = new Set<string>();
    for (const fontEl of getLocalElements(headerDoc, 'font')) {
      const id = fontEl.getAttribute('id');
      const face = fontEl.getAttribute('face') ?? '';
      if (id && /consolas|courier|mono|d2coding|menlo/i.test(face)) {
        monoFontIds.add(id);
      }
    }

    const bottomRuleBorderIds = new Set<string>();
    for (const bf of getLocalElements(headerDoc, 'borderFill')) {
      const id = bf.getAttribute('id');
      if (!id) continue;
      const bottom = getDirectChildren(bf, 'bottomBorder')[0];
      const top = getDirectChildren(bf, 'topBorder')[0];
      const left = getDirectChildren(bf, 'leftBorder')[0];
      const right = getDirectChildren(bf, 'rightBorder')[0];
      const hasBottom = Boolean(bottom && bottom.getAttribute('type') !== 'NONE');
      const hasOthers =
        (top && top.getAttribute('type') !== 'NONE') ||
        (left && left.getAttribute('type') !== 'NONE') ||
        (right && right.getAttribute('type') !== 'NONE');
      if (hasBottom && !hasOthers) {
        bottomRuleBorderIds.add(id);
      }
    }

    for (const cp of getLocalElements(headerDoc, 'charPr')) {
      const id = cp.getAttribute('id');
      if (!id) continue;
      const height = Number(cp.getAttribute('height') ?? '1000');
      const color = cp.getAttribute('textColor');
      const shadeColor = (cp.getAttribute('shadeColor') ?? '').toUpperCase();
      const fontRefEl = getDirectChildren(cp, 'fontRef')[0];
      const hangulFontId = fontRefEl?.getAttribute('hangul') ?? '';
      const latinFontId = fontRefEl?.getAttribute('latin') ?? '';
      const bold = getDirectChildren(cp, 'bold').length > 0;
      const italic = getDirectChildren(cp, 'italic').length > 0;
      const underlineEl = getDirectChildren(cp, 'underline')[0];
      const underline = Boolean(underlineEl && underlineEl.getAttribute('type') !== 'NONE');
      const strikeEl = getDirectChildren(cp, 'strikeout')[0];
      const strike = Boolean(strikeEl && strikeEl.getAttribute('shape') !== 'NONE');
      const monospace =
        monoFontIds.has(hangulFontId) ||
        monoFontIds.has(latinFontId) ||
        shadeColor === '#F4F4F5';
      const spacing = getDirectChildren(cp, 'spacing')[0];
      charStyles.set(id, {
        letterSpacing: Number(spacing?.getAttribute('hangul') ?? 0) * height / 10000,
        highlight: shadeColor === '#FFFF00',
        bold,
        italic,
        underline,
        strike,
        height,
        monospace,
        color: color && color !== '#000000' && color.startsWith('#') ? color : undefined,
      });
    }

    for (const pp of getLocalElements(headerDoc, 'paraPr')) {
      const id = pp.getAttribute('id');
      if (!id) continue;
      const alignEl = getDirectChildren(pp, 'align')[0];
      const h = alignEl?.getAttribute('horizontal')?.toUpperCase();
      let align: HwpxParaStyle['align'];
      if (h === 'CENTER') align = 'center';
      else if (h === 'RIGHT') align = 'right';
      else if (h === 'JUSTIFY') align = 'justify';

      let lineHeight: string | undefined;
      const lsEl = getLocalElements(pp, 'lineSpacing')[0];
      if (lsEl?.getAttribute('type')?.toUpperCase() === 'PERCENT') {
        const val = Number(lsEl.getAttribute('value') ?? '160');
        if (Number.isFinite(val) && val > 0 && Math.abs(val - 160) >= 5) {
          lineHeight = String(Math.round(val) / 100);
        }
      }

      const borderEl = getDirectChildren(pp, 'border')[0];
      const bfId = borderEl?.getAttribute('borderFillIDRef');
      const isRule = Boolean(bfId && bottomRuleBorderIds.has(bfId));

      paraStyles.set(id, { align, lineHeight, isRule });
    }
  }

  // Locate all Contents/section*.xml in order
  const sectionPaths = Object.keys(zip.files)
    .filter((name) => /^contents\/section\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const na = Number(a.match(/section(\d+)/i)?.[1] ?? 0);
      const nb = Number(b.match(/section(\d+)/i)?.[1] ?? 0);
      return na - nb;
    });

  if (sectionPaths.some((path, i) => path.toLowerCase() !== 'contents/section' + i + '.xml'))
    throw Error('HWPX 본문 구역 번호가 이어지지 않습니다. 원본을 다시 받아 주세요.');
  if (sectionPaths.length === 0) {
    throw new Error('유효한 HWPX 문서가 아닙니다 (Contents/section0.xml 없음).');
  }

  let headerText = '';
  let footerText = '';

  const extractSubListPlain = (el: Element): string => {
    const tNodes = getLocalElements(el, 't');
    return tNodes
      .map((t) => t.textContent ?? '')
      .join(' ')
      .trim();
  };

  let sectionIndex = 0;
  const renderParagraph = (pEl: Element): string => {
    const anchorIndex = anchors.length;
    const paraPrId = pEl.getAttribute('paraPrIDRef') ?? '';
    const pStyle = paraStyles.get(paraPrId);
    const styleParts: string[] = [];
    if (pStyle?.align) styleParts.push(`text-align: ${pStyle.align}`);
    if (pStyle?.lineHeight) styleParts.push(`line-height: ${pStyle.lineHeight}`);
    const pStyleAttr = styleParts.length > 0 ? ` style="${styleParts.join('; ')}"` : '';

    let maxHeight = 1000;
    let hasTextRun = false;
    let allBold = true;
    let allMonospace = true;
    const rawCodeParts: string[] = [];
    const parts: string[] = [];
    const blockExtras: string[] = [];

    for (const run of getDirectChildren(pEl, 'run')) {
      const charPrId = run.getAttribute('charPrIDRef') ?? '';
      const cStyle = charStyles.get(charPrId);
      if (cStyle?.height && cStyle.height > maxHeight) {
        maxHeight = cStyle.height;
      }

      for (let i = 0; i < run.children.length; i++) {
        const child = run.children[i];
        if (child.localName === 't') {
          const rawStr = child.textContent ?? '';
          let txt = escapeHtml(rawStr);
          if (!txt) continue;
          if (rawStr.trim().length > 0) {
            hasTextRun = true;
            if (!cStyle?.bold) allBold = false;
            if (!cStyle?.monospace) allMonospace = false;
          }
          rawCodeParts.push(rawStr);
          if (cStyle?.letterSpacing) txt = `<span style="letter-spacing: ${cStyle.letterSpacing}pt">${txt}</span>`;
          if (cStyle?.monospace) txt = `<code>${txt}</code>`;
          if (cStyle?.color) txt = `<span style="color: ${cStyle.color}">${txt}</span>`;
          if (cStyle?.highlight) txt = `<mark>${txt}</mark>`;
          if (cStyle?.strike) txt = `<s>${txt}</s>`;
          if (cStyle?.underline) txt = `<u>${txt}</u>`;
          if (cStyle?.italic) txt = `<em>${txt}</em>`;
          if (cStyle?.bold) txt = `<strong>${txt}</strong>`;
          parts.push(txt);
        } else if (child.localName === 'tbl') {
          blockExtras.push(renderTable(child));
        } else if (child.localName === 'pic') {
          const imgEl = getLocalElements(child, 'img')[0];
          const ref = imgEl?.getAttribute('binaryItemIDRef');
          if (ref && binDataMap.has(ref)) {
            parts.push(`<img src="${binDataMap.get(ref)}" alt="한글 문서 이미지" />`);
          }
        } else if (child.localName === 'ctrl') {
          const hdr = getDirectChildren(child, 'header')[0];
          if (hdr && !headerText) headerText = extractSubListPlain(hdr);
          const ftr = getDirectChildren(child, 'footer')[0];
          if (ftr && !footerText) footerText = extractSubListPlain(ftr);
        }
      }
    }

    const inner = parts.join('');
    if (pStyle?.isRule && !inner && blockExtras.length === 0) {
      return '<hr />';
    }
    if (hasTextRun && allMonospace && blockExtras.length === 0) {
      anchors.push(anchorParagraph(pEl, sectionPaths[sectionIndex], sectionIndex));
      return `<pre><code>${escapeHtml(rawCodeParts.join(''))}</code></pre>`;
    }

    let blockHtml = '';
    if (inner || blockExtras.length === 0) {
      let tag = 'p';
      if (hasTextRun && allBold) {
        if (maxHeight >= 1800) tag = 'h1';
        else if (maxHeight >= 1400) tag = 'h2';
        else if (maxHeight >= 1200) tag = 'h3';
      }

      if (tag === 'p' && inner) {
        const sizedParts: string[] = [];
        for (const run of getDirectChildren(pEl, 'run')) {
          const charPrId = run.getAttribute('charPrIDRef') ?? '';
          const cStyle = charStyles.get(charPrId);
          for (let i = 0; i < run.children.length; i++) {
            const child = run.children[i];
            if (child.localName === 't') {
              let txt = escapeHtml(child.textContent ?? '');
              if (!txt) continue;
              if (cStyle?.letterSpacing) txt = `<span style="letter-spacing: ${cStyle.letterSpacing}pt">${txt}</span>`;
              if (cStyle?.monospace) txt = `<code>${txt}</code>`;
              if (cStyle?.height && cStyle.height !== 1000) {
                const pt = Math.round(cStyle.height / 10) / 10;
                txt = `<span style="font-size: ${pt}pt">${txt}</span>`;
              }
              if (cStyle?.color) txt = `<span style="color: ${cStyle.color}">${txt}</span>`;
              if (cStyle?.highlight) txt = `<mark>${txt}</mark>`;
              if (cStyle?.strike) txt = `<s>${txt}</s>`;
              if (cStyle?.underline) txt = `<u>${txt}</u>`;
              if (cStyle?.italic) txt = `<em>${txt}</em>`;
              if (cStyle?.bold) txt = `<strong>${txt}</strong>`;
              sizedParts.push(txt);
            } else if (child.localName === 'pic') {
              const imgEl = getLocalElements(child, 'img')[0];
              const ref = imgEl?.getAttribute('binaryItemIDRef');
              if (ref && binDataMap.has(ref)) {
                sizedParts.push(`<img src="${binDataMap.get(ref)}" alt="한글 문서 이미지" />`);
              }
            }
          }
        }
        blockHtml = `<p${pStyleAttr}>${sizedParts.join('')}</p>`;
      } else {
        blockHtml = `<${tag}${pStyleAttr}>${inner}</${tag}>`;
      }
    }
    if (blockHtml) anchors.splice(anchorIndex, 0, anchorParagraph(pEl, sectionPaths[sectionIndex], sectionIndex));
    return [blockHtml, ...blockExtras].filter(Boolean).join('\n');
  };

  const renderTable = (tblEl: Element): string => {
    const rows = getDirectChildren(tblEl, 'tr');
    const trHtml = rows
      .map((tr, rIdx) => {
        const cells = getDirectChildren(tr, 'tc');
        const tcHtml = cells
          .map((tc) => {
            const isHeader = rIdx === 0 || tc.getAttribute('header') === '1';
            const cellTag = isHeader ? 'th' : 'td';
            const spanEl = getDirectChildren(tc, 'cellSpan')[0];
            const colSpan = Math.max(1, Number(spanEl?.getAttribute('colSpan') ?? '1'));
            const rowSpan = Math.max(1, Number(spanEl?.getAttribute('rowSpan') ?? '1'));
            const attrs: string[] = [];
            if (colSpan > 1) attrs.push(`colspan="${colSpan}"`);
            if (rowSpan > 1) attrs.push(`rowspan="${rowSpan}"`);
            const attrStr = attrs.length > 0 ? ` ${attrs.join(' ')}` : '';

            const subList = getDirectChildren(tc, 'subList')[0];
            const ps = subList ? getDirectChildren(subList, 'p') : getDirectChildren(tc, 'p');
            const inner = ps.map(renderParagraph).join('');
            return `<${cellTag}${attrStr}>${inner || '<p></p>'}</${cellTag}>`;
          })
          .join('');
        return `<tr>${tcHtml}</tr>`;
      })
      .join('');
    return `<table><tbody>${trHtml}</tbody></table>`;
  };

  const blocks: string[] = [];
  for (sectionIndex = 0; sectionIndex < sectionPaths.length; sectionIndex++) {
    const path = sectionPaths[sectionIndex];
    const doc = await requiredXml(zip, path, 'sec');
    if (!getDirectChildren(doc.documentElement, 'p').length)
      throw Error('HWPX 본문 문단을 찾지 못했습니다. (' + path + ')');
    const secRoot = doc.documentElement;
    for (const pEl of getDirectChildren(secRoot, 'p')) {
      blocks.push(renderParagraph(pEl));
    }
  }

  const originalCopy = new Uint8Array(bytes);
  const preservedFeatures = await inspectOfficePreservedFeatures('hwpx', originalCopy);

  return {
    html: blocks.join('\n') || '<p></p>',
    native: nativeDocument(originalCopy, anchors, blocks.join('\n') || '<p></p>'),
    headerText: headerText || undefined,
    footerText: footerText || undefined,
    warnings,
    originalFormat: 'hwpx',
    originalBytes: originalCopy,
    preservedFeatures,
  };
}

interface HwpxRunItem {
  kind: 'text' | 'image';
  text?: string;
  charPrId: number;
  imageId?: string;
}

interface EmbeddedImageItem {
  id: string;
  href: string;
  mime: string;
  bytes: Uint8Array;
}

function decodeDataUrlImage(dataUrl: string): { bytes: Uint8Array; ext: string; mime: string } | null {
  const m = dataUrl.match(/^data:image\/(png|jpeg|jpg|gif|webp);base64,(.+)$/i);
  if (!m) return null;
  const rawType = m[1].toLowerCase();
  const ext = rawType === 'jpeg' ? 'jpg' : rawType;
  const mime = rawType === 'jpg' ? 'image/jpeg' : `image/${rawType}`;
  const bin = atob(m[2]);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return { bytes, ext, mime };
}

function parseCssFontSizeToHwpUnit(raw?: string): number | null {
  if (!raw) return null;
  const trimmed = raw.trim().toLowerCase();
  const ptMatch = trimmed.match(/^(\d+(?:\.\d+)?)\s*pt$/);
  if (ptMatch) {
    return Math.max(500, Math.min(7200, Math.round(Number(ptMatch[1]) * 100)));
  }
  const pxMatch = trimmed.match(/^(\d+(?:\.\d+)?)\s*px$/);
  if (pxMatch) {
    return Math.max(500, Math.min(7200, Math.round(Number(pxMatch[1]) * 0.75 * 100)));
  }
  return null;
}

function parseCssLineHeightToPercent(raw?: string): number {
  if (!raw) return 160;
  const trimmed = raw.trim();
  const pctMatch = trimmed.match(/^(\d+(?:\.\d+)?)%$/);
  if (pctMatch) {
    return Math.max(100, Math.min(300, Math.round(Number(pctMatch[1]))));
  }
  const num = Number(trimmed);
  if (!Number.isNaN(num) && num > 0) {
    const scaled = num <= 10 ? num * 100 : num;
    return Math.max(100, Math.min(300, Math.round(scaled)));
  }
  return 160;
}

/**
 * Generates a valid KS X 6101 (OWPML) .hwpx archive from Rich Text HTML,
 * preserving merged table cells (colSpan/rowSpan), embedded images (BinData),
 * inline formatting, font sizes, line spacing, code blocks, rules, alignment, and headers/footers.
 */
export async function serializeHwpx(
  html: string,
  options?: { headerText?: string; footerText?: string; originalBytes?: Uint8Array },
): Promise<Uint8Array> {
  const dom = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
  const embeddedImages: EmbeddedImageItem[] = [];

  // Dynamic charPr registry so combinations of bold/italic/underline/strike/color/height/monospace preserve faithfully
  const charPrList: Array<{
    id: number;
    height: number;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strike: boolean;
    color: string;
    monospace: boolean;
    shadeColor: string;
  }> = [
    {
      id: 0,
      height: 1000,
      bold: false,
      italic: false,
      underline: false,
      strike: false,
      color: '#000000',
      monospace: false,
      shadeColor: 'none',
    },
  ];
  const charPrKeyMap = new Map<string, number>([['1000|0|0|0|0|#000000|0|none', 0]]);

  const getCharPrId = (spec: {
    height: number;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strike: boolean;
    color: string;
    monospace: boolean;
    shadeColor: string;
  }): number => {
    const key = `${spec.height}|${spec.bold ? 1 : 0}|${spec.italic ? 1 : 0}|${spec.underline ? 1 : 0}|${spec.strike ? 1 : 0}|${spec.color}|${spec.monospace ? 1 : 0}|${spec.shadeColor}`;
    const existing = charPrKeyMap.get(key);
    if (existing !== undefined) return existing;
    const id = charPrList.length;
    charPrList.push({ id, ...spec });
    charPrKeyMap.set(key, id);
    return id;
  };

  const paraPrList: Array<{
    id: number;
    horizontal: 'LEFT' | 'CENTER' | 'RIGHT' | 'JUSTIFY';
    lineSpacing: number;
    bottomBorder: boolean;
  }> = [{ id: 0, horizontal: 'LEFT', lineSpacing: 160, bottomBorder: false }];
  const paraPrKeyMap = new Map<string, number>([['LEFT|160|0', 0]]);

  const getParaPrId = (
    el?: HTMLElement,
    opts?: { bottomBorder?: boolean },
  ): number => {
    const a = el?.style?.textAlign;
    const horizontal: 'LEFT' | 'CENTER' | 'RIGHT' | 'JUSTIFY' =
      a === 'center'
        ? 'CENTER'
        : a === 'right'
          ? 'RIGHT'
          : a === 'justify'
            ? 'JUSTIFY'
            : 'LEFT';
    const lineSpacing = parseCssLineHeightToPercent(el?.style?.lineHeight);
    const bottomBorder = Boolean(opts?.bottomBorder);
    const key = `${horizontal}|${lineSpacing}|${bottomBorder ? 1 : 0}`;
    const existing = paraPrKeyMap.get(key);
    if (existing !== undefined) return existing;
    const id = paraPrList.length;
    paraPrList.push({ id, horizontal, lineSpacing, bottomBorder });
    paraPrKeyMap.set(key, id);
    return id;
  };

  const getAlignedParaPrId = (
    horizontal: 'LEFT' | 'CENTER' | 'RIGHT' | 'JUSTIFY',
    lineSpacing = 160,
  ): number => {
    const key = `${horizontal}|${lineSpacing}|0`;
    const existing = paraPrKeyMap.get(key);
    if (existing !== undefined) return existing;
    const id = paraPrList.length;
    paraPrList.push({ id, horizontal, lineSpacing, bottomBorder: false });
    paraPrKeyMap.set(key, id);
    return id;
  };

  const normalizeColor = (c?: string): string => {
    if (!c) return '#000000';
    const trimmed = c.trim();
    if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) return trimmed.toUpperCase();
    const m = trimmed.match(/^rgb\(\s*(\d+),\s*(\d+),\s*(\d+)\s*\)$/i);
    if (m) {
      const h = (n: string) => Number(n).toString(16).padStart(2, '0').toUpperCase();
      return `#${h(m[1])}${h(m[2])}${h(m[3])}`;
    }
    return '#000000';
  };

  const extractRuns = (
    node: Node,
    baseSpec: {
      height: number;
      bold: boolean;
      italic: boolean;
      underline: boolean;
      strike: boolean;
      color: string;
      monospace: boolean;
      shadeColor: string;
    },
  ): HwpxRunItem[] => {
    if (node.nodeType === Node.TEXT_NODE) {
      const text = node.textContent ?? '';
      if (!text) return [];
      return [{ kind: 'text', text, charPrId: getCharPrId(baseSpec) }];
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return [];
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();
    if (tag === 'br') return [{ kind: 'text', text: '\n', charPrId: getCharPrId(baseSpec) }];
    if (tag === 'img') {
      const src = el.getAttribute('src') ?? '';
      const decoded = decodeDataUrlImage(src);
      if (decoded) {
        const idx = embeddedImages.length + 1;
        const id = `image${idx}`;
        embeddedImages.push({
          id,
          href: `BinData/${id}.${decoded.ext}`,
          mime: decoded.mime,
          bytes: decoded.bytes,
        });
        return [{ kind: 'image', charPrId: 0, imageId: id }];
      }
      return [];
    }

    const parsedHeight = parseCssFontSizeToHwpUnit(el.style?.fontSize);
    const isCodeTag = tag === 'code' || tag === 'pre';
    const nextSpec = {
      height: parsedHeight ?? baseSpec.height,
      bold: baseSpec.bold || tag === 'strong' || tag === 'b',
      italic: baseSpec.italic || tag === 'em' || tag === 'i',
      underline: baseSpec.underline || tag === 'u',
      strike: baseSpec.strike || tag === 's' || tag === 'del' || tag === 'strike',
      color: el.style?.color ? normalizeColor(el.style.color) : baseSpec.color,
      monospace: baseSpec.monospace || isCodeTag,
      shadeColor: isCodeTag ? '#F4F4F5' : tag === 'mark' ? '#FFFF00' : baseSpec.shadeColor,
    };

    const out: HwpxRunItem[] = [];
    for (let i = 0; i < el.childNodes.length; i++) {
      out.push(...extractRuns(el.childNodes[i], nextSpec));
    }
    return out;
  };

  let nextId = 1000;
  const renderHwpxParagraph = (
    runs: HwpxRunItem[],
    paraPrId = 0,
    extraCtrlXml = '',
  ): string => {
    const pId = nextId++;
    const runsXml =
      runs.length > 0
        ? runs
            .map((r) => {
              if (r.kind === 'image' && r.imageId) {
                const picId = nextId++;
                return `<hp:run charPrIDRef="0"><hp:pic id="${picId}" zOrder="0" numberingType="PICTURE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" href="" groupLevel="0" instid="${picId}" reverse="0"><hp:sz width="28000" widthRelTo="ABSOLUTE" height="18000" heightRelTo="ABSOLUTE" protect="0"/><hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/><hc:img binaryItemIDRef="${r.imageId}" bright="0" contrast="0" effect="REAL_PIC" alpha="0"/></hp:pic></hp:run>`;
              }
              return `<hp:run charPrIDRef="${r.charPrId}"><hp:t>${escapeXml(r.text ?? '')}</hp:t></hp:run>`;
            })
            .join('')
        : `<hp:run charPrIDRef="0"><hp:t></hp:t></hp:run>`;
    return `<hp:p id="${pId}" paraPrIDRef="${paraPrId}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">${extraCtrlXml}${runsXml}</hp:p>`;
  };

  const renderHwpxTable = (tblEl: HTMLElement): string => {
    const trNodes = Array.from(tblEl.querySelectorAll('tr'));
    const rowCount = trNodes.length;

    // Compute occupied grid cells so colAddr / rowAddr respect colSpan and rowSpan accurately
    const occupied = new Set<string>();
    let maxColCount = 1;

    const parsedRows: Array<
      Array<{
        cell: HTMLElement;
        colAddr: number;
        rowAddr: number;
        colSpan: number;
        rowSpan: number;
        isHeader: boolean;
      }>
    > = [];

    trNodes.forEach((tr, rIdx) => {
      const cellEls = Array.from(tr.children).filter(
        (c) => c.tagName.toLowerCase() === 'td' || c.tagName.toLowerCase() === 'th',
      ) as HTMLElement[];
      const rowEntries: (typeof parsedRows)[number] = [];
      let colCursor = 0;

      for (const cell of cellEls) {
        while (occupied.has(`${rIdx}:${colCursor}`)) colCursor++;
        const colSpan = Math.max(1, Number(cell.getAttribute('colspan') ?? '1'));
        const rowSpan = Math.max(1, Number(cell.getAttribute('rowspan') ?? '1'));
        for (let dr = 0; dr < rowSpan; dr++) {
          for (let dc = 0; dc < colSpan; dc++) {
            occupied.add(`${rIdx + dr}:${colCursor + dc}`);
          }
        }
        if (colCursor + colSpan > maxColCount) maxColCount = colCursor + colSpan;
        rowEntries.push({
          cell,
          colAddr: colCursor,
          rowAddr: rIdx,
          colSpan,
          rowSpan,
          isHeader: cell.tagName.toLowerCase() === 'th',
        });
        colCursor += colSpan;
      }
      parsedRows.push(rowEntries);
    });

    const totalWidth = 42520;
    const baseCellW = Math.floor(totalWidth / maxColCount);
    const tblId = nextId++;

    const rowsXml = parsedRows
      .map((entries) => {
        const cellsXml = entries
          .map((e) => {
            const runs = extractRuns(e.cell, {
              height: 1000,
              bold: e.isHeader,
              italic: false,
              underline: false,
              strike: false,
              color: '#000000',
              monospace: false,
              shadeColor: 'none',
            });
            const pXml = renderHwpxParagraph(runs, 0);
            return `<hp:tc name="" header="${e.isHeader ? 1 : 0}" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="3"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">${pXml}</hp:subList><hp:cellAddr colAddr="${e.colAddr}" rowAddr="${e.rowAddr}"/><hp:cellSpan colSpan="${e.colSpan}" rowSpan="${e.rowSpan}"/><hp:cellSz width="${baseCellW * e.colSpan}" height="${2400 * e.rowSpan}"/><hp:cellMargin left="283" right="283" top="141" bottom="141"/></hp:tc>`;
          })
          .join('');
        return `<hp:tr>${cellsXml}</hp:tr>`;
      })
      .join('');

    const pId = nextId++;
    return `<hp:p id="${pId}" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:tbl id="${tblId}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" rowCnt="${rowCount}" colCnt="${maxColCount}" cellSpacing="0" borderFillIDRef="3" noAdjust="0"><hp:sz width="${totalWidth}" widthRelTo="ABSOLUTE" height="${rowCount * 2400}" heightRelTo="ABSOLUTE" protect="0"/><hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/><hp:outMargin left="141" right="141" top="141" bottom="141"/><hp:inMargin left="141" right="141" top="141" bottom="141"/>${rowsXml}</hp:tbl></hp:run></hp:p>`;
  };

  // Optional header / footer controls embedded in the first paragraph
  const ctrlParts: string[] = [];
  if (options?.headerText?.trim()) {
    const hdrP = renderHwpxParagraph(
      [{ kind: 'text', text: options.headerText.trim(), charPrId: 0 }],
      getAlignedParaPrId('RIGHT'),
    );
    ctrlParts.push(
      `<hp:run charPrIDRef="0"><hp:ctrl><hp:header id="${nextId++}" applyPageType="BOTH"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="TOP" linkListIDRef="0" linkListNextIDRef="0" textWidth="42520" textHeight="0" hasTextRef="0" hasNumRef="0">${hdrP}</hp:subList></hp:header></hp:ctrl></hp:run>`,
    );
  }
  if (options?.footerText?.trim()) {
    const ftrP = renderHwpxParagraph(
      [{ kind: 'text', text: options.footerText.trim(), charPrId: 0 }],
      getAlignedParaPrId('CENTER'),
    );
    ctrlParts.push(
      `<hp:run charPrIDRef="0"><hp:ctrl><hp:footer id="${nextId++}" applyPageType="BOTH"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="TOP" linkListIDRef="0" linkListNextIDRef="0" textWidth="42520" textHeight="0" hasTextRef="0" hasNumRef="0">${ftrP}</hp:subList></hp:footer></hp:ctrl></hp:run>`,
    );
  }
  let ctrlPending = ctrlParts.join('');
  const consumeCtrl = () => {
    const v = ctrlPending;
    ctrlPending = '';
    return v;
  };

  const baseBody = {
    height: 1000,
    bold: false,
    italic: false,
    underline: false,
    strike: false,
    color: '#000000',
    monospace: false,
    shadeColor: 'none',
  };

  const sectionParagraphs: string[] = [];
  const walkBlock = (el: HTMLElement) => {
    const tag = el.tagName.toLowerCase();
    if (tag === 'h1') {
      sectionParagraphs.push(
        renderHwpxParagraph(
          extractRuns(el, { ...baseBody, height: 1800, bold: true }),
          getParaPrId(el),
          consumeCtrl(),
        ),
      );
    } else if (tag === 'h2') {
      sectionParagraphs.push(
        renderHwpxParagraph(
          extractRuns(el, { ...baseBody, height: 1400, bold: true }),
          getParaPrId(el),
          consumeCtrl(),
        ),
      );
    } else if (tag === 'h3' || tag === 'h4') {
      sectionParagraphs.push(
        renderHwpxParagraph(
          extractRuns(el, { ...baseBody, height: 1200, bold: true }),
          getParaPrId(el),
          consumeCtrl(),
        ),
      );
    } else if (tag === 'hr') {
      sectionParagraphs.push(
        renderHwpxParagraph([], getParaPrId(el, { bottomBorder: true }), consumeCtrl()),
      );
    } else if (tag === 'pre') {
      const codeLines = (el.textContent ?? '').replace(/\r\n/g, '\n').split('\n');
      const codeCharPr = getCharPrId({
        ...baseBody,
        monospace: true,
        shadeColor: '#F4F4F5',
      });
      for (const codeLine of codeLines) {
        sectionParagraphs.push(
          renderHwpxParagraph(
            codeLine ? [{ kind: 'text', text: codeLine, charPrId: codeCharPr }] : [],
            getParaPrId(el),
            consumeCtrl(),
          ),
        );
      }
    } else if (tag === 'p' || tag === 'blockquote') {
      sectionParagraphs.push(
        renderHwpxParagraph(extractRuns(el, baseBody), getParaPrId(el), consumeCtrl()),
      );
    } else if (tag === 'ul' || tag === 'ol') {
      const lis = Array.from(el.children).filter((c) => c.tagName.toLowerCase() === 'li');
      lis.forEach((li, idx) => {
        const bullet = tag === 'ol' ? `${idx + 1}. ` : '• ';
        const runs: HwpxRunItem[] = [
          { kind: 'text', text: bullet, charPrId: 0 },
          ...extractRuns(li, baseBody),
        ];
        sectionParagraphs.push(renderHwpxParagraph(runs, 0, consumeCtrl()));
      });
    } else if (tag === 'table') {
      if (ctrlPending) {
        sectionParagraphs.push(renderHwpxParagraph([], 0, consumeCtrl()));
      }
      sectionParagraphs.push(renderHwpxTable(el));
    } else if (el.children.length > 0) {
      Array.from(el.children).forEach((c) => walkBlock(c as HTMLElement));
    } else if (el.textContent?.trim()) {
      sectionParagraphs.push(
        renderHwpxParagraph(
          [{ kind: 'text', text: el.textContent, charPrId: 0 }],
          0,
          consumeCtrl(),
        ),
      );
    }
  };

  Array.from(dom.body.children).forEach((c) => walkBlock(c as HTMLElement));
  if (sectionParagraphs.length === 0) {
    sectionParagraphs.push(renderHwpxParagraph([], 0, consumeCtrl()));
  }

  const charPrXml = charPrList
    .map(
      (c) => `<hh:charPr id="${c.id}" height="${c.height}" textColor="${c.color}" shadeColor="${c.shadeColor}" useFontSpace="0" useKerning="0" symMark="NONE" borderFillIDRef="2">
        <hh:fontRef hangul="${c.monospace ? 1 : 0}" latin="${c.monospace ? 1 : 0}" hanja="0" japanese="0" other="0" symbol="0" user="0"/>
        <hh:ratio hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100"/>
        <hh:spacing hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>
        <hh:relSz hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100"/>
        <hh:offset hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>
        ${c.bold ? '<hh:bold/>' : ''}
        ${c.italic ? '<hh:italic/>' : ''}
        <hh:underline type="${c.underline ? 'BOTTOM' : 'NONE'}" shape="SOLID" color="${c.color}"/>
        <hh:strikeout shape="${c.strike ? 'CONTINUOUS' : 'NONE'}" color="${c.color}"/>
      </hh:charPr>`,
    )
    .join('\n');

  const formatParaPrXml = (
    p: (typeof paraPrList)[number],
    id: number,
    ruleBorderFillId: number,
  ) => `<hh:paraPr id="${id}" tabPrIDRef="0" condense="0" fontLineHeight="0" snapToGrid="1" suppressLineNumbers="0" checked="0">
        <hh:align horizontal="${p.horizontal}" vertical="BASELINE"/>
        <hh:heading type="NONE" idRef="0" level="0"/>
        <hh:lineSpacing type="PERCENT" value="${p.lineSpacing}" unit="HWPUNIT"/>
        ${p.bottomBorder ? `<hh:border borderFillIDRef="${ruleBorderFillId}" offsetLeft="0" offsetRight="0" offsetTop="0" offsetBottom="0" connect="0" ignoreMargin="0"/>` : ''}
      </hh:paraPr>`;

  const paraPrXml = paraPrList.map((p) => formatParaPrXml(p, p.id, 4)).join('\n');

  const headerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<hh:head xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" version="1.4" secCnt="1">
  <hh:beginNum page="1" footnote="1" endnote="1" pic="1" tbl="1" equation="1"/>
  <hh:refList>
    <hh:fontfaces itemCnt="1">
      <hh:fontface lang="HANGUL" fontCnt="2"><hh:font id="0" face="함초롬바탕" type="TTF" isEmbedded="0"/><hh:font id="1" face="Consolas" type="TTF" isEmbedded="0"/></hh:fontface>
    </hh:fontfaces>
    <hh:borderFills itemCnt="4">
      <hh:borderFill id="1" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">
        <hh:leftBorder type="NONE"/><hh:rightBorder type="NONE"/><hh:topBorder type="NONE"/><hh:bottomBorder type="NONE"/>
      </hh:borderFill>
      <hh:borderFill id="2" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">
        <hh:leftBorder type="NONE"/><hh:rightBorder type="NONE"/><hh:topBorder type="NONE"/><hh:bottomBorder type="NONE"/>
      </hh:borderFill>
      <hh:borderFill id="3" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">
        <hh:leftBorder type="SOLID" width="0.12 mm" color="#A1A1AA"/>
        <hh:rightBorder type="SOLID" width="0.12 mm" color="#A1A1AA"/>
        <hh:topBorder type="SOLID" width="0.12 mm" color="#A1A1AA"/>
        <hh:bottomBorder type="SOLID" width="0.12 mm" color="#A1A1AA"/>
      </hh:borderFill>
      <hh:borderFill id="4" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">
        <hh:leftBorder type="NONE"/>
        <hh:rightBorder type="NONE"/>
        <hh:topBorder type="NONE"/>
        <hh:bottomBorder type="SOLID" width="0.4 mm" color="#CBD5E1"/>
      </hh:borderFill>
    </hh:borderFills>
    <hh:charProperties itemCnt="${charPrList.length}">
      ${charPrXml}
    </hh:charProperties>
    <hh:paraProperties itemCnt="${paraPrList.length}">
      ${paraPrXml}
    </hh:paraProperties>
    <hh:styles itemCnt="1">
      <hh:style id="0" type="PARA" name="바탕글" engName="Normal" paraPrIDRef="0" charPrIDRef="0" nextStyleIDRef="0" langID="1042" lockForm="0"/>
    </hh:styles>
  </hh:refList>
</hh:head>`;

  const sectionXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<hs:sec xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core">
  ${sectionParagraphs.join('\n  ')}
</hs:sec>`;

  const containerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container" xmlns:hpf="http://www.hancom.co.kr/schema/2011/hpf">
  <ocf:rootfiles>
    <ocf:rootfile full-path="Contents/content.hpf" media-type="application/hwpml-package+xml"/>
  </ocf:rootfiles>
</ocf:container>`;

  const binManifestXml = embeddedImages
    .map(
      (img) =>
        `    <opf:item id="${img.id}" href="${img.href}" media-type="${img.mime}" isEmbeded="1"/>`,
    )
    .join('\n');

  const contentHpf = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<opf:package xmlns:opf="http://www.idpf.org/2007/opf/" version="" unique-identifier="" id="">
  <opf:metadata>
    <opf:title>OpenDocs Document</opf:title>
    <opf:language>ko</opf:language>
  </opf:metadata>
  <opf:manifest>
    <opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>
    <opf:item id="section0" href="Contents/section0.xml" media-type="application/xml"/>
${binManifestXml}
  </opf:manifest>
  <opf:spine>
    <opf:itemref idref="header" linear="yes"/>
    <opf:itemref idref="section0" linear="yes"/>
  </opf:spine>
</opf:package>`;

  const versionXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" tagetApplication="WORDPROCESSOR" major="5" minor="1" micro="0" buildNumber="0" os="1" xmlVersion="1.4" application="OpenDocs" appVersion="0.2.1"/>`;

  // Source-preserving patch when saving back to an existing .hwpx:
  // Preserves original header.xml (fonts/styles/borders), page layout (<hp:secPr>),
  // META-INF, settings.xml, and untouched BinData while updating Contents/section0.xml.
  if (options?.originalBytes) {
    try {
      const origZip = await JSZip.loadAsync(options.originalBytes);
      const origHeaderFile =
        origZip.file('Contents/header.xml') ?? origZip.file('contents/header.xml');
      const origSecFile =
        origZip.file('Contents/section0.xml') ?? origZip.file('contents/section0.xml');

      if (origHeaderFile && origSecFile) {
        const origHeaderXml = await origHeaderFile.async('string');
        const origSecXml = await origSecFile.async('string');

        // Extract original <hp:secPr>...</hp:secPr> (page margins, paper size, orientation)
        const secPrMatch = origSecXml.match(/<hp:secPr\b[\s\S]*?<\/hp:secPr>/);

        // Compute non-colliding charPr / paraPr / borderFill ID offsets inside original header.xml
        const existingCharIds = Array.from(
          origHeaderXml.matchAll(/<hh:charPr\b[^>]*\bid="(\d+)"/g),
        ).map((m) => Number(m[1]));
        const charOffset = existingCharIds.length > 0 ? Math.max(...existingCharIds) + 1 : 0;

        const existingParaIds = Array.from(
          origHeaderXml.matchAll(/<hh:paraPr\b[^>]*\bid="(\d+)"/g),
        ).map((m) => Number(m[1]));
        const paraOffset = existingParaIds.length > 0 ? Math.max(...existingParaIds) + 1 : 0;

        const existingBorderIds = Array.from(
          origHeaderXml.matchAll(/<hh:borderFill\b[^>]*\bid="(\d+)"/g),
        ).map((m) => Number(m[1]));
        const ruleBorderFillId =
          existingBorderIds.length > 0 ? Math.max(...existingBorderIds) + 1 : 4;

        // Append our generated charPr entries with offset IDs into original header.xml
        const offsetCharPrXml = charPrList
          .map(
            (c) => `<hh:charPr id="${c.id + charOffset}" height="${c.height}" textColor="${c.color}" shadeColor="${c.shadeColor}" useFontSpace="0" useKerning="0" symMark="NONE" borderFillIDRef="2">
        <hh:fontRef hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>
        <hh:ratio hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100"/>
        <hh:spacing hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>
        <hh:relSz hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100"/>
        <hh:offset hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>
        ${c.bold ? '<hh:bold/>' : ''}
        ${c.italic ? '<hh:italic/>' : ''}
        <hh:underline type="${c.underline ? 'BOTTOM' : 'NONE'}" shape="SOLID" color="${c.color}"/>
        <hh:strikeout shape="${c.strike ? 'CONTINUOUS' : 'NONE'}" color="${c.color}"/>
      </hh:charPr>`,
          )
          .join('\n');

        let patchedHeaderXml = origHeaderXml.replace(
          '</hh:charProperties>',
          `${offsetCharPrXml}\n    </hh:charProperties>`,
        );
        patchedHeaderXml = patchedHeaderXml.replace(
          /<hh:charProperties\s+itemCnt="(\d+)"/,
          (_m, cnt) => `<hh:charProperties itemCnt="${Number(cnt) + charPrList.length}"`,
        );

        if (paraPrList.some((p) => p.bottomBorder)) {
          const ruleBfXml = `<hh:borderFill id="${ruleBorderFillId}" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0"><hh:leftBorder type="NONE"/><hh:rightBorder type="NONE"/><hh:topBorder type="NONE"/><hh:bottomBorder type="SOLID" width="0.4 mm" color="#CBD5E1"/></hh:borderFill>`;
          patchedHeaderXml = patchedHeaderXml
            .replace('</hh:borderFills>', `${ruleBfXml}\n    </hh:borderFills>`)
            .replace(
              /<hh:borderFills\s+itemCnt="(\d+)"/,
              (_m, cnt) => `<hh:borderFills itemCnt="${Number(cnt) + 1}"`,
            );
        }

        const offsetParaPrXml = paraPrList
          .map((p) => formatParaPrXml(p, p.id + paraOffset, ruleBorderFillId))
          .join('\n');
        patchedHeaderXml = patchedHeaderXml
          .replace('</hh:paraProperties>', `${offsetParaPrXml}\n    </hh:paraProperties>`)
          .replace(
            /<hh:paraProperties\s+itemCnt="(\d+)"/,
            (_m, cnt) => `<hh:paraProperties itemCnt="${Number(cnt) + paraPrList.length}"`,
          );

        // Remap charPrIDRef & paraPrIDRef in our generated section paragraphs by offsets
        let remappedSectionXml = sectionXml
          .replace(
            /charPrIDRef="(\d+)"/g,
            (_m, id) => `charPrIDRef="${Number(id) + charOffset}"`,
          )
          .replace(
            /paraPrIDRef="(\d+)"/g,
            (_m, id) => `paraPrIDRef="${Number(id) + paraOffset}"`,
          );

        // Inject preserved <hp:secPr> into the first run of section0.xml
        if (secPrMatch) {
          remappedSectionXml = remappedSectionXml.replace(
            /(<hp:run\b[^>]*>)/,
            `$1${secPrMatch[0]}`,
          );
        }

        // Write any embedded images and register in content.hpf if missing
        const origHpfFile =
          origZip.file('Contents/content.hpf') ?? origZip.file('contents/content.hpf');
        if (origHpfFile && embeddedImages.length > 0) {
          let hpfXml = await origHpfFile.async('string');
          for (const img of embeddedImages) {
            const uniqueId = `opendocs_${img.id}`;
            const uniqueHref = `BinData/${uniqueId}.${img.href.split('.').pop()}`;
            remappedSectionXml = remappedSectionXml.replaceAll(
              `binaryItemIDRef="${img.id}"`,
              `binaryItemIDRef="${uniqueId}"`,
            );
            origZip.file(uniqueHref, img.bytes, { compression: 'STORE' });
            hpfXml = hpfXml.replace(
              '</opf:manifest>',
              `    <opf:item id="${uniqueId}" href="${uniqueHref}" media-type="${img.mime}" isEmbeded="1"/>\n  </opf:manifest>`,
            );
          }
          origZip.file(origHpfFile.name, hpfXml);
        }

        origZip.file(origHeaderFile.name, patchedHeaderXml);
        origZip.file(origSecFile.name, remappedSectionXml);
        // Ensure mimetype stays uncompressed
        origZip.file('mimetype', 'application/hwp+zip', { compression: 'STORE' });
        return origZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
      }
    } catch {
      // Fallback to fresh KS X 6101 HWPX build
    }
  }

  const standardA4SecPrXml =
    '<hp:secPr id="" textDirection="HORIZONTAL" spaceColumns="1134" tabStop="8000" outlineShapeIDRef="1" memoShapeIDRef="0" textVerticalWidthHead="0" masterPageCnt="0"><hp:grid lineGrid="0" charGrid="0" wonggojiFormat="0"/><hp:startNum pageStartsOn="BOTH" page="0" pic="0" tbl="0" equation="0"/><hp:visibility hideFirstHeader="0" hideFirstFooter="0" hideFirstMasterPage="0" border="SHOW_ALL" fill="SHOW_ALL" hideFirstPageNum="0" hideFirstEmptyLine="0" showLineNumber="0"/><hp:pagePr landscape="WIDELY" width="59528" height="84188" gutterType="LEFT_ONLY"><hp:margin header="4252" footer="4252" gutter="0" left="8504" right="8504" top="5669" bottom="4252"/></hp:pagePr></hp:secPr>';

  // Some readers ignore section paper settings without a column definition.
  // Only newly created documents receive this default single-column layout.
  const singleColumn = '<hp:ctrl><hp:colPr id="" type="NEWSPAPER" layout="LEFT" colCount="1" sameSz="1" sameGap="0"/></hp:ctrl>';
  const freshSectionXml = !options?.originalBytes
    ? sectionXml.replace(/(<hp:run\b[^>]*>)/, `$1${standardA4SecPrXml}${singleColumn}`)
    : sectionXml;

  const zip = new JSZip();
  zip.file('mimetype', 'application/hwp+zip', { compression: 'STORE' });
  zip.file('version.xml', versionXml);
  zip.file('META-INF/container.xml', containerXml);
  zip.file('Contents/content.hpf', contentHpf);
  zip.file('Contents/header.xml', headerXml);
  zip.file('Contents/section0.xml', freshSectionXml);
  for (const img of embeddedImages) {
    zip.file(img.href, img.bytes, { compression: 'STORE' });
  }

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
