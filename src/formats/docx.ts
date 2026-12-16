import JSZip from 'jszip';
import { anchorParagraph, nativeDocument, type ParagraphAnchor } from './nativeRich';
import {
  AlignmentType,
  Document as DocxDocument,
  Footer,
  Header,
  HeadingLevel,
  ImageRun,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
} from 'docx';
import type { RichDocumentModel } from '../types/document';
import { inspectOfficePreservedFeatures } from './officeFeatures';

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getElementsByLocalName(parent: Element | Document, localName: string): Element[] {
  const out: Element[] = [];
  const all = parent.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    if (el.localName === localName) out.push(el);
  }
  return out;
}

function getDirectChildrenByLocalName(parent: Element, localName: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.children.length; i++) {
    const el = parent.children[i];
    if (el.localName === localName) out.push(el);
  }
  return out;
}

function getFirstDirectChild(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.children.length; i++) {
    if (parent.children[i].localName === localName) return parent.children[i];
  }
  return null;
}

function getAttrLocal(el: Element | null, localName: string): string | null {
  if (!el) return null;
  for (let i = 0; i < el.attributes.length; i++) {
    const attr = el.attributes[i];
    if (
      attr.localName === localName ||
      attr.name === localName ||
      attr.name.endsWith(`:${localName}`)
    ) {
      return attr.value;
    }
  }
  return null;
}

function mimeFromExt(path: string): string {
  const ext = path.toLowerCase().split('.').pop() ?? '';
  switch (ext) {
    case 'png':
      return 'image/png';
    case 'jpg':
    case 'jpeg':
      return 'image/jpeg';
    case 'gif':
      return 'image/gif';
    case 'webp':
      return 'image/webp';
    case 'svg':
      return 'image/svg+xml';
    default:
      return 'application/octet-stream';
  }
}

async function extractPlainTextFromPart(zip: JSZip, partPath: string): Promise<string> {
  const file = zip.file(partPath);
  if (!file) return '';
  const xml = await file.async('string');
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const ps = getElementsByLocalName(doc, 'p');
  return ps
    .map((p) =>
      getElementsByLocalName(p, 't')
        .map((t) => t.textContent ?? '')
        .join(''),
    )
    .filter((line) => line.trim().length > 0)
    .join('\n')
    .trim();
}

export async function parseDocx(bytes: Uint8Array): Promise<RichDocumentModel> {
  const warnings: string[] = [];
  const anchors: ParagraphAnchor[] = [];
  const zip = await JSZip.loadAsync(bytes);
  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) {
    throw new Error('유효한 DOCX 문서가 아닙니다 (word/document.xml 없음).');
  }

  // Load relationships for embedded images, headers, and footers
  const relMap = new Map<string, string>();
  const relsFile = zip.file('word/_rels/document.xml.rels');
  if (relsFile) {
    const relsXml = await relsFile.async('string');
    const relDoc = new DOMParser().parseFromString(relsXml, 'application/xml');
    const rels = getElementsByLocalName(relDoc, 'Relationship');
    for (const rel of rels) {
      const id = rel.getAttribute('Id');
      const target = rel.getAttribute('Target');
      if (id && target) {
        const normalized = target.startsWith('/')
          ? target.slice(1)
          : target.startsWith('word/')
            ? target
            : `word/${target.replace(/^\.\//, '')}`;
        relMap.set(id, normalized);
      }
    }
  }

  // Parse numbering.xml to distinguish ordered (<ol>) vs unordered (<ul>) lists
  const numIdToListKind = new Map<string, 'ol' | 'ul'>();
  const numberingFile = zip.file('word/numbering.xml');
  if (numberingFile) {
    const numXml = await numberingFile.async('string');
    const numDoc = new DOMParser().parseFromString(numXml, 'application/xml');
    const abstractKind = new Map<string, 'ol' | 'ul'>();
    for (const abs of getElementsByLocalName(numDoc, 'abstractNum')) {
      const absId = getAttrLocal(abs, 'abstractNumId');
      if (!absId) continue;
      const lvl0 = getElementsByLocalName(abs, 'lvl')[0];
      const numFmtEl = lvl0 ? getFirstDirectChild(lvl0, 'numFmt') : null;
      const fmt = getAttrLocal(numFmtEl, 'val')?.toLowerCase() ?? 'bullet';
      abstractKind.set(absId, fmt === 'bullet' || fmt === 'none' ? 'ul' : 'ol');
    }
    for (const num of getElementsByLocalName(numDoc, 'num')) {
      const numId = getAttrLocal(num, 'numId');
      const absRef = getAttrLocal(getFirstDirectChild(num, 'abstractNumId'), 'val');
      if (numId && absRef && abstractKind.has(absRef)) {
        numIdToListKind.set(numId, abstractKind.get(absRef)!);
      }
    }
  }

  // Preload referenced media as base64 data URLs
  const mediaDataUrls = new Map<string, string>();
  for (const [rId, targetPath] of relMap.entries()) {
    if (targetPath.startsWith('word/media/')) {
      const mediaFile = zip.file(targetPath);
      if (mediaFile) {
        const b64 = await mediaFile.async('base64');
        mediaDataUrls.set(rId, `data:${mimeFromExt(targetPath)};base64,${b64}`);
      }
    }
  }

  // Extract header & footer text if present
  const headerPaths = Object.keys(zip.files)
    .filter((k) => /^word\/header\d+\.xml$/i.test(k))
    .sort();
  const footerPaths = Object.keys(zip.files)
    .filter((k) => /^word\/footer\d+\.xml$/i.test(k))
    .sort();
  let headerText = '';
  for (const hp of headerPaths) {
    const t = await extractPlainTextFromPart(zip, hp);
    if (t) {
      headerText = t;
      break;
    }
  }
  let footerText = '';
  for (const fp of footerPaths) {
    const t = await extractPlainTextFromPart(zip, fp);
    if (t) {
      footerText = t;
      break;
    }
  }

  const xmlText = await docXmlFile.async('string');
  const xmlDoc = new DOMParser().parseFromString(xmlText, 'application/xml');
  const body = getElementsByLocalName(xmlDoc, 'body')[0];
  if (!body) {
    return {
      html: '<p></p>',
      headerText: headerText || undefined,
      footerText: footerText || undefined,
      warnings: ['본문(w:body)을 찾을 수 없습니다.'],
      originalFormat: 'docx',
    };
  }

  const renderRun = (run: Element): string => {
    const rPr = getFirstDirectChild(run, 'rPr');
    const bEl = rPr ? getFirstDirectChild(rPr, 'b') : null;
    const isBold =
      Boolean(bEl) && getAttrLocal(bEl, 'val') !== '0' && getAttrLocal(bEl, 'val') !== 'false';
    const iEl = rPr ? getFirstDirectChild(rPr, 'i') : null;
    const isItalic =
      Boolean(iEl) && getAttrLocal(iEl, 'val') !== '0' && getAttrLocal(iEl, 'val') !== 'false';
    const uEl = rPr ? getFirstDirectChild(rPr, 'u') : null;
    const isUnderline = Boolean(uEl) && getAttrLocal(uEl, 'val') !== 'none';
    const sEl = rPr ? getFirstDirectChild(rPr, 'strike') : null;
    const isStrike = Boolean(sEl) && getAttrLocal(sEl, 'val') !== '0';
    const colorVal = rPr ? getAttrLocal(getFirstDirectChild(rPr, 'color'), 'val') : null;
    const highlightVal = rPr ? getAttrLocal(getFirstDirectChild(rPr, 'highlight'), 'val') : null;

    let inner = '';
    for (let i = 0; i < run.children.length; i++) {
      const child = run.children[i];
      if (child.localName === 't') {
        inner += escapeHtml(child.textContent ?? '');
      } else if (child.localName === 'tab') {
        inner += '&emsp;';
      } else if (child.localName === 'br') {
        inner += '<br />';
      } else if (child.localName === 'drawing' || child.localName === 'pict') {
        const blips = getElementsByLocalName(child, 'blip');
        for (const blip of blips) {
          const embedId = getAttrLocal(blip, 'embed');
          if (embedId && mediaDataUrls.has(embedId)) {
            inner += `<img src="${mediaDataUrls.get(embedId)}" alt="문서 이미지" />`;
          }
        }
      }
    }

    if (!inner) return '';

    const styles: string[] = [];
    const size = Number(getAttrLocal(rPr ? getFirstDirectChild(rPr, 'sz') : null, 'val'));
    const spacing = Number(getAttrLocal(rPr ? getFirstDirectChild(rPr, 'spacing') : null, 'val'));
    if (spacing) styles.push(`letter-spacing: ${spacing / 20}pt`);
    if (size > 0) styles.push(`font-size: ${size / 2}pt`);
    if (colorVal && colorVal !== 'auto' && /^[0-9a-fA-F]{6}$/.test(colorVal)) {
      styles.push(`color: #${colorVal}`);
    }
    if (highlightVal && highlightVal !== 'none') {
      inner = `<mark>${inner}</mark>`;
    }
    if (styles.length > 0) {
      inner = `<span style="${styles.join('; ')}">${inner}</span>`;
    }
    if (isStrike) inner = `<s>${inner}</s>`;
    if (isUnderline) inner = `<u>${inner}</u>`;
    if (isItalic) inner = `<em>${inner}</em>`;
    if (isBold) inner = `<strong>${inner}</strong>`;
    return inner;
  };

  const renderParagraph = (p: Element): { html: string; listKind: 'ol' | 'ul' | null } => {
    anchors.push(anchorParagraph(p, 'word/document.xml'));
    const pPr = getFirstDirectChild(p, 'pPr');
    const pStyle = pPr ? getAttrLocal(getFirstDirectChild(pPr, 'pStyle'), 'val') : null;
    const numPr = pPr ? getFirstDirectChild(pPr, 'numPr') : null;
    const jc = pPr ? getAttrLocal(getFirstDirectChild(pPr, 'jc'), 'val') : null;

    let content = '';
    for (let i = 0; i < p.children.length; i++) {
      const child = p.children[i];
      if (child.localName === 'r') {
        content += renderRun(child);
      } else if (child.localName === 'hyperlink') {
        const runs = getDirectChildrenByLocalName(child, 'r');
        content += runs.map(renderRun).join('');
      }
    }

    const alignMap: Record<string, string> = {
      center: 'center',
      right: 'right',
      both: 'justify',
      justify: 'justify',
    };
    const alignStyle = jc && alignMap[jc] ? ` style="text-align: ${alignMap[jc]}"` : '';

    if (numPr) {
      const numId = getAttrLocal(getFirstDirectChild(numPr, 'numId'), 'val') ?? '';
      const listKind = numIdToListKind.get(numId) ?? 'ul';
      return { html: `<li><p${alignStyle}>${content}</p></li>`, listKind };
    }

    let tag = 'p';
    if (pStyle) {
      const lower = pStyle.toLowerCase();
      if (lower.includes('heading1') || lower === '1' || lower === 'title') tag = 'h1';
      else if (lower.includes('heading2') || lower === '2' || lower === 'subtitle') tag = 'h2';
      else if (lower.includes('heading3') || lower === '3') tag = 'h3';
      else if (lower.includes('quote')) tag = 'blockquote';
    }

    return { html: `<${tag}${alignStyle}>${content}</${tag}>`, listKind: null };
  };

  interface ParsedTableCell {
    html: string;
    colSpan: number;
    rowSpan: number;
    vMergeContinue: boolean;
    isHeader: boolean;
  }

  const renderTable = (tbl: Element): string => {
    const trNodes = getDirectChildrenByLocalName(tbl, 'tr');
    const grid: Array<Array<ParsedTableCell | null>> = [];

    trNodes.forEach((tr, rIdx) => {
      const trPr = getFirstDirectChild(tr, 'trPr');
      const isHeaderRow = rIdx === 0 || Boolean(trPr && getFirstDirectChild(trPr, 'tblHeader'));
      const rowCells: Array<ParsedTableCell | null> = [];
      let colCursor = 0;

      for (const tc of getDirectChildrenByLocalName(tr, 'tc')) {
        const tcPr = getFirstDirectChild(tc, 'tcPr');
        const gridSpanEl = tcPr ? getFirstDirectChild(tcPr, 'gridSpan') : null;
        const colSpan = Math.max(1, Number(getAttrLocal(gridSpanEl, 'val') ?? '1'));
        const vMergeEl = tcPr ? getFirstDirectChild(tcPr, 'vMerge') : null;
        const vMergeVal = vMergeEl ? (getAttrLocal(vMergeEl, 'val') ?? 'continue') : null;
        const isVContinue = Boolean(vMergeEl && vMergeVal !== 'restart');

        if (isVContinue) {
          // Walk upward in same column to increment rowSpan on the originating cell
          for (let up = rIdx - 1; up >= 0; up--) {
            const above = grid[up]?.[colCursor];
            if (above && !above.vMergeContinue) {
              above.rowSpan += 1;
              break;
            }
          }
          for (let k = 0; k < colSpan; k++) {
            rowCells[colCursor + k] = {
              html: '',
              colSpan: 1,
              rowSpan: 1,
              vMergeContinue: true,
              isHeader: isHeaderRow,
            };
          }
        } else {
          const inner = Array.from(tc.children).map(c =>
            c.localName === 'p' ? renderParagraph(c).html :
              c.localName === 'tbl' ? renderTable(c) : '').join('') || '<p></p>';
          const cellObj: ParsedTableCell = {
            html: inner,
            colSpan,
            rowSpan: 1,
            vMergeContinue: false,
            isHeader: isHeaderRow,
          };
          rowCells[colCursor] = cellObj;
          for (let k = 1; k < colSpan; k++) {
            rowCells[colCursor + k] = null;
          }
        }
        colCursor += colSpan;
      }
      grid.push(rowCells);
    });

    const rowHtml = grid
      .map((row) => {
        const cellsHtml = row
          .map((cell) => {
            if (!cell || cell.vMergeContinue) return '';
            const tag = cell.isHeader ? 'th' : 'td';
            const attrs: string[] = [];
            if (cell.colSpan > 1) attrs.push(`colspan="${cell.colSpan}"`);
            if (cell.rowSpan > 1) attrs.push(`rowspan="${cell.rowSpan}"`);
            const attrStr = attrs.length > 0 ? ` ${attrs.join(' ')}` : '';
            return `<${tag}${attrStr}>${cell.html}</${tag}>`;
          })
          .join('');
        return `<tr>${cellsHtml}</tr>`;
      })
      .join('');

    return `<table><tbody>${rowHtml}</tbody></table>`;
  };

  const blocks: string[] = [];
  let listBuffer: string[] = [];
  let activeListKind: 'ol' | 'ul' | null = null;
  const flushList = () => {
    if (listBuffer.length > 0 && activeListKind) {
      blocks.push(`<${activeListKind}>${listBuffer.join('')}</${activeListKind}>`);
      listBuffer = [];
      activeListKind = null;
    }
  };

  for (let i = 0; i < body.children.length; i++) {
    const child = body.children[i];
    if (child.localName === 'p') {
      const rendered = renderParagraph(child);
      if (rendered.listKind) {
        if (activeListKind && activeListKind !== rendered.listKind) {
          flushList();
        }
        activeListKind = rendered.listKind;
        listBuffer.push(rendered.html);
      } else {
        flushList();
        blocks.push(rendered.html);
      }
    } else if (child.localName === 'tbl') {
      flushList();
      blocks.push(renderTable(child));
    }
  }
  flushList();

  const originalCopy = new Uint8Array(bytes);
  const preservedFeatures = await inspectOfficePreservedFeatures('docx', originalCopy);

  return {
    html: blocks.join('\n') || '<p></p>',
    native: nativeDocument(originalCopy, anchors, blocks.join('\n') || '<p></p>'),
    headerText: headerText || undefined,
    footerText: footerText || undefined,
    warnings,
    originalFormat: 'docx',
    originalBytes: originalCopy,
    preservedFeatures,
  };
}

interface InlineFormat {
  bold?: boolean;
  italics?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  highlight?: boolean;
  sizeHalfPoints?: number;
  font?: string;
}

function parseFontSizeHalfPoints(cssSize: string | null | undefined): number | undefined {
  if (!cssSize) return undefined;
  const trimmed = cssSize.trim().toLowerCase();
  const pxMatch = trimmed.match(/^(\d+(?:\.\d+)?)px$/);
  if (pxMatch) {
    const pt = Number(pxMatch[1]) * 0.75;
    return Math.max(12, Math.min(144, Math.round(pt * 2)));
  }
  const ptMatch = trimmed.match(/^(\d+(?:\.\d+)?)pt$/);
  if (ptMatch) {
    return Math.max(12, Math.min(144, Math.round(Number(ptMatch[1]) * 2)));
  }
  return undefined;
}

function parseColorHex(cssColor: string | null | undefined): string | undefined {
  if (!cssColor) return undefined;
  const trimmed = cssColor.trim();
  const hexMatch = trimmed.match(/^#([0-9a-fA-F]{6})$/);
  if (hexMatch) return hexMatch[1].toUpperCase();
  const rgbMatch = trimmed.match(/^rgb\(\s*(\d+),\s*(\d+),\s*(\d+)\s*\)$/i);
  if (rgbMatch) {
    const toHex = (n: string) => Number(n).toString(16).padStart(2, '0').toUpperCase();
    return `${toHex(rgbMatch[1])}${toHex(rgbMatch[2])}${toHex(rgbMatch[3])}`;
  }
  return undefined;
}

function dataUrlToBytes(dataUrl: string): { bytes: Uint8Array; type: 'png' | 'jpg' | 'gif' } | null {
  const match = dataUrl.match(/^data:image\/(png|jpeg|jpg|gif);base64,(.+)$/i);
  if (!match) return null;
  const fmt = match[1].toLowerCase();
  const b64 = match[2];
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return {
    bytes,
    type: fmt === 'jpeg' || fmt === 'jpg' ? 'jpg' : fmt === 'gif' ? 'gif' : 'png',
  };
}

function collectRuns(node: Node, fmt: InlineFormat = {}): Array<TextRun | ImageRun> {
  if (node.nodeType === Node.TEXT_NODE) {
    const text = node.textContent ?? '';
    if (!text) return [];
    return [
      new TextRun({
        text,
        bold: fmt.bold,
        italics: fmt.italics,
        underline: fmt.underline ? { type: UnderlineType.SINGLE } : undefined,
        strike: fmt.strike,
        color: fmt.color,
        highlight: fmt.highlight ? 'yellow' : undefined,
        size: fmt.sizeHalfPoints,
        font: fmt.font,
      }),
    ];
  }

  if (node.nodeType !== Node.ELEMENT_NODE) return [];
  const el = node as HTMLElement;
  const tag = el.tagName.toLowerCase();

  if (tag === 'br') {
    return [new TextRun({ break: 1 })];
  }

  if (tag === 'img') {
    const src = el.getAttribute('src') ?? '';
    const decoded = dataUrlToBytes(src);
    if (decoded) {
      return [
        new ImageRun({
          data: decoded.bytes,
          type: decoded.type,
          transformation: { width: 420, height: 260 },
        }),
      ];
    }
    return [];
  }

  const nextFmt: InlineFormat = { ...fmt };
  if (tag === 'strong' || tag === 'b') nextFmt.bold = true;
  if (tag === 'em' || tag === 'i') nextFmt.italics = true;
  if (tag === 'u') nextFmt.underline = true;
  if (tag === 's' || tag === 'del' || tag === 'strike') nextFmt.strike = true;
  if (tag === 'mark') nextFmt.highlight = true;
  if (tag === 'code') nextFmt.font = 'Courier New';
  if (el.style?.color) {
    const parsed = parseColorHex(el.style.color);
    if (parsed) nextFmt.color = parsed;
  }
  if (el.style?.fontSize) {
    const sz = parseFontSizeHalfPoints(el.style.fontSize);
    if (sz) nextFmt.sizeHalfPoints = sz;
  }

  const runs: Array<TextRun | ImageRun> = [];
  for (let i = 0; i < el.childNodes.length; i++) {
    runs.push(...collectRuns(el.childNodes[i], nextFmt));
  }
  return runs;
}

function mapAlignment(
  el: HTMLElement,
): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  const align = el.style?.textAlign;
  if (align === 'center') return AlignmentType.CENTER;
  if (align === 'right') return AlignmentType.RIGHT;
  if (align === 'justify') return AlignmentType.JUSTIFIED;
  return undefined;
}

export async function serializeDocx(
  html: string,
  options?: { headerText?: string; footerText?: string; originalBytes?: Uint8Array },
): Promise<Uint8Array> {
  const docDom = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
  const children: Array<Paragraph | Table> = [];

  const processElement = (el: HTMLElement) => {
    const tag = el.tagName.toLowerCase();
    if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
      const headingMap = {
        h1: HeadingLevel.HEADING_1,
        h2: HeadingLevel.HEADING_2,
        h3: HeadingLevel.HEADING_3,
        h4: HeadingLevel.HEADING_4,
      };
      children.push(
        new Paragraph({
          heading: headingMap[tag],
          alignment: mapAlignment(el),
          children: collectRuns(el),
        }),
      );
      return;
    }

    if (tag === 'hr') {
      children.push(new Paragraph({ thematicBreak: true }));
      return;
    }

    if (tag === 'p' || tag === 'blockquote' || tag === 'pre') {
      children.push(
        new Paragraph({
          alignment: mapAlignment(el),
          children: collectRuns(el, tag === 'pre' ? { font: 'Courier New' } : {}),
        }),
      );
      return;
    }

    if (tag === 'ul' || tag === 'ol') {
      const items = Array.from(el.children).filter((c) => c.tagName.toLowerCase() === 'li');
      items.forEach((li) => {
        children.push(
          new Paragraph({
            bullet: tag === 'ul' ? { level: 0 } : undefined,
            numbering: tag === 'ol' ? { reference: 'opendocs-ordered', level: 0 } : undefined,
            children: collectRuns(li),
          }),
        );
      });
      return;
    }

    if (tag === 'table') {
      const trNodes = Array.from(el.querySelectorAll('tr'));
      if (trNodes.length === 0) return;
      const rows = trNodes.map((tr) => {
        const cellNodes = Array.from(tr.children).filter(
          (c) => c.tagName.toLowerCase() === 'td' || c.tagName.toLowerCase() === 'th',
        ) as HTMLTableCellElement[];
        const cells = cellNodes.map((cell) => {
          const isHeader = cell.tagName.toLowerCase() === 'th';
          const colSpan = Math.max(1, Number(cell.getAttribute('colspan') ?? '1'));
          const rowSpan = Math.max(1, Number(cell.getAttribute('rowspan') ?? '1'));
          const cellParagraphs: Paragraph[] = [];
          const blockKids = Array.from(cell.children).filter((c) =>
            ['p', 'h1', 'h2', 'h3', 'div'].includes(c.tagName.toLowerCase()),
          );
          if (blockKids.length > 0) {
            for (const kid of blockKids) {
              cellParagraphs.push(
                new Paragraph({
                  children: collectRuns(kid, isHeader ? { bold: true } : {}),
                }),
              );
            }
          } else {
            cellParagraphs.push(
              new Paragraph({
                children: collectRuns(cell, isHeader ? { bold: true } : {}),
              }),
            );
          }
          return new TableCell({
            columnSpan: colSpan > 1 ? colSpan : undefined,
            rowSpan: rowSpan > 1 ? rowSpan : undefined,
            children: cellParagraphs,
          });
        });
        return new TableRow({ children: cells });
      });
      children.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows,
        }),
      );
      return;
    }

    if (el.children.length > 0) {
      Array.from(el.children).forEach((child) => processElement(child as HTMLElement));
    } else if (el.textContent?.trim()) {
      children.push(new Paragraph({ children: [new TextRun(el.textContent)] }));
    }
  };

  Array.from(docDom.body.children).forEach((child) => processElement(child as HTMLElement));

  if (children.length === 0) {
    children.push(new Paragraph({ children: [new TextRun('')] }));
  }

  const headers = options?.headerText?.trim()
    ? {
        default: new Header({
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [new TextRun({ text: options.headerText.trim(), color: '64748B', size: 18 })],
            }),
          ],
        }),
      }
    : undefined;

  const footers = options?.footerText?.trim()
    ? {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [new TextRun({ text: options.footerText.trim(), color: '64748B', size: 18 })],
            }),
          ],
        }),
      }
    : undefined;

  const docxDoc = new DocxDocument({
    numbering: {
      config: [
        {
          reference: 'opendocs-ordered',
          levels: [
            {
              level: 0,
              format: 'decimal',
              text: '%1.',
              alignment: AlignmentType.LEFT,
            },
          ],
        },
      ],
    },
    sections: [{ properties: {}, headers, footers, children }],
  });

  const freshBuf = await Packer.toArrayBuffer(docxDoc);
  const freshBytes = new Uint8Array(freshBuf);

  // Source-preserving patch: keep original styles, theme, page setup (w:sectPr), footnotes,
  // settings, and custom parts while replacing the body content and syncing new media/headers.
  if (options?.originalBytes) {
    try {
      const [origZip, freshZip] = await Promise.all([
        JSZip.loadAsync(options.originalBytes),
        JSZip.loadAsync(freshBytes),
      ]);
      const origDocXml = await origZip.file('word/document.xml')?.async('string');
      const freshDocXml = await freshZip.file('word/document.xml')?.async('string');
      if (origDocXml && freshDocXml) {
        const origSectMatch = origDocXml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/);
        const freshBodyMatch = freshDocXml.match(/<w:body>([\s\S]*?)<\/w:body>/);
        const origBodyMatch = origDocXml.match(/<w:body>([\s\S]*?)<\/w:body>/);

        if (freshBodyMatch && origBodyMatch) {
          let freshInner = freshBodyMatch[1].replace(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/, '');

          const relPath = 'word/_rels/document.xml.rels';
          const freshRelsXml = await freshZip.file(relPath)?.async('string');
          const typesXml = await origZip.file('[Content_Types].xml')?.async('string');
          if (freshRelsXml && typesXml) {
            const parser = new DOMParser();
            const relNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';
            const origRels = parser.parseFromString(
              (await origZip.file(relPath)?.async('string')) ?? `<Relationships xmlns="${relNamespace}"/>`,
              'application/xml',
            );
            const types = parser.parseFromString(typesXml, 'application/xml');
            const freshRels = parser.parseFromString(freshRelsXml, 'application/xml');
            const existing = getElementsByLocalName(origRels, 'Relationship');
            const usedIds = new Set(existing.map((rel) => rel.getAttribute('Id')));
            const images: Array<{ id: string; file: JSZip.JSZipObject; data?: string }> = [];
            for (const rel of existing) {
              const id = rel.getAttribute('Id');
              const target = rel.getAttribute('Target');
              if (!id || !target || !rel.getAttribute('Type')?.endsWith('/image')) continue;
              const file = origZip.file(target.startsWith('/') ? target.slice(1) : `word/${target}`);
              if (file && mimeFromExt(file.name).startsWith('image/')) images.push({ id, file });
            }

            let nextId = 1;
            let added = false;
            const imageIds = new Map<string, string>();
            for (const rel of getElementsByLocalName(freshRels, 'Relationship')) {
              const oldId = rel.getAttribute('Id');
              const target = rel.getAttribute('Target');
              const type = rel.getAttribute('Type');
              if (!oldId || !target?.startsWith('media/') || !type?.endsWith('/image') ||
                  !freshInner.includes(`r:embed="${oldId}"`)) continue;
              const srcFile = freshZip.file(`word/${target}`);
              if (!srcFile) continue;
              const data = await srcFile.async('base64');
              let id: string | undefined;
              // 원본 미디어는 다른 파트에서도 참조할 수 있으므로 삭제하지 않는다.
              for (const image of images) {
                if (mimeFromExt(image.file.name) !== mimeFromExt(target)) continue;
                image.data ??= await image.file.async('base64');
                if (image.data === data) {
                  id = image.id;
                  break;
                }
              }
              if (!id) {
                let newTarget: string;
                do {
                  id = `rIdOpenDocs${nextId}`;
                  newTarget = `media/opendocs_${nextId++}_${target.split('/').pop()}`;
                } while (usedIds.has(id) || origZip.file(`word/${newTarget}`));
                const partName = `word/${newTarget}`;
                origZip.file(partName, data, { base64: true });
                const addedRel = origRels.createElementNS(relNamespace, 'Relationship');
                addedRel.setAttribute('Id', id);
                addedRel.setAttribute('Type', type);
                addedRel.setAttribute('Target', newTarget);
                origRels.documentElement.appendChild(addedRel);
                const override = types.createElementNS(types.documentElement.namespaceURI, 'Override');
                override.setAttribute('PartName', `/${partName}`);
                override.setAttribute('ContentType', mimeFromExt(newTarget));
                types.documentElement.appendChild(override);
                images.push({ id, file: origZip.file(partName)!, data });
                added = true;
              }
              imageIds.set(oldId, id);
            }
            freshInner = freshInner.replace(/r:embed="([^"]+)"/g, (attr, id: string) =>
              imageIds.has(id) ? `r:embed="${imageIds.get(id)}"` : attr,
            );
            if (added) {
              const serializer = new XMLSerializer();
              origZip.file(relPath, serializer.serializeToString(origRels));
              origZip.file('[Content_Types].xml', serializer.serializeToString(types));
            }
          }

          // Preserve numbering.xml if original lacked it and fresh has ordered lists
          const freshNum = freshZip.file('word/numbering.xml');
          if (freshNum && !origZip.file('word/numbering.xml')) {
            origZip.file('word/numbering.xml', await freshNum.async('uint8array'));
          }

          // Patch existing header1.xml / footer1.xml if present and user edited them
          const freshHdr = freshZip.file('word/header1.xml');
          if (freshHdr && origZip.file('word/header1.xml')) {
            origZip.file('word/header1.xml', await freshHdr.async('uint8array'));
          }
          const freshFtr = freshZip.file('word/footer1.xml');
          if (freshFtr && origZip.file('word/footer1.xml')) {
            origZip.file('word/footer1.xml', await freshFtr.async('uint8array'));
          }

          const patchedBody = `<w:body>${freshInner}${origSectMatch ? origSectMatch[0] : ''}</w:body>`;
          const patchedDocXml = origDocXml.replace(/<w:body>[\s\S]*?<\/w:body>/, patchedBody);
          origZip.file('word/document.xml', patchedDocXml);
          return origZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
        }
      }
    } catch {
      // Fallback cleanly to freshly generated DOCX if original archive had non-standard layout
    }
  }

  return freshBytes;
}
