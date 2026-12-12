import JSZip from 'jszip';
import type { AgentPatchOp } from '../agent/engine';
import type { WorkbookModel } from '../types/document';
import { cellKey, evaluateCellValue, parseCellRef, parseXlsx } from './spreadsheet';
import {
  canonicalStyleKey,
  inspectXlsxPreservedFeatures,
  patchXlsxCellsInPlace,
  type XlsxCellEdit,
  type XlsxInPlacePatchResult,
} from './xlsxInPlace';
import { inspectOfficePreservedFeatures } from './officeFeatures';

export { inspectOfficePreservedFeatures, inspectXlsxPreservedFeatures };

function serializeXmlDoc(doc: Document): string {
  if (typeof XMLSerializer !== 'undefined') {
    const raw = new XMLSerializer().serializeToString(doc);
    return raw.startsWith('<?xml') ? raw : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${raw}`;
  }
  const el = doc.documentElement;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${el.outerHTML}`;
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

const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const PROTECTED_LOCAL_NAMES = new Set([
  'secPr',
  'sectPr',
  'ctrl',
  'tbl',
  'pic',
  'drawing',
  'pict',
]);
const STRIP_ON_CLONE_NAMES = new Set([
  ...PROTECTED_LOCAL_NAMES,
  'bookmarkStart',
  'bookmarkEnd',
  'commentRangeStart',
  'commentRangeEnd',
]);

function hasProtectedDescendant(el: Element): boolean {
  const all = el.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    if (PROTECTED_LOCAL_NAMES.has(all[i].localName)) return true;
  }
  return false;
}

function getDirectParagraphTextNodes(
  p: Element,
  format: 'docx' | 'hwpx' | 'pptx',
): Element[] {
  if (format === 'pptx') return getLocalElements(p, 't');
  const tNodes: Element[] = [];
  if (format === 'hwpx') {
    for (const run of getDirectChildren(p, 'run')) {
      for (let i = 0; i < run.children.length; i++) {
        if (run.children[i].localName === 't') tNodes.push(run.children[i]);
      }
    }
    return tNodes;
  }
  for (let i = 0; i < p.children.length; i++) {
    const child = p.children[i];
    if (child.localName === 'r') {
      for (let j = 0; j < child.children.length; j++) {
        if (child.children[j].localName === 't') tNodes.push(child.children[j]);
      }
    } else if (child.localName === 'hyperlink') {
      for (const r of getDirectChildren(child, 'r')) {
        for (let j = 0; j < r.children.length; j++) {
          if (r.children[j].localName === 't') tNodes.push(r.children[j]);
        }
      }
    }
  }
  return tNodes;
}

function readDirectParagraphText(p: Element, format: 'docx' | 'hwpx'): string {
  return getDirectParagraphTextNodes(p, format)
    .map((t) => t.textContent ?? '')
    .join('');
}

function setSingleParagraphText(
  p: Element,
  text: string,
  format: 'docx' | 'hwpx' | 'pptx',
): boolean {
  const tNodes = getDirectParagraphTextNodes(p, format);
  if (tNodes.length > 0) {
    tNodes[0].textContent = text;
    if (/^\s|\s$/.test(text)) tNodes[0].setAttributeNS(XML_NS, 'xml:space', 'preserve');
    for (let i = 1; i < tNodes.length; i++) tNodes[i].textContent = '';
    return true;
  }

  const doc = p.ownerDocument;
  if (!doc) return false;
  const ns = p.namespaceURI;
  const prefix = p.prefix ? `${p.prefix}:` : '';

  if (format === 'hwpx') {
    let run = getDirectChildren(p, 'run').find(
      (r) =>
        !Array.from(r.children).some((c) => PROTECTED_LOCAL_NAMES.has(c.localName)),
    );
    if (!run) {
      run = doc.createElementNS(ns, `${prefix}run`);
      const donorRun = getDirectChildren(p, 'run')[0];
      const charPrId = donorRun?.getAttribute('charPrIDRef') ?? '0';
      run.setAttribute('charPrIDRef', charPrId);
      p.appendChild(run);
    }
    const t = doc.createElementNS(ns, `${prefix}t`);
    t.textContent = text;
    if (/^\s|\s$/.test(text)) t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    run.appendChild(t);
    return true;
  }

  // DOCX / PPTX empty paragraph or empty cell
  const rName = format === 'docx' ? `${prefix}r` : 'a:r';
  const tName = format === 'docx' ? `${prefix}t` : 'a:t';
  const rNs = format === 'docx' ? ns : 'http://schemas.openxmlformats.org/drawingml/2006/main';
  let run = getDirectChildren(p, 'r')[0];
  if (!run) {
    run = doc.createElementNS(rNs, rName);
    if (format === 'docx') {
      const pPr = getDirectChildren(p, 'pPr')[0];
      const donorRPr = pPr ? getDirectChildren(pPr, 'rPr')[0] : undefined;
      if (donorRPr) run.appendChild(donorRPr.cloneNode(true));
    }
    p.appendChild(run);
  }
  const t = doc.createElementNS(rNs, tName);
  t.textContent = text;
  if (/^\s|\s$/.test(text)) t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
  run.appendChild(t);
  return true;
}

function cloneCleanParagraph(
  templateP: Element,
  format: 'docx' | 'hwpx' | 'pptx',
  nextHwpxId?: () => string,
): Element {
  const clone = templateP.cloneNode(true) as Element;
  const all = Array.from(clone.getElementsByTagName('*'));
  for (const el of all) {
    if (STRIP_ON_CLONE_NAMES.has(el.localName)) {
      el.parentNode?.removeChild(el);
    }
  }
  if (format === 'hwpx') {
    for (const run of getDirectChildren(clone, 'run')) {
      if (run.children.length === 0) run.parentNode?.removeChild(run);
    }
    if (clone.hasAttribute('id') && nextHwpxId) {
      clone.setAttribute('id', nextHwpxId());
    }
  }
  return clone;
}

/**
 * Replaces text across a sequence of <w:t>, <hp:t>, or <a:t> nodes inside a paragraph,
 * cleanly handling real-world Word/Hangul/PowerPoint run-splitting (where a single Korean word
 * or placeholder like "{{NAME}}" is split across adjacent runs) while preserving the first
 * matching run's formatting (rPr / charPrIDRef) and leaving all other XML attributes untouched.
 */
function replaceAcrossTextNodes(
  textNodes: Element[],
  find: string,
  replace: string,
  replaceAll: boolean,
): number {
  if (!find || textNodes.length === 0) return 0;

  let totalReplaced = 0;
  let searchFrom = 0;
  let safety = 0;

  while (safety++ < 500) {
    const pieces = textNodes.map((n) => n.textContent ?? '');
    const full = pieces.join('');
    const matchStart = full.indexOf(find, searchFrom);
    if (matchStart === -1) break;
    const matchEnd = matchStart + find.length;

    let cursor = 0;
    let inserted = false;
    for (let i = 0; i < textNodes.length; i++) {
      const text = pieces[i];
      const start = cursor;
      const end = cursor + text.length;
      cursor = end;

      if (end <= matchStart || start >= matchEnd) continue;

      const prefix = start < matchStart ? text.slice(0, matchStart - start) : '';
      const suffix = end > matchEnd ? text.slice(matchEnd - start) : '';

      if (!inserted) {
        textNodes[i].textContent = `${prefix}${replace}${suffix}`;
        if (textNodes[i].localName === 't' && /^\s|\s$/.test(textNodes[i].textContent ?? '')) {
          textNodes[i].setAttributeNS(XML_NS, 'xml:space', 'preserve');
        }
        inserted = true;
      } else {
        textNodes[i].textContent = `${prefix}${suffix}`;
      }
    }

    totalReplaced++;
    searchFrom = matchStart + replace.length;
    if (!replaceAll) break;
  }

  return totalReplaced;
}

function setParagraphsPlainText(
  paragraphs: Element[],
  text: string,
  format: 'docx' | 'hwpx' | 'pptx' = 'pptx',
): boolean {
  if (paragraphs.length === 0) return false;
  if (!text.includes('\n')) {
    if (!setSingleParagraphText(paragraphs[0], text, format)) return false;
    for (let p = 1; p < paragraphs.length; p++) {
      for (const extraT of getDirectParagraphTextNodes(paragraphs[p], format)) {
        extraT.textContent = '';
      }
    }
    return true;
  }

  const lines = text.replace(/\r\n?/g, '\n').split('\n');
  let nextIdNum = Math.floor(Date.now() % 1_000_000) + 10_000;
  const nextHwpxId = () => String(++nextIdNum);

  const shared = Math.min(lines.length, paragraphs.length);
  for (let i = 0; i < shared; i++) {
    if (!setSingleParagraphText(paragraphs[i], lines[i], format)) return false;
  }
  for (let i = lines.length; i < paragraphs.length; i++) {
    for (const extraT of getDirectParagraphTextNodes(paragraphs[i], format)) {
      extraT.textContent = '';
    }
  }
  let anchor = paragraphs[paragraphs.length - 1];
  for (let i = paragraphs.length; i < lines.length; i++) {
    const cloned = cloneCleanParagraph(anchor, format, nextHwpxId);
    if (!setSingleParagraphText(cloned, lines[i], format)) return false;
    anchor.parentNode?.insertBefore(cloned, anchor.nextSibling);
    anchor = cloned;
  }
  return true;
}

function isDocxVContinueCell(tc: Element): boolean {
  const tcPr = getDirectChildren(tc, 'tcPr')[0];
  if (!tcPr) return false;
  const vMerge = getDirectChildren(tcPr, 'vMerge')[0];
  if (!vMerge) return false;
  let val: string | null = vMerge.getAttribute('w:val') ?? vMerge.getAttribute('val');
  if (val === null) {
    for (let i = 0; i < vMerge.attributes.length; i++) {
      const a = vMerge.attributes[i];
      if (a.localName === 'val') {
        val = a.value;
        break;
      }
    }
  }
  return (val ?? 'continue') !== 'restart';
}

export interface RichInPlaceEditPlan {
  headerText?: string;
  footerText?: string;
  tableCells: Array<{ tableIndex: number; row: number; col: number; text: string }>;
  baselineBodyTexts: string[];
  currentBodyTexts: string[];
}

function normAlignText(s: string): string {
  return s.replace(/\s+/gu, '');
}

function countSubOccurrences(haystack: string, needle: string): number {
  if (!needle) return 0;
  return haystack.split(needle).length - 1;
}

function isHwpxTableContainerOnly(p: Element): boolean {
  let hasDirectTbl = false;
  let hasPic = false;
  for (const run of getDirectChildren(p, 'run')) {
    for (let i = 0; i < run.children.length; i++) {
      const name = run.children[i].localName;
      if (name === 'tbl') hasDirectTbl = true;
      if (name === 'pic') hasPic = true;
    }
  }
  return hasDirectTbl && !hasPic && !readDirectParagraphText(p, 'hwpx');
}

function applyBodyParagraphPlan(
  rawParagraphs: Element[],
  baselineTexts: string[],
  currentTexts: string[],
  format: 'docx' | 'hwpx',
  nextHwpxId: () => string,
  log: string[],
): boolean {
  let xmlParagraphs = rawParagraphs;

  // Match aligned XML paragraphs against parsed HTML blocks (ignoring HWPX <hr> rule-only empty paragraphs if needed).
  const matchesBaseline = (cands: Element[]): boolean => {
    if (cands.length !== baselineTexts.length) return false;
    for (let i = 0; i < baselineTexts.length; i++) {
      const expected = normAlignText(baselineTexts[i]);
      const actual = normAlignText(readDirectParagraphText(cands[i], format));
      if (expected !== actual) return false;
    }
    return true;
  };

  let aligned = matchesBaseline(xmlParagraphs);
  if (!aligned && format === 'hwpx' && xmlParagraphs.length > baselineTexts.length) {
    const withoutEmptyUntouched = xmlParagraphs.filter(
      (p) => readDirectParagraphText(p, 'hwpx') !== '' || hasProtectedDescendant(p),
    );
    if (matchesBaseline(withoutEmptyUntouched)) {
      xmlParagraphs = withoutEmptyUntouched;
      aligned = true;
    }
  }

  if (aligned) {
    if (baselineTexts.length === currentTexts.length) {
      let updated = 0;
      for (let i = 0; i < currentTexts.length; i++) {
        if (baselineTexts[i] === currentTexts[i]) continue;
        if (!setSingleParagraphText(xmlParagraphs[i], currentTexts[i], format)) return false;
        updated++;
      }
      log.push(`in-place ${format} paragraphs: ${updated} updated`);
      return true;
    }

    let prefix = 0;
    const minLen = Math.min(baselineTexts.length, currentTexts.length);
    while (prefix < minLen && baselineTexts[prefix] === currentTexts[prefix]) prefix++;

    let suffix = 0;
    while (
      suffix < minLen - prefix &&
      baselineTexts[baselineTexts.length - 1 - suffix] ===
        currentTexts[currentTexts.length - 1 - suffix]
    ) {
      suffix++;
    }

    const oldEnd = baselineTexts.length - suffix;
    const newEnd = currentTexts.length - suffix;
    const oldCount = oldEnd - prefix;
    const newCount = newEnd - prefix;

    if (newCount >= oldCount) {
      const shared = oldCount;
      for (let k = 0; k < shared; k++) {
        if (!setSingleParagraphText(xmlParagraphs[prefix + k], currentTexts[prefix + k], format)) {
          return false;
        }
      }
      const templateIdx = oldEnd - 1 >= 0 ? oldEnd - 1 : 0;
      let anchor = xmlParagraphs[templateIdx];
      if (!anchor) return false;
      for (let k = shared; k < newCount; k++) {
        const cloned = cloneCleanParagraph(anchor, format, nextHwpxId);
        if (!setSingleParagraphText(cloned, currentTexts[prefix + k], format)) return false;
        anchor.parentNode?.insertBefore(cloned, anchor.nextSibling);
        anchor = cloned;
      }
      log.push(`in-place ${format} paragraphs: inserted ${newCount - oldCount}`);
      return true;
    }

    // Deletion: refuse removing paragraphs carrying section/header/table/image controls.
    for (let idx = prefix + newCount; idx < oldEnd; idx++) {
      if (hasProtectedDescendant(xmlParagraphs[idx])) return false;
    }
    for (let k = 0; k < newCount; k++) {
      if (!setSingleParagraphText(xmlParagraphs[prefix + k], currentTexts[prefix + k], format)) {
        return false;
      }
    }
    for (let idx = prefix + newCount; idx < oldEnd; idx++) {
      xmlParagraphs[idx].parentNode?.removeChild(xmlParagraphs[idx]);
    }
    log.push(`in-place ${format} paragraphs: deleted ${oldCount - newCount}`);
    return true;
  }

  // Fallback when paragraph wrapper aligns slightly differently (e.g. <w:sdt>): allow collision-free text-only changes.
  if (baselineTexts.length !== currentTexts.length) return false;
  const baselineFull = baselineTexts.join('\n');
  const ops: Array<{ find: string; replace: string }> = [];
  for (let i = 0; i < baselineTexts.length; i++) {
    const find = baselineTexts[i];
    const replace = currentTexts[i];
    if (find === replace) continue;
    if (!find || /[\r\n]/.test(replace) || countSubOccurrences(baselineFull, find) !== 1) {
      return false;
    }
    ops.push({ find, replace });
  }
  if (
    ops.some((op, i) => ops.some((other, j) => i !== j && other.replace.includes(op.find)))
  ) {
    return false;
  }
  for (const op of ops) {
    let count = 0;
    for (const p of rawParagraphs) {
      const tNodes = getDirectParagraphTextNodes(p, format);
      count += replaceAcrossTextNodes(tNodes, op.find, op.replace, false);
      if (count > 0) break;
    }
    if (count === 0) return false;
  }
  log.push(`in-place ${format} replace_text fallback: ${ops.length} hit(s)`);
  return true;
}

export async function patchHwpxRichInPlace(
  originalBytes: Uint8Array,
  plan: RichInPlaceEditPlan,
): Promise<{ bytes: Uint8Array; log: string[] } | null> {
  const zip = await JSZip.loadAsync(originalBytes);
  const sectionPaths = Object.keys(zip.files)
    .filter((name) => /^contents\/section\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const na = Number(a.match(/section(\d+)/i)?.[1] ?? 0);
      const nb = Number(b.match(/section(\d+)/i)?.[1] ?? 0);
      return na - nb;
    });
  if (sectionPaths.length === 0) return null;

  const sectionDocs = await Promise.all(
    sectionPaths.map(async (p) => {
      const xml = await zip.file(p)!.async('string');
      return { path: p, doc: new DOMParser().parseFromString(xml, 'application/xml') };
    }),
  );

  let maxId = 10000;
  for (const { doc } of sectionDocs) {
    for (const p of getLocalElements(doc, 'p')) {
      const idVal = Number(p.getAttribute('id') ?? '0');
      if (Number.isFinite(idVal) && idVal > maxId) maxId = idVal;
    }
  }
  const nextHwpxId = () => String(++maxId);
  const log: string[] = [];

  if (plan.headerText !== undefined || plan.footerText !== undefined) {
    const entries: Array<['header' | 'footer', string | undefined]> = [
      ['header', plan.headerText],
      ['footer', plan.footerText],
    ];
    for (const [targetTag, text] of entries) {
      if (text === undefined) continue;
      let updated = false;
      for (const { doc } of sectionDocs) {
        const targets = getLocalElements(doc, targetTag);
        if (targets.length > 0) {
          const ps = getLocalElements(targets[0], 'p');
          if (setParagraphsPlainText(ps, text, 'hwpx')) {
            updated = true;
            break;
          }
        }
      }
      if (!updated) return null;
      log.push(`in-place hwpx set_${targetTag}`);
    }
  }

  if (plan.tableCells.length > 0) {
    const allTables = sectionDocs.flatMap(({ doc }) => getLocalElements(doc, 'tbl'));
    for (const cell of plan.tableCells) {
      const tbl = allTables[cell.tableIndex];
      if (!tbl) return null;
      const tr = getDirectChildren(tbl, 'tr')[cell.row];
      if (!tr) return null;
      const tc = getDirectChildren(tr, 'tc')[cell.col];
      if (!tc) return null;
      const subList = getDirectChildren(tc, 'subList')[0];
      const ps = subList ? getDirectChildren(subList, 'p') : getDirectChildren(tc, 'p');
      if (!setParagraphsPlainText(ps, cell.text, 'hwpx')) return null;
      log.push(`in-place hwpx set_table_cell tbl:${cell.tableIndex}[${cell.row},${cell.col}]`);
    }
  }

  const rawParagraphs = sectionDocs.flatMap(({ doc }) =>
    getDirectChildren(doc.documentElement, 'p').filter((p) => !isHwpxTableContainerOnly(p)),
  );
  if (
    !applyBodyParagraphPlan(
      rawParagraphs,
      plan.baselineBodyTexts,
      plan.currentBodyTexts,
      'hwpx',
      nextHwpxId,
      log,
    )
  ) {
    return null;
  }

  for (const { path, doc } of sectionDocs) {
    zip.file(path, serializeXmlDoc(doc));
  }
  zip.file('mimetype', 'application/hwp+zip', { compression: 'STORE' });
  return { bytes: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), log };
}

export async function patchDocxRichInPlace(
  originalBytes: Uint8Array,
  plan: RichInPlaceEditPlan,
): Promise<{ bytes: Uint8Array; log: string[] } | null> {
  const zip = await JSZip.loadAsync(originalBytes);
  const docFile = zip.file('word/document.xml');
  if (!docFile) return null;

  const doc = new DOMParser().parseFromString(await docFile.async('string'), 'application/xml');
  const log: string[] = [];

  for (const [kind, text] of [
    ['header', plan.headerText],
    ['footer', plan.footerText],
  ] as const) {
    if (text === undefined) continue;
    const pattern = kind === 'header' ? /^word\/header\d+\.xml$/i : /^word\/footer\d+\.xml$/i;
    const partPath = Object.keys(zip.files).filter((k) => pattern.test(k)).sort()[0];
    if (!partPath) return null;
    const partDoc = new DOMParser().parseFromString(
      await zip.file(partPath)!.async('string'),
      'application/xml',
    );
    const ps = getLocalElements(partDoc, 'p');
    if (!setParagraphsPlainText(ps, text, 'docx')) return null;
    zip.file(partPath, serializeXmlDoc(partDoc));
    log.push(`in-place docx set_${kind} (${partPath})`);
  }

  if (plan.tableCells.length > 0) {
    const tables = getLocalElements(doc, 'tbl');
    for (const cell of plan.tableCells) {
      const tbl = tables[cell.tableIndex];
      if (!tbl) return null;
      const tr = getDirectChildren(tbl, 'tr')[cell.row];
      if (!tr) return null;
      const visibleTcs = getDirectChildren(tr, 'tc').filter((tc) => !isDocxVContinueCell(tc));
      const tc = visibleTcs[cell.col];
      if (!tc) return null;
      const ps = getDirectChildren(tc, 'p');
      if (!setParagraphsPlainText(ps, cell.text, 'docx')) return null;
      log.push(`in-place docx set_table_cell tbl:${cell.tableIndex}[${cell.row},${cell.col}]`);
    }
  }

  const body = getLocalElements(doc, 'body')[0];
  if (!body) return null;
  const rawParagraphs = getDirectChildren(body, 'p');
  let dummy = 1;
  if (
    !applyBodyParagraphPlan(
      rawParagraphs,
      plan.baselineBodyTexts,
      plan.currentBodyTexts,
      'docx',
      () => String(++dummy),
      log,
    )
  ) {
    return null;
  }

  zip.file('word/document.xml', serializeXmlDoc(doc));
  return { bytes: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), log };
}

export function canPatchHwpxInPlace(ops: AgentPatchOp[]): boolean {
  return (
    ops.length > 0 &&
    ops.every(
      (op) =>
        op.op === 'replace_text' ||
        op.op === 'set_table_cell' ||
        op.op === 'set_header' ||
        op.op === 'set_footer',
    )
  );
}

/**
 * Losslessly patches an existing .hwpx archive directly at the OWPML XML level
 * without HTML round-tripping. Keeps every original borderFill, cell shading,
 * column width, font face, footnote, checkbox/form control, and <hp:secPr> intact.
 */
export async function patchHwpxInPlace(
  originalBytes: Uint8Array,
  ops: AgentPatchOp[],
): Promise<{ bytes: Uint8Array; log: string[] } | null> {
  if (!canPatchHwpxInPlace(ops)) return null;

  const zip = await JSZip.loadAsync(originalBytes);
  const sectionPaths = Object.keys(zip.files)
    .filter((name) => /^contents\/section\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const na = Number(a.match(/section(\d+)/i)?.[1] ?? 0);
      const nb = Number(b.match(/section(\d+)/i)?.[1] ?? 0);
      return na - nb;
    });
  if (sectionPaths.length === 0) return null;

  const sectionDocs = await Promise.all(
    sectionPaths.map(async (p) => {
      const xml = await zip.file(p)!.async('string');
      return { path: p, doc: new DOMParser().parseFromString(xml, 'application/xml') };
    }),
  );

  const log: string[] = [];

  for (const op of ops) {
    if (op.op === 'replace_text') {
      let count = 0;
      for (const { doc } of sectionDocs) {
        const paragraphs = getLocalElements(doc, 'p');
        for (const p of paragraphs) {
          // Only collect direct run->t children of this paragraph (avoid double-processing nested table p's)
          const tNodes: Element[] = [];
          for (const run of getDirectChildren(p, 'run')) {
            for (const child of Array.from(run.children)) {
              if (child.localName === 't') tNodes.push(child);
            }
          }
          count += replaceAcrossTextNodes(tNodes, op.find, op.replace, op.all !== false);
          if (op.all === false && count > 0) break;
        }
        if (op.all === false && count > 0) break;
      }
      log.push(`in-place hwpx replace_text: ${count} hit(s)`);
    } else if (op.op === 'set_table_cell') {
      const allTables = sectionDocs.flatMap(({ doc }) => getLocalElements(doc, 'tbl'));
      const tbl = allTables[op.tableIndex];
      if (!tbl) return null;
      const trs = getDirectChildren(tbl, 'tr');
      const tr = trs[op.row];
      if (!tr) return null;
      const tcs = getDirectChildren(tr, 'tc');
      const tc = tcs[op.col];
      if (!tc) return null;
      const subList = getDirectChildren(tc, 'subList')[0];
      const ps = subList ? getDirectChildren(subList, 'p') : getDirectChildren(tc, 'p');
      if (!setParagraphsPlainText(ps, op.text, 'hwpx')) return null;
      log.push(`in-place hwpx set_table_cell tbl:${op.tableIndex}[${op.row},${op.col}]`);
    } else if (op.op === 'set_header' || op.op === 'set_footer') {
      const targetTag = op.op === 'set_header' ? 'header' : 'footer';
      let updated = false;
      for (const { doc } of sectionDocs) {
        const targets = getLocalElements(doc, targetTag);
        if (targets.length > 0) {
          const ps = getLocalElements(targets[0], 'p');
          if (setParagraphsPlainText(ps, op.text, 'hwpx')) {
            updated = true;
            break;
          }
        }
      }
      if (!updated) {
        // Original HWPX had no header/footer node yet -> fall back cleanly to model serializer
        return null;
      }
      log.push(`in-place hwpx ${op.op}`);
    }
  }

  for (const { path, doc } of sectionDocs) {
    zip.file(path, serializeXmlDoc(doc));
  }
  zip.file('mimetype', 'application/hwp+zip', { compression: 'STORE' });
  const outBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return { bytes: outBytes, log };
}

export function canPatchDocxInPlace(ops: AgentPatchOp[]): boolean {
  return (
    ops.length > 0 &&
    ops.every(
      (op) =>
        op.op === 'replace_text' ||
        op.op === 'set_table_cell' ||
        op.op === 'set_header' ||
        op.op === 'set_footer',
    )
  );
}

/**
 * Losslessly patches an existing .docx archive directly at the OOXML level
 * without HTML round-tripping. Keeps every original Word style, theme, table border,
 * cell shading, footnote, comment, content control, and section page setup intact.
 */
export async function patchDocxInPlace(
  originalBytes: Uint8Array,
  ops: AgentPatchOp[],
): Promise<{ bytes: Uint8Array; log: string[] } | null> {
  if (!canPatchDocxInPlace(ops)) return null;

  const zip = await JSZip.loadAsync(originalBytes);
  const docFile = zip.file('word/document.xml');
  if (!docFile) return null;

  const docXml = await docFile.async('string');
  const doc = new DOMParser().parseFromString(docXml, 'application/xml');
  const log: string[] = [];

  for (const op of ops) {
    if (op.op === 'replace_text') {
      let count = 0;
      const paragraphs = getLocalElements(doc, 'p');
      for (const p of paragraphs) {
        const tNodes: Element[] = [];
        for (const child of Array.from(p.children)) {
          if (child.localName === 'r') {
            for (const rc of Array.from(child.children)) {
              if (rc.localName === 't') tNodes.push(rc);
            }
          } else if (child.localName === 'hyperlink') {
            for (const r of getDirectChildren(child, 'r')) {
              for (const rc of Array.from(r.children)) {
                if (rc.localName === 't') tNodes.push(rc);
              }
            }
          }
        }
        count += replaceAcrossTextNodes(tNodes, op.find, op.replace, op.all !== false);
        if (op.all === false && count > 0) break;
      }
      log.push(`in-place docx replace_text: ${count} hit(s)`);
    } else if (op.op === 'set_table_cell') {
      const tables = getLocalElements(doc, 'tbl');
      const tbl = tables[op.tableIndex];
      if (!tbl) return null;
      const trs = getDirectChildren(tbl, 'tr');
      const tr = trs[op.row];
      if (!tr) return null;
      const tcs = getDirectChildren(tr, 'tc').filter((tc) => !isDocxVContinueCell(tc));
      const tc = tcs[op.col];
      if (!tc) return null;
      const ps = getDirectChildren(tc, 'p');
      if (!setParagraphsPlainText(ps, op.text, 'docx')) return null;
      log.push(`in-place docx set_table_cell tbl:${op.tableIndex}[${op.row},${op.col}]`);
    } else if (op.op === 'set_header' || op.op === 'set_footer') {
      const pattern = op.op === 'set_header' ? /^word\/header\d+\.xml$/i : /^word\/footer\d+\.xml$/i;
      const partPath = Object.keys(zip.files).filter((k) => pattern.test(k)).sort()[0];
      if (!partPath) return null;
      const partXml = await zip.file(partPath)!.async('string');
      const partDoc = new DOMParser().parseFromString(partXml, 'application/xml');
      const ps = getLocalElements(partDoc, 'p');
      if (!setParagraphsPlainText(ps, op.text, 'docx')) return null;
      zip.file(partPath, serializeXmlDoc(partDoc));
      log.push(`in-place docx ${op.op} (${partPath})`);
    }
  }

  zip.file('word/document.xml', serializeXmlDoc(doc));
  const outBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return { bytes: outBytes, log };
}

export function canPatchPptxInPlace(ops: AgentPatchOp[]): boolean {
  return (
    ops.length > 0 &&
    ops.every(
      (op) =>
        op.op === 'replace_text' ||
        op.op === 'set_slide_notes' ||
        op.op === 'set_slide_table_cell' ||
        (op.op === 'set_slide_element' &&
          op.text !== undefined &&
          op.x === undefined &&
          op.y === undefined &&
          op.w === undefined &&
          op.h === undefined &&
          op.fontSize === undefined &&
          op.color === undefined),
    )
  );
}

/**
 * Losslessly patches an existing .pptx archive directly at the slide XML level
 * so slide masters, themes, charts, animations, and exact EMU positions stay 100% intact.
 */
export async function patchPptxInPlace(
  originalBytes: Uint8Array,
  ops: AgentPatchOp[],
): Promise<{ bytes: Uint8Array; log: string[] } | null> {
  if (!canPatchPptxInPlace(ops)) return null;

  const zip = await JSZip.loadAsync(originalBytes);
  const slidePaths = Object.keys(zip.files)
    .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
    .sort((a, b) => {
      const na = Number(a.match(/slide(\d+)\.xml$/i)?.[1] ?? 0);
      const nb = Number(b.match(/slide(\d+)\.xml$/i)?.[1] ?? 0);
      return na - nb;
    });
  if (slidePaths.length === 0) return null;

  const slideDocs = new Map<string, Document>();
  const getSlideDoc = async (slidePath: string): Promise<Document> => {
    let d = slideDocs.get(slidePath);
    if (!d) {
      const xml = await zip.file(slidePath)!.async('string');
      d = new DOMParser().parseFromString(xml, 'application/xml');
      slideDocs.set(slidePath, d);
    }
    return d;
  };

  const log: string[] = [];

  for (const op of ops) {
    if (op.op === 'replace_text') {
      let count = 0;
      const targetPaths =
        op.slide !== undefined
          ? slidePaths[op.slide - 1]
            ? [slidePaths[op.slide - 1]]
            : []
          : slidePaths;
      for (const sp of targetPaths) {
        const doc = await getSlideDoc(sp);
        for (const p of getLocalElements(doc, 'p')) {
          const tNodes = getLocalElements(p, 't');
          count += replaceAcrossTextNodes(tNodes, op.find, op.replace, op.all !== false);
          if (op.all === false && count > 0) break;
        }
        if (op.all === false && count > 0) break;
      }
      log.push(`in-place pptx replace_text: ${count} hit(s)`);
    } else if (op.op === 'set_slide_element') {
      const sp = slidePaths[op.slide - 1];
      if (!sp) return null;
      const doc = await getSlideDoc(sp);
      const textShapes = getLocalElements(doc, 'sp').filter(
        (shape) => getLocalElements(shape, 't').length > 0,
      );
      const targetShape = textShapes[op.elementIndex ?? 0];
      if (!targetShape) return null;
      const ps = getLocalElements(targetShape, 'p');
      if (!setParagraphsPlainText(ps, op.text ?? '')) return null;
      log.push(`in-place pptx set_slide_element slide:${op.slide}`);
    } else if (op.op === 'set_slide_table_cell') {
      const sp = slidePaths[op.slide - 1];
      if (!sp) return null;
      const doc = await getSlideDoc(sp);
      const tables = getLocalElements(doc, 'tbl');
      const tbl = tables[0];
      if (!tbl) return null;
      const tr = getDirectChildren(tbl, 'tr')[op.row];
      const tc = tr ? getDirectChildren(tr, 'tc')[op.col] : null;
      if (!tc) return null;
      const ps = getLocalElements(tc, 'p');
      if (!setParagraphsPlainText(ps, op.text)) return null;
      log.push(`in-place pptx set_slide_table_cell slide:${op.slide}[${op.row},${op.col}]`);
    } else if (op.op === 'set_slide_notes') {
      const sp = slidePaths[op.slide - 1];
      if (!sp) return null;
      const slideNum = sp.match(/slide(\d+)\.xml$/i)?.[1];
      const notesPath = `ppt/notesSlides/notesSlide${slideNum}.xml`;
      const notesFile = zip.file(notesPath);
      if (!notesFile) return null;
      const notesDoc = new DOMParser().parseFromString(
        await notesFile.async('string'),
        'application/xml',
      );
      const nonFieldTs = getLocalElements(notesDoc, 't').filter((t) => {
        let cur: Element | null = t.parentElement;
        while (cur) {
          if (cur.localName === 'fld') return false;
          cur = cur.parentElement;
        }
        return true;
      });
      if (nonFieldTs.length === 0) return null;
      nonFieldTs[0].textContent = op.notes;
      for (let i = 1; i < nonFieldTs.length; i++) nonFieldTs[i].textContent = '';
      zip.file(notesPath, serializeXmlDoc(notesDoc));
      log.push(`in-place pptx set_slide_notes slide:${op.slide}`);
    }
  }

  for (const [sp, doc] of slideDocs.entries()) {
    zip.file(sp, serializeXmlDoc(doc));
  }
  const outBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return { bytes: outBytes, log };
}

export function getInPlaceSkipReason(
  format: 'docx' | 'hwpx' | 'pptx',
  ops: AgentPatchOp[],
): string {
  if (ops.length === 0) return '적용할 연산이 없습니다.';
  const label = format.toUpperCase();
  if (format === 'docx' || format === 'hwpx') {
    const unsupported = ops.find(
      (op) =>
        op.op !== 'replace_text' &&
        op.op !== 'set_table_cell' &&
        op.op !== 'set_header' &&
        op.op !== 'set_footer',
    );
    if (unsupported) {
      return `${unsupported.op} 연산은 원본 ${label} XML 국소 패치를 지원하지 않습니다.`;
    }
    return `원본 ${label} XML에서 대상 노드(표 셀·머리글·바닥글 등)를 직접 패치할 수 없어 재구성 저장으로 전환되었습니다.`;
  }
  const unsupported = ops.find((op) => {
    if (op.op === 'replace_text' || op.op === 'set_slide_notes' || op.op === 'set_slide_table_cell') {
      return false;
    }
    if (
      op.op === 'set_slide_element' &&
      op.text !== undefined &&
      op.x === undefined &&
      op.y === undefined &&
      op.w === undefined &&
      op.h === undefined &&
      op.fontSize === undefined &&
      op.color === undefined
    ) {
      return false;
    }
    return true;
  });
  if (unsupported) {
    return `${unsupported.op} 연산(또는 위치/서식 변경)은 원본 PPTX XML 국소 패치를 지원하지 않습니다.`;
  }
  return '원본 PPTX XML에서 대상 슬라이드·노트·표 노드를 직접 패치할 수 없어 재구성 저장으로 전환되었습니다.';
}

export function checkXlsxOpsInPlaceSupport(
  ops: AgentPatchOp[],
): { ok: true } | { ok: false; reason: string } {
  if (ops.length === 0) {
    return { ok: false, reason: '적용할 연산이 없습니다.' };
  }
  for (const op of ops) {
    if (op.op === 'set_cell') {
      if (op.style && canonicalStyleKey(op.style) !== '') {
        return {
          ok: false,
          reason: `set_cell(${op.cell})의 셀 서식(style) 변경은 원본 XML 국소 패치를 지원하지 않습니다.`,
        };
      }
      continue;
    }
    if (op.op === 'set_range') {
      continue;
    }
    return {
      ok: false,
      reason: `${op.op} 연산은 원본 XLSX XML 국소 패치를 지원하지 않습니다.`,
    };
  }
  return { ok: true };
}

export function canPatchXlsxInPlace(ops: AgentPatchOp[]): boolean {
  return checkXlsxOpsInPlaceSupport(ops).ok;
}

/**
 * Losslessly patches an existing .xlsx archive directly at the OOXML worksheet XML level
 * for surgical cell/range value & formula edits without rebuilding via ExcelJS.
 * Preserves shapes/drawings, borders, number formats, printer settings, themes, and charts.
 */
export async function patchXlsxInPlace(
  originalBytes: Uint8Array,
  ops: AgentPatchOp[],
  preloadedWorkbook?: WorkbookModel,
): Promise<XlsxInPlacePatchResult> {
  const support = checkXlsxOpsInPlaceSupport(ops);
  if (!support.ok) return support;

  const origWorkbook = preloadedWorkbook ?? (await parseXlsx(originalBytes));
  const updatedWorkbook: WorkbookModel = {
    activeSheetIndex: origWorkbook.activeSheetIndex,
    sheets: origWorkbook.sheets.map((s) => ({
      ...s,
      cells: { ...s.cells },
      merges: [...(s.merges ?? [])],
    })),
  };

  const resolveSheetIdx = (selector?: string | number): number => {
    if (selector === undefined) return updatedWorkbook.activeSheetIndex;
    if (typeof selector === 'number') {
      if (selector < 0 || selector >= updatedWorkbook.sheets.length) return -1;
      return selector;
    }
    return updatedWorkbook.sheets.findIndex((s) => s.name === selector);
  };

  const edits: XlsxCellEdit[] = [];

  for (const op of ops) {
    if (op.op === 'set_cell') {
      const sIdx = resolveSheetIdx(op.sheet);
      if (sIdx < 0) {
        return { ok: false, reason: `시트를 찾을 수 없습니다: ${String(op.sheet)}` };
      }
      const ref = parseCellRef(op.cell);
      if (!ref) {
        return { ok: false, reason: `잘못된 셀 좌표입니다: ${op.cell}` };
      }
      const k = cellKey(ref.row, ref.col);
      updatedWorkbook.sheets[sIdx].cells[k] = {
        ...updatedWorkbook.sheets[sIdx].cells[k],
        raw: op.value,
      };
      edits.push({ sheetIndex: sIdx, row: ref.row, col: ref.col, value: op.value });
    } else if (op.op === 'set_range') {
      const sIdx = resolveSheetIdx(op.sheet);
      if (sIdx < 0) {
        return { ok: false, reason: `시트를 찾을 수 없습니다: ${String(op.sheet)}` };
      }
      const start = parseCellRef(op.start);
      if (!start) {
        return { ok: false, reason: `잘못된 시작 셀 좌표입니다: ${op.start}` };
      }
      op.values.forEach((rowVals, rOff) => {
        rowVals.forEach((val, cOff) => {
          const r = start.row + rOff;
          const c = start.col + cOff;
          const k = cellKey(r, c);
          updatedWorkbook.sheets[sIdx].cells[k] = {
            ...updatedWorkbook.sheets[sIdx].cells[k],
            raw: val,
          };
          edits.push({ sheetIndex: sIdx, row: r, col: c, value: val });
        });
      });
    }
  }

  return patchXlsxCellsInPlace(
    originalBytes,
    edits,
    origWorkbook,
    updatedWorkbook,
    evaluateCellValue,
  );
}
