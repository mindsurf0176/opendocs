import { serializeNative } from './nativeXml';
import { importProjection } from './nativeProjection';
import {fitCandidates,fitSegments} from './fitRich';
import type { AgentPatchOp } from '../agent/engine';
import type { RichBaselineSnapshot, RichDocumentModel } from '../types/document';
import {
  patchDocxInPlace,
  patchDocxRichInPlace,
  patchHwpxInPlace,
  patchHwpxRichInPlace,
  type RichInPlaceEditPlan,
} from './inPlaceXml';

export interface RichInPlacePatchResult {
  fitNote?: string;
  bytes: Uint8Array;
  log: string[];
  ops?: AgentPatchOp[];
  plan?: RichInPlaceEditPlan;
}

export function createRichBaseline(
  model: Pick<RichDocumentModel, 'html' | 'headerText' | 'footerText'>,
): RichBaselineSnapshot {
  return {
    html: model.html,
    headerText: model.headerText,
    footerText: model.footerText,
  };
}

function getDirectTableRows(table: Element): Element[] {
  const rows: Element[] = [];
  for (const child of Array.from(table.children)) {
    const tag = child.tagName.toLowerCase();
    if (tag === 'tr') {
      rows.push(child);
    } else if (tag === 'thead' || tag === 'tbody' || tag === 'tfoot') {
      for (const grand of Array.from(child.children)) {
        if (grand.tagName.toLowerCase() === 'tr') rows.push(grand);
      }
    }
  }
  return rows;
}

function getDirectRowCells(row: Element): Element[] {
  return Array.from(row.children).filter((child) => {
    const tag = child.tagName.toLowerCase();
    return tag === 'td' || tag === 'th';
  });
}

function countOccurrences(haystack: string, needle: string): number {
  if (!needle) return 0;
  return haystack.split(needle).length - 1;
}

function normalizeCssColor(val: string): string {
  const rgb = val.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (!rgb) return val.trim().toLowerCase();
  const hex = [rgb[1], rgb[2], rgb[3]]
    .map((n) => Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, '0'))
    .join('');
  return `#${hex}`;
}

function normalizeStyleAttr(raw: string): string {
  return raw
    .split(';')
    .map((decl) => decl.trim())
    .filter(Boolean)
    .map((decl) => {
      const colon = decl.indexOf(':');
      if (colon < 0) return decl.toLowerCase();
      const prop = decl.slice(0, colon).trim().toLowerCase();
      const val = normalizeCssColor(decl.slice(colon + 1));
      return `${prop}:${val}`;
    })
    .filter((decl) => !decl.startsWith('text-align:') || decl !== 'text-align:left')
    .sort()
    .join(';');
}

function isTrailingBreak(el: Element): boolean {
  return el.tagName.toLowerCase() === 'br' && el.classList.contains('ProseMirror-trailingBreak');
}

function readInlineText(node: Node): string {
  if (node.nodeType === 3) return node.textContent ?? '';
  if (node.nodeType !== 1) return '';
  const el = node as Element;
  const tag = el.tagName.toLowerCase();
  if (tag === 'br') return isTrailingBreak(el) ? '' : '\n';
  return Array.from(el.childNodes).map(readInlineText).join('');
}

function readCellText(cell: Element): string {
  const blockChildren = Array.from(cell.children).filter((ch) => {
    const t = ch.tagName.toLowerCase();
    return ['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'pre', 'blockquote'].includes(t);
  });
  if (blockChildren.length > 0) {
    return blockChildren.map(readInlineText).join('\n');
  }
  return readInlineText(cell);
}

const MARK_TAGS = new Set(['strong', 'b', 'em', 'i', 'u', 's', 'strike', 'del', 'code', 'a', 'mark', 'span']);

function canonicalTagToken(el: Element): string | null {
  let tag = el.tagName.toLowerCase();
  if (tag === 'b') tag = 'strong';
  if (tag === 'i') tag = 'em';
  if (tag === 'strike' || tag === 'del') tag = 's';
  if (!MARK_TAGS.has(tag)) return null;
  if (tag === 'a') return `a:${el.getAttribute('href') ?? ''}`;
  if (tag === 'span') {
    const style = normalizeStyleAttr(el.getAttribute('style') ?? '');
    return style ? `span:${style}` : null;
  }
  if (tag === 'mark') {
    const style = normalizeStyleAttr(el.getAttribute('style') ?? '');
    return `mark:${style}`;
  }
  return tag;
}

function extractMarksSignature(el: Element, rootTag: string): string {
  const tokens = new Set<string>();
  const align = normalizeStyleAttr(el.getAttribute('style') ?? '');
  if (align) tokens.add(`block-style:${align}`);

  const visit = (node: Element) => {
    for (const child of Array.from(node.children)) {
      const token = canonicalTagToken(child);
      if (token && readInlineText(child).length > 0) {
        tokens.add(token);
      }
      visit(child);
    }
  };
  visit(el);
  return `${rootTag}[${Array.from(tokens).sort().join(',')}]`;
}

interface ExtractedCell {
  text: string;
  colSpan: number;
  rowSpan: number;
  hasNestedTable: boolean;
  marksSig: string;
}

interface ExtractedBlock {
  kind: string;
  text: string;
  marksSig: string;
  imageCount: number;
}

const LEAF_BLOCK_TAGS = new Set(['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'pre']);
const CONTAINER_BLOCK_TAGS = new Set(['ul', 'ol', 'li', 'blockquote', 'div', 'section', 'article']);

function extractRichStructure(html: string): {
  tables: ExtractedCell[][][];
  bodyBlocks: ExtractedBlock[];
} {
  const doc = new DOMParser().parseFromString(html, 'text/html');

  const tables: ExtractedCell[][][] = Array.from(doc.querySelectorAll('table')).map((table) =>
    getDirectTableRows(table).map((row) =>
      getDirectRowCells(row).map((cell) => ({
        text: readCellText(cell),
        colSpan: Math.max(1, Number(cell.getAttribute('colspan') ?? '1')),
        rowSpan: Math.max(1, Number(cell.getAttribute('rowspan') ?? '1')),
        hasNestedTable: Boolean(cell.querySelector('table')),
        marksSig: extractMarksSignature(cell, 'td'),
      })),
    ),
  );

  const bodyBlocks: ExtractedBlock[] = [];
  const collectContainer = (root: Element) => {
    for (const child of Array.from(root.children)) {
      const tag = child.tagName.toLowerCase();
      if (tag === 'table' || tag === 'hr' || tag === 'colgroup' || tag === 'col') continue;
      if (LEAF_BLOCK_TAGS.has(tag)) {
        bodyBlocks.push({
          kind: tag,
          text: readInlineText(child),
          marksSig: extractMarksSignature(child, tag),
          imageCount: child.querySelectorAll('img').length,
        });
      } else if (CONTAINER_BLOCK_TAGS.has(tag)) {
        const hasChildBlocks = Array.from(child.children).some((grand) => {
          const gt = grand.tagName.toLowerCase();
          return LEAF_BLOCK_TAGS.has(gt) || CONTAINER_BLOCK_TAGS.has(gt) || gt === 'table';
        });
        if (hasChildBlocks) {
          collectContainer(child);
        } else {
          bodyBlocks.push({
            kind: tag,
            text: readInlineText(child),
            marksSig: extractMarksSignature(child, tag),
            imageCount: child.querySelectorAll('img').length,
          });
        }
      }
    }
  };
  collectContainer(doc.body);

  return { tables, bodyBlocks };
}

function masksMatchOrEmpty(a: { text: string; marksSig: string }, b: { text: string; marksSig: string }): boolean {
  if (a.text === '' || b.text === '') {
    // Allow clearing or typing into a previously blank block without false format mismatch.
    return a.marksSig.split('[')[0] === b.marksSig.split('[')[0];
  }
  return a.marksSig === b.marksSig;
}

/**
 * Computes a complete structural/index-based in-place XML edit plan between a baseline
 * snapshot and the current RichDocumentModel. Handles TipTap HTML normalizations, empty cells,
 * duplicate/short text blocks, multi-line cells, Enter/Backspace paragraphs, and headers/footers.
 */
export function buildRichInPlacePlan(
  current: Pick<RichDocumentModel, 'html' | 'headerText' | 'footerText'>,
  baseline: RichBaselineSnapshot,
): RichInPlaceEditPlan | null {
  if (typeof DOMParser === 'undefined') return null;

  const before = extractRichStructure(baseline.html);
  const after = extractRichStructure(current.html);

  if (before.tables.length !== after.tables.length) return null;

  const tableCells: RichInPlaceEditPlan['tableCells'] = [];
  for (let tableIndex = 0; tableIndex < before.tables.length; tableIndex++) {
    const oldRows = before.tables[tableIndex];
    const newRows = after.tables[tableIndex];
    if (oldRows.length !== newRows.length) return null;

    for (let row = 0; row < oldRows.length; row++) {
      const oldCells = oldRows[row];
      const newCells = newRows[row];
      if (oldCells.length !== newCells.length) return null;

      for (let col = 0; col < oldCells.length; col++) {
        const oldC = oldCells[col];
        const newC = newCells[col];
        if (oldC.colSpan !== newC.colSpan || oldC.rowSpan !== newC.rowSpan) return null;
        if (oldC.text === newC.text) continue;
        if (oldC.hasNestedTable || newC.hasNestedTable) return null;
        if (!masksMatchOrEmpty(oldC, newC)) return null;
        tableCells.push({ tableIndex, row, col, text: newC.text });
      }
    }
  }

  const oldBlocks = before.bodyBlocks;
  const newBlocks = after.bodyBlocks;
  const oldImgCount = oldBlocks.reduce((s, b) => s + b.imageCount, 0);
  const newImgCount = newBlocks.reduce((s, b) => s + b.imageCount, 0);
  if (oldImgCount !== newImgCount) return null;

  if (oldBlocks.length === newBlocks.length) {
    for (let i = 0; i < oldBlocks.length; i++) {
      const oldB = oldBlocks[i];
      const newB = newBlocks[i];
      if (oldB.imageCount !== newB.imageCount) return null;
      if (oldB.text !== newB.text && !masksMatchOrEmpty(oldB, newB)) {
        return null;
      }
    }
  } else {
    // Reject Enter/Backspace in-place patch if non-boundary formatting tags changed or images moved inside removed ranges.
    let prefix = 0;
    const minLen = Math.min(oldBlocks.length, newBlocks.length);
    while (prefix < minLen && oldBlocks[prefix].text === newBlocks[prefix].text) {
      if (!masksMatchOrEmpty(oldBlocks[prefix], newBlocks[prefix])) return null;
      prefix++;
    }
    let suffix = 0;
    while (
      suffix < minLen - prefix &&
      oldBlocks[oldBlocks.length - 1 - suffix].text ===
        newBlocks[newBlocks.length - 1 - suffix].text
    ) {
      if (
        !masksMatchOrEmpty(
          oldBlocks[oldBlocks.length - 1 - suffix],
          newBlocks[newBlocks.length - 1 - suffix],
        )
      ) {
        return null;
      }
      suffix++;
    }
    const oldMidImgs = oldBlocks
      .slice(prefix, oldBlocks.length - suffix)
      .reduce((s, b) => s + b.imageCount, 0);
    const newMidImgs = newBlocks
      .slice(prefix, newBlocks.length - suffix)
      .reduce((s, b) => s + b.imageCount, 0);
    if (oldMidImgs > 0 || newMidImgs > 0) return null;
  }

  const plan: RichInPlaceEditPlan = {
    tableCells,
    baselineBodyTexts: oldBlocks.map((b) => b.text),
    currentBodyTexts: newBlocks.map((b) => b.text),
  };
  if (current.headerText !== baseline.headerText) {
    plan.headerText = current.headerText ?? '';
  }
  if (current.footerText !== baseline.footerText) {
    plan.footerText = current.footerText ?? '';
  }

  return plan;
}

function maskTextNodes(root: Node): void {
  for (const child of Array.from(root.childNodes)) {
    if (child.nodeType === 3) {
      child.textContent = '#';
    } else if (child.hasChildNodes()) {
      maskTextNodes(child);
    }
  }
}

function normalizeShape(doc: Document): string {
  const clone = doc.body.cloneNode(true) as HTMLElement;
  maskTextNodes(clone);
  return clone.innerHTML;
}

/**
 * Legacy strict AgentPatchOp[] diff preserved for explicit MCP/CLI op compatibility.
 */
export function buildRichInPlaceOps(
  current: Pick<RichDocumentModel, 'html' | 'headerText' | 'footerText'>,
  baseline: RichBaselineSnapshot,
): AgentPatchOp[] | null {
  if (typeof DOMParser === 'undefined') return null;

  const ops: AgentPatchOp[] = [];

  if (current.headerText !== baseline.headerText) {
    ops.push({ op: 'set_header', text: current.headerText ?? '' });
  }
  if (current.footerText !== baseline.footerText) {
    ops.push({ op: 'set_footer', text: current.footerText ?? '' });
  }

  const parse = (html: string) => new DOMParser().parseFromString(html, 'text/html');
  const before = parse(baseline.html);
  const after = parse(current.html);

  if (normalizeShape(before) !== normalizeShape(after)) {
    return null;
  }

  const oldTables = Array.from(before.querySelectorAll('table'));
  const newTables = Array.from(after.querySelectorAll('table'));
  if (oldTables.length !== newTables.length) return null;

  for (let tableIndex = 0; tableIndex < oldTables.length; tableIndex++) {
    const oldRows = getDirectTableRows(oldTables[tableIndex]);
    const newRows = getDirectTableRows(newTables[tableIndex]);
    if (oldRows.length !== newRows.length) return null;

    for (let row = 0; row < oldRows.length; row++) {
      const oldCells = getDirectRowCells(oldRows[row]);
      const newCells = getDirectRowCells(newRows[row]);
      if (oldCells.length !== newCells.length) return null;

      for (let col = 0; col < oldCells.length; col++) {
        const oldText = oldCells[col].textContent ?? '';
        const newText = newCells[col].textContent ?? '';
        if (oldText === newText) continue;
        if (/[\r\n]/.test(newText)) return null;
        if (oldCells[col].querySelector('table')) return null;
        ops.push({ op: 'set_table_cell', tableIndex, row, col, text: newText });
      }
    }
  }

  const isInsideTable = (el: Element) => Boolean(el.closest('table'));
  const oldBlocks = Array.from(before.querySelectorAll('p,h1,h2,h3,h4,h5,h6')).filter(
    (el) => !isInsideTable(el),
  );
  const newBlocks = Array.from(after.querySelectorAll('p,h1,h2,h3,h4,h5,h6')).filter(
    (el) => !isInsideTable(el),
  );
  if (oldBlocks.length !== newBlocks.length) return null;

  const replaceOps: Array<{ op: 'replace_text'; find: string; replace: string; all: false }> = [];
  const beforeFullText = before.body.textContent ?? '';

  for (let i = 0; i < oldBlocks.length; i++) {
    const find = oldBlocks[i].textContent ?? '';
    const replace = newBlocks[i]?.textContent ?? '';
    if (find === replace) continue;
    if (!find || /[\r\n]/.test(replace) || countOccurrences(beforeFullText, find) !== 1) {
      return null;
    }
    replaceOps.push({ op: 'replace_text', find, replace, all: false });
  }

  if (
    replaceOps.some((op, i) =>
      replaceOps.some((other, j) => i !== j && other.replace.includes(op.find)),
    )
  ) {
    return null;
  }

  ops.push(...replaceOps);
  return ops;
}

function hasPlanChanges(plan: RichInPlaceEditPlan): boolean {
  if (plan.headerText !== undefined || plan.footerText !== undefined) return true;
  if (plan.tableCells.length > 0) return true;
  if (plan.baselineBodyTexts.length !== plan.currentBodyTexts.length) return true;
  for (let i = 0; i < plan.baselineBodyTexts.length; i++) {
    if (plan.baselineBodyTexts[i] !== plan.currentBodyTexts[i]) return true;
  }
  return false;
}

/**
 * Attempts a lossless in-place XML patch on an existing DOCX or HWPX archive using
 * the recorded baseline snapshot. Returns `null` if no patch is possible or safe.
 */
export async function patchRichDocumentInPlace(
  current: RichDocumentModel,
  baseline: RichBaselineSnapshot,
  targetFormat: 'docx' | 'hwpx',
): Promise<RichInPlacePatchResult | null> {
  if (!current.originalBytes) return null;

  if (current.native && current.originalFormat === targetFormat) {
    if (current.native.unsupported) return null;
    if (current.native.projection === current.html) {
      return serializeNative(current, baseline, current.native, targetFormat);
    }
    // Older callers can still submit the HTML model. Never mix that path with pending commands.
    let adapted;
    try { adapted = importProjection(current); } catch { return null; }
    if (adapted) return serializeNative(current,baseline,adapted,targetFormat);
    if (current.native.commands.length || current.formMode) return null;
  }
  const plan = buildRichInPlacePlan(current, baseline);
  if (plan) {
    if (!hasPlanChanges(plan)) {
      if (current.native && current.html !== baseline.html) return null;
      return { bytes: current.originalBytes, log: ['in-place rich: no changes'], plan };
    }
    if (current.originalFormat === targetFormat) {
      const richPatcher = targetFormat === 'docx' ? patchDocxRichInPlace : patchHwpxRichInPlace;
      const richResult = await richPatcher(current.originalBytes, plan);
      if (richResult) {
        return { bytes: richResult.bytes, log: richResult.log, plan };
      }
    }
  }

  if (current.native) return null;
  // Fallback to legacy text-only op patcher when wrapper XML isn't block-aligned
  if (current.originalFormat !== targetFormat) return null;
  const ops = buildRichInPlaceOps(current, baseline);
  if (ops === null) return null;
  if (ops.length === 0) {
    return { bytes: current.originalBytes, log: ['in-place rich: no changes'], ops };
  }

  const patcher = targetFormat === 'docx' ? patchDocxInPlace : patchHwpxInPlace;
  const result = await patcher(current.originalBytes, ops);
  if (!result) return null;
  if (result.log.some((line) => line.includes('0 hit(s)'))) return null;

  return { bytes: result.bytes, log: result.log, ops };
}

const inFlightPrepare = new WeakMap<
  RichDocumentModel,
  { baseline: RichBaselineSnapshot | undefined; promise: Promise<RichInPlacePatchResult | null> }
>();

/** One path for original-layout preview, autosave, explicit save and validation. */
export function prepareOriginal(model: RichDocumentModel, baseline = model.originalBaseline): Promise<RichInPlacePatchResult | null> {
  const active = inFlightPrepare.get(model);
  if (active && active.baseline === baseline) return active.promise;
  const promise = prepareOriginalImpl(model, baseline).finally(() => {
    if (inFlightPrepare.get(model)?.promise === promise) inFlightPrepare.delete(model);
  });
  inFlightPrepare.set(model, { baseline, promise });
  return promise;
}

async function prepareOriginalImpl(model: RichDocumentModel, baseline = model.originalBaseline):Promise<RichInPlacePatchResult|null> {
  const {originalFormat: format,originalBytes} = model;
  if (!originalBytes || !baseline) return null;
  const locked = model.formMode || model.layoutLocked;
  const headerChanged = model.headerText !== baseline.headerText || model.footerText !== baseline.footerText;
  if (!model.native && !headerChanged && model.html===baseline.html) return {bytes:originalBytes,log:[]};
  if (locked && headerChanged) throw Error('원본 고정 중에는 머리글과 바닥글을 바꿀 수 없습니다.');
  if (locked && model.native?.unsupported) throw Error('원본 고정 중에는 문서 구조를 바꿀 수 없습니다. 실행 취소해 주세요.');
  if (locked && model.native?.projection!==model.html && !model.native?.unsupported) {
    const native = model.native && importProjection(model);
    if (!native) throw Error('원본에 적용할 수 없는 편집입니다. 구조를 바꾸려면 원본 고정을 해제하세요.');
    model={...model,native};
  }
  const {native}=model;
  if (locked && native?.commands.some(c=>c.op==='split_paragraph'||c.op==='join_paragraph')) {
    throw Error('원본 고정 중에는 문단 수를 바꿀 수 없습니다.');
  }
  const serialize = async (input:RichDocumentModel) => {
    if (format==='hwp') {
      if (!headerChanged && !input.native?.commands.length && input.html===baseline.html) return {bytes:originalBytes,log:[]};
      if (!input.native || input.native.unsupported || input.native.projection!==input.html || headerChanged) return null;
      return (await import('./nativeHwp')).serializeNativeHwp(input);
    }
    return patchRichDocumentInPlace(input,baseline,format);
  };
  const result = await serialize(model);
  if (!locked || !result || !native?.commands.length) return result;
  const {verifyFormLayout}=await import('../platform/formLayout');
  const changed = new Set(native.commands.map(c=>c.target));
  if (model.formMode && native.paragraphs.some(p=>changed.has(p.id) && !p.cell)) throw Error('양식 작성 중에는 표의 칸만 바꿀 수 있습니다.');
  const verify = (bytes:Uint8Array)=>verifyFormLayout(format,originalBytes,bytes,native.paragraphs,changed);
  const minimumLines = new Map<string, number>();
  const issue = await verifyFormLayout(format,originalBytes,result.bytes,native.paragraphs,changed,minimumLines);
  if (!issue) return result;
  if (format === 'docx' && minimumLines.size && issue.includes('다른 내용이나 표 위치') &&
      native.commands.every(c => c.op === 'replace_range')) {
    const adjusted = await serializeNative(model, baseline, native, format, minimumLines);
    if (adjusted && !(await verify(adjusted.bytes))) {
      const note = '편집한 문단의 최소 줄 높이를 원래 높이에 맞췄습니다.';
      return {...adjusted,fitNote:note,log:[...adjusted.log,note]};
    }
  }
  if (!/확인할 수 없|비교하지 못|불러오|지원하지 않/.test(issue)) {
    const segments = fitSegments(model);
    for (const attempt of fitCandidates(native,segments)) {
      const adjusted = await serialize({...model,native:attempt.native});
      if (!adjusted || await verify(adjusted.bytes)) continue;
      // Restore the original type style in other edited fields wherever possible.
      // Verify whole groups together so a single overflow in a long form needs
      // only a logarithmic number of additional renders.
      let best = adjusted;
      let kept = segments;
      const restore = async (targets:string[]):Promise<void> => {
        if (!targets.length) return;
        const group = new Set(targets);
        const subset = kept.filter(s=>!group.has(s.target));
        if (subset.length) {
          const candidate = Array.from(fitCandidates(native,subset)).find(c=>c.fraction===attempt.fraction);
          if (candidate) {
            const rendered = await serialize({...model,native:candidate.native});
            if (rendered && !(await verify(rendered.bytes))) {
              kept = subset;
              best = rendered;
              return;
            }
          }
        }
        if (targets.length>1) {
          const mid=Math.ceil(targets.length/2);
          await restore(targets.slice(0,mid));
          await restore(targets.slice(mid));
        }
      };
      const targets = Array.from(new Set(segments.map(s=>s.target)));
      if (targets.length>1) await restore(targets);
      return {...best,fitNote:attempt.note,log:[...best.log,attempt.note]};
    }
  }
  throw Error(issue);
}
