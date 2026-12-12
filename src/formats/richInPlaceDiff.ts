import type { AgentPatchOp } from '../agent/engine';
import type { RichBaselineSnapshot, RichDocumentModel } from '../types/document';
import { patchDocxInPlace, patchHwpxInPlace } from './inPlaceXml';

export interface RichInPlacePatchResult {
  bytes: Uint8Array;
  log: string[];
  ops: AgentPatchOp[];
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

/**
 * Computes surgical in-place XML patch operations between a baseline snapshot and
 * the current RichDocumentModel. Returns `null` if structural or formatting changes
 * (or ambiguous duplicate paragraph text) prevent a guaranteed-safe in-place patch.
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

  // 1) Address table cell edits precisely by (tableIndex, row, col).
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
        // Skip nested-table cells safely by falling back to model rebuild.
        if (oldCells[col].querySelector('table')) return null;
        ops.push({ op: 'set_table_cell', tableIndex, row, col, text: newText });
      }
    }
  }

  // 2) Address non-table paragraph text changes with strict uniqueness/collision checks.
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
    // replace_text has no paragraph index; reject empty, multiline, or duplicate/substring hits.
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

/**
 * Attempts a lossless in-place XML patch on an existing DOCX or HWPX archive using
 * the recorded baseline snapshot. Returns `null` if no patch is possible or safe.
 */
export async function patchRichDocumentInPlace(
  current: RichDocumentModel,
  baseline: RichBaselineSnapshot,
  targetFormat: 'docx' | 'hwpx',
): Promise<RichInPlacePatchResult | null> {
  if (!current.originalBytes || current.originalFormat !== targetFormat) return null;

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
