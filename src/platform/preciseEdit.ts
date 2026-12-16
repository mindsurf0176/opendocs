import { checkLocalDetail } from './preciseLocalCheck';
import type { OpenDocument } from '../types/document';
import { applyPatchOps, type AgentPatchOp } from '../agent/engine';
import { openDocumentFromBytes, serializeDocumentToBytes } from '../formats';
import { textChange } from '../formats/nativeText';
import { verifyPackage } from '../formats/verifyPackage';
import { cellKey, colIndexToLetter, parseCellRef } from '../formats/spreadsheet';
import { pptxTextAddress } from '../formats/pptxAnchors';
import { mapNativeLayoutRuns, type LayoutPaintRun } from '../components/HangulLayoutView';
import { mapPptxEditTargets } from '../components/PptxWysiwygOverlay';
import { comparisonGrid, raster, type EditRegion } from './layoutComparison';
import { scaleLayoutRun, type OfficeLayout } from './officeLayout';
import { openPrintLayout } from './printExport';
import { renderSource, type ApplicationOutput, type RenderSource } from './originalRender';

export interface EditSnapshot {
  doc: OpenDocument;
  source: RenderSource;
  output?: ApplicationOutput;
}

type Address =
  | { kind: 'rich'; id: string; revision: string }
  | { kind: 'sheet'; name: string; cell: string }
  | { kind: 'slide'; index: number; path: string; shape: string; row?: number; col?: number };

export interface PrintField {
  address: Address;
  label: string;
  value: string;
}

export interface PageHit {
  box: EditRegion;
  field?: PrintField;
  hint?: string;
}

export interface EditPage {
  index: number;
  count: number;
  image: ImageData;
  fields: PrintField[];
  hits: PageHit[];
  sheet?: string;
}

const stale = '원본 주소나 내용이 달라졌습니다. 문서를 다시 확인하세요.';
const noMatch = '수정한 값이 지정한 원본 위치에 저장되지 않았습니다.';
const limit = 64 * 1024 * 1024;

// The draft has its own revision. No edits or fit adjustments are applied to
// the live editor, and a later save writes precisely the bytes we verified.
export async function startEdit(doc: OpenDocument, output?: ApplicationOutput): Promise<EditSnapshot> {
  if (doc.payload.kind === 'text' || !doc.payload.data.layoutLocked) throw Error(stale);
  const source = await renderSource(doc);
  verifySource({ doc, source, output });
  return { doc: doc.dirty ? await reopen(doc, source) : doc, source, output };
}

async function reopen(previous: OpenDocument, source: RenderSource) {
  const doc = await openDocumentFromBytes(previous.name, source.bytes, {
    forceFormat: source.format, layoutLocked: true,
  });
  if (doc.format !== source.format) throw Error(stale);
  if (doc.payload.kind === 'rich' && previous.payload.kind === 'rich')
    doc.payload.data.formMode = previous.payload.data.formMode;
  return doc;
}

function richFields(doc: OpenDocument) {
  if (doc.payload.kind !== 'rich') return [];
  const { native, formMode } = doc.payload.data;
  if (!native || native.unsupported) return [];
  return native.paragraphs.map((p, index): PrintField | undefined => {
    if (p.locked || (formMode && !p.cell) || (!p.cell && !p.text)) return;
    const cell = p.cell ? ' · ' + (p.cell.row + 1) + '행 ' + (p.cell.col + 1) + '열' : '';
    return { address: { kind: 'rich', id: p.id, revision: native.revision },
      label: '문단 ' + (index + 1) + cell, value: p.text };
  });
}

export function sheetField(doc: OpenDocument, sheet: string, cell: string): PrintField | undefined {
  if (doc.payload.kind !== 'spreadsheet') return;
  const sheets = doc.payload.data.sheets.filter(s => s.name === sheet);
  const ref = parseCellRef(cell);
  if (sheets.length !== 1 || !ref) return;
  const { row, col } = ref;
  const data = sheets[0];
  const covered = data.merges?.some(m => m.sRow <= row && row <= m.eRow && m.sCol <= col && col <= m.eCol &&
    (row !== m.sRow || col !== m.sCol));
  if (covered || row >= data.rowCount || col >= data.colCount) return;
  const name = colIndexToLetter(col) + (row + 1);
  const value = data.cells[cellKey(row, col)]?.raw ?? '';
  if (value.startsWith('=')) return;
  return { address: { kind: 'sheet', name: sheet, cell: name }, label: sheet + '!' + name, value };
}

async function slideFields(snapshot: EditSnapshot, index: number) {
  const { payload } = snapshot.doc;
  if (payload.kind !== 'presentation') return [];
  const slide = payload.data.slides[index];
  if (!slide?.sourcePath) return [];
  const map = await mapPptxEditTargets(snapshot.source.bytes, payload.data);
  return (map[index] ?? []).flatMap(target => {
    const { row, col, shapeId: shape, slidePath: path, elementId, text } = target;
    const owners = slide.elements.filter(el => el.id === elementId && el.shapeId === shape);
    if (!shape || owners.length !== 1 || path !== slide.sourcePath) return [];
    const actual = row === undefined ? owners[0].text : owners[0].tableRows?.[row]?.[col!];
    if (actual !== text) return [];
    const field: PrintField = {
      address: { kind: 'slide', index, path, shape, row, col },
      label: (index + 1) + '쪽 · ' + pptxTextAddress(shape, row, col), value: text,
    };
    return [{ target, field }];
  });
}

function single<T>(items: T[]) {
  return items.length === 1 ? items[0] : undefined;
}

function originalValue(doc: OpenDocument, address: Address): string | undefined {
  if (address.kind === 'sheet') return sheetField(doc, address.name, address.cell)?.value;
  if (address.kind === 'rich') {
    if (doc.payload.kind !== 'rich') return;
    const p = single(doc.payload.data.native?.paragraphs.filter(a => a.id === address.id) ?? []);
    if (p && !p.locked && (!doc.payload.data.formMode || p.cell)) return p.text;
    return;
  }
  if (doc.payload.kind !== 'presentation') return;
  const slide = doc.payload.data.slides[address.index];
  if (slide?.sourcePath !== address.path) return;
  const shape = single(slide.elements.filter(el => el.shapeId === address.shape &&
    (address.row == null ? el.type === 'text' || el.type === 'shape' : el.type === 'table')));
  return address.row == null ? shape?.text : shape?.tableRows?.[address.row]?.[address.col!];
}

export function fieldOperation(doc: OpenDocument, field: PrintField, next: string): AgentPatchOp {
  const { address, value } = field;
  if (originalValue(doc, address) !== value) throw Error(stale);
  if (next === value) throw Error('수정한 내용이 없습니다.');
  for (const ch of next) {
    if (ch < ' ' && ch !== '\n' && ch !== '\t') throw Error('지원하지 않는 제어 문자가 있습니다.');
  }
  if (address.kind === 'sheet') {
    if (next.startsWith('=')) throw Error('수식은 시트 편집기에서 입력하세요.');
    return { op: 'set_cell', sheet: address.name, cell: address.cell, expectedValue: value, value: next };
  }
  const { start, end, text } = textChange(value, next);
  const expectedText = value.slice(start, end);
  if (address.kind === 'rich') {
    if (doc.payload.kind !== 'rich' || address.revision !== doc.payload.data.native?.revision)
      throw Error(stale);
    return { op: 'replace_range', target: address.id, revision: address.revision, start, end, expectedText, text };
  }
  const common = { slide: address.index + 1, shapeId: address.shape, range: { start, end }, expectedText, text };
  return address.row == null ? { op: 'set_slide_element', ...common }
    : { op: 'set_slide_table_cell', ...common, row: address.row, col: address.col! };
}

export async function patchField(snapshot: EditSnapshot, field: PrintField, text: string, signal: AbortSignal) {
  const op = fieldOperation(snapshot.doc, field, text);
  const candidate = applyPatchOps(snapshot.doc, [op]).document;
  const { bytes, actualFormat } = await serializeDocumentToBytes(candidate, snapshot.source.format, {
    allowRebuild: false,
    onFit() { throw Error('글자 크기나 자간을 바꿔야 들어갑니다. 문구를 줄여 주세요.'); },
  });
  signal.throwIfAborted();
  if (actualFormat !== snapshot.source.format || bytes.length > limit)
    throw Error('64 MB 이내의 원래 형식으로 저장할 수 없습니다.');
  const address = field.address;
  if (actualFormat !== 'hwp') {
    const target = address.kind === 'sheet' ? address : {
      kind: 'part' as const, path: address.kind === 'slide' ? address.path : address.id.split('#')[0],
    };
    await verifyPackage(snapshot.source.bytes, bytes, target, signal);
  }
  const source = { format: snapshot.source.format, bytes };
  const doc = await reopen(snapshot.doc, source);
  signal.throwIfAborted();
  if (originalValue(doc, field.address) !== text) throw Error(noMatch);
  if (address.kind === 'rich' && snapshot.doc.payload.kind === 'rich' && doc.payload.kind === 'rich') {
    const before = snapshot.doc.payload.data.native?.paragraphs ?? [];
    const after = doc.payload.data.native?.paragraphs ?? [];
    if (before.length !== after.length || before.some((p, i) =>
      p.id !== after[i].id || (p.id !== address.id && p.text !== after[i].text))) {
      throw Error('다른 문단의 내용이나 위치가 달라져 적용하지 않았습니다.');
    }
  }
  return { doc, source };
}

function open(snapshot: EditSnapshot, date: number, signal: AbortSignal) {
  const source = snapshot.output ? { format: 'pdf' as const, bytes: snapshot.output.pdf } : snapshot.source;
  return openPrintLayout(snapshot.doc.name, source, true, signal, undefined, date);
}

// Coordinates are in comparison pixels. Round outwards to keep the border
// of an antialiased glyph in the selected area.
function boxOf(x: number, y: number, w: number, h: number, scale: number, image: ImageData, pad = 1.5) {
  return {
    left: Math.max(0, Math.floor((x - pad) * scale)),
    top: Math.max(0, Math.floor((y - pad) * scale)),
    right: Math.min(image.width - 1, Math.ceil((x + w + pad) * scale)),
    bottom: Math.min(image.height - 1, Math.ceil((y + h + pad) * scale)),
  };
}

async function targets(snapshot: EditSnapshot, layout: OfficeLayout, index: number,
  image: ImageData, scale: number) {
  const { doc, output } = snapshot;
  const fields: PrintField[] = [];
  const hits: PageHit[] = [];
  const runs = await layout.textRuns?.(index) ?? [];
  const seen = new Map<PrintField, EditRegion>();
  const hit = (field: PrintField, box: EditRegion) => {
    const prev = seen.get(field);
    if (prev) {
      prev.left = Math.min(prev.left, box.left);
      prev.top = Math.min(prev.top, box.top);
      prev.right = Math.max(prev.right, box.right);
      prev.bottom = Math.max(prev.bottom, box.bottom);
    } else seen.set(field, box);
  };
  const box = (run: LayoutPaintRun) => boxOf(run.x, run.y, run.width, run.height, scale, image);
  if (doc.payload.kind === 'rich') {
    const native = doc.payload.data.native;
    const all = richFields(doc);
    if (!output && native) {
      const paint: LayoutPaintRun[] = layout.hangulRuns ?
        layout.hangulRuns(index).map(r => ({ ...scaleLayoutRun(r, .75), source: r.source })) : [...runs];
      const paragraphs = native.paragraphs.map((p, pos) => ({ pos, text: p.text, sourceId: p.id }));
      for (const r of mapNativeLayoutRuns(paragraphs, paint, native, doc.payload.data.formMode)) {
        const field = all[r.paragraph];
        if (field) hit(field, box(!r.text && r.cell ? { ...r, ...r.cell } : r));
      }
    }
    // Show addresses from the visible page first, keeping the whole document searchable.
    for (const field of all) if (field && seen.has(field)) fields.push(field);
    for (const field of all) if (field && !seen.has(field)) fields.push(field);
  } else if (doc.payload.kind === 'spreadsheet') {
    const addresses = new Map<string, PrintField>();
    if (!output) for (const r of runs) {
      if (!r.sheetCell) continue;
      const { sheet, row, col } = r.sheetCell;
      const name = colIndexToLetter(col) + (row + 1);
      const field = addresses.get(name) ?? sheetField(doc, sheet, name);
      if (!field) continue;
      addresses.set(name, field);
      hit(field, box(r));
    }
    fields.push(...addresses.values());
  } else if (doc.payload.kind === 'presentation') {
    for (const { target, field } of await slideFields(snapshot, index)) {
      fields.push(field);
      if (!output && !target.rotation) hit(field, boxOf(target.x * image.width / 100,
        target.y * image.height / 100, target.w * image.width / 100, target.h * image.height / 100, 1, image, 0));
    }
  }
  if (output) {
    // A PDF has no Office source IDs. It can suggest search terms only.
    for (const r of runs) if (r.text.trim() && !r.angle) hits.push({ box: box(r), hint: r.text });
  }
  for (const [field, bounds] of seen) hits.push({ field, box: bounds });
  return { fields, hits: hits.filter(h => h.box.right > h.box.left && h.box.bottom > h.box.top) };
}

export async function readEditPage(snapshot: EditSnapshot, index: number, date: number,
  signal: AbortSignal): Promise<EditPage> {
  const layout = await open(snapshot, date, signal);
  try {
    signal.throwIfAborted();
    if (index < 0 || index >= layout.count) throw Error('해당 쪽을 열 수 없습니다.');
    const size = layout.pageSize(index);
    const grid = comparisonGrid(size, size);
    const image = await raster(layout, index, size, grid, signal);
    const { fields, hits } = await targets(snapshot, layout, index, image, grid.scale);
    signal.throwIfAborted();
    return { image, index, count: layout.count, fields, hits, sheet: layout.sheetName?.(index) };
  } finally {
    layout.destroy();
  }
}

export interface CheckedEdit {
  changed: number;
  pages: number;
  page: number;
  detail: { dpi: number; changed: number; warnings: string[] };
}

function sameData(a: Uint8Array | Uint8ClampedArray, b: Uint8Array | Uint8ClampedArray) {
  if (a === b) return true;
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

export function checkRegion(before: ImageData, after: ImageData, box: EditRegion) {
  const { width, height } = before;
  const { left, top, right, bottom } = box;
  if (width !== after.width || height !== after.height || left < 0 || top < 0 ||
      right < left || bottom < top || right >= width || bottom >= height ||
      ![left, top, right, bottom].every(Number.isInteger))
    throw Error('수정 범위를 다시 지정하세요.');
  let changed = 0;
  for (let i = 0; i < before.data.length; i += 4) {
    const a = before.data, b = after.data;
    if (a[i] === b[i] && a[i + 1] === b[i + 1] && a[i + 2] === b[i + 2] && a[i + 3] === b[i + 3]) continue;
    const x = (i / 4) % width, y = Math.floor(i / (4 * width));
    if (x < left || x > right || y < top || y > bottom)
      throw Error('수정 범위 밖이 달라졌습니다. 선택한 위치나 입력 길이를 확인하세요.');
    changed++;
  }
  if (!changed) throw Error('선택한 위치에 변화가 보이지 않습니다. 원본 주소와 글꼴을 확인하세요.');
  return changed;
}

function verifySource(snapshot: EditSnapshot) {
  const { output, source } = snapshot;
  if (output && (!output.source || !output.engine || output.origin === 'reference' || source.format !== output.source.format ||
      !sameData(output.source.bytes, source.bytes))) throw Error('해당 문서와 연결된 전체 출력이 필요합니다.');
}

// Compare the actual two outputs or two local renders at one date, at the
// same physical scale. A different renderer cannot silently take over.
export async function verifyEdit(before: EditSnapshot, after: EditSnapshot, page: EditPage, box: EditRegion,
  date: number, signal: AbortSignal, progress: (label: string) => void, expected?: string): Promise<CheckedEdit> {
  verifySource(before);
  verifySource(after);
  if (before.source.format !== after.source.format || !!before.output !== !!after.output ||
      before.output?.engine !== after.output?.engine) throw Error('같은 앱에서 만든 편집본 출력이 필요합니다.');
  const original = await open(before, date, signal);
  let edited: OfficeLayout | undefined;
  try {
    edited = await open(after, date, signal);
    if (original.count !== edited.count || page.count !== original.count)
      throw Error('쪽 수가 달라졌습니다. 입력 내용을 줄여 주세요.');
    let changed = 0;
    for (let index = 0; index < original.count; index++) {
      signal.throwIfAborted();
      progress((index + 1) + ' / ' + original.count + '쪽 대조 중…');
      const a = original.pageSize(index), b = edited.pageSize(index);
      if (a.widthPt !== b.widthPt || a.heightPt !== b.heightPt)
        throw Error((index + 1) + '쪽 용지 크기가 달라졌습니다.');
      const grid = comparisonGrid(a, b);
      const left = await raster(original, index, a, grid, signal);
      const right = await raster(edited, index, b, grid, signal);
      if (index === page.index) {
        if (page.image.width !== left.width || page.image.height !== left.height || !sameData(page.image.data, left.data))
          throw Error('원본 표시가 바뀌었습니다. 정밀 편집을 다시 여세요.');
        changed = checkRegion(left, right, box);
      } else if (!sameData(left.data, right.data)) {
        throw Error((index + 1) + '쪽도 달라졌습니다. 선택한 부분만 바꿀 수 있습니다.');
      }
      await new Promise(resolve => setTimeout(resolve, 0));
    }
    signal.throwIfAborted();
    if (!changed) throw Error(stale);
    progress('변경 영역 300 dpi 정밀 검사 중…');
    const size = original.pageSize(page.index);
    const detail = await checkLocalDetail(original, edited, page.index, comparisonGrid(size, size).scale, box, signal, expected);
    signal.throwIfAborted();
    return { changed, page: page.index, pages: original.count, detail };
  } finally {
    original.destroy();
    edited?.destroy();
  }
}
