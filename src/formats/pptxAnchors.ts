import { parsePackageXml, serializeXmlDoc, writePackagePart } from './packageXml';
import JSZip from 'jszip';
import type { AgentPatchOp } from '../agent/engine';
import type { PresentationModel, SlideData, SlideElement } from '../types/document';
import { patchTextNodes, spliceTextNodes, textChange, validOffset, writeText } from './nativeText';

const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const descendants = (root: Document | Element, name: string) =>
  Array.from(root.getElementsByTagNameNS('*', name));
const children = (root: Element, name: string) =>
  Array.from(root.children).filter((child) => child.localName === name);

async function readXml(zip: JSZip, path: string): Promise<Document> {
  const file = zip.file(path);
  if (!file) throw new Error(`원본 PPTX 파트를 찾을 수 없습니다. ${path}`);
  const doc = parsePackageXml(await file.async('string'));
  if (doc.getElementsByTagName('parsererror').length) throw new Error(`PPTX XML 오류 (${path})`);
  return doc;
}

export async function slideRelationships(zip: JSZip, path: string) {
  const slash = path.lastIndexOf('/');
  const rels = `${path.slice(0, slash)}/_rels/${path.slice(slash + 1)}.rels`;
  const targets = new Map<string, string>();
  let notesPath: string | undefined;
  if (zip.file(rels)) {
    for (const rel of descendants(await readXml(zip, rels), 'Relationship')) {
      const id = rel.getAttribute('Id');
      const target = rel.getAttribute('Target');
      if (!id || !target || rel.getAttribute('TargetMode') === 'External') continue;
      const resolved = new URL(target, `https://opendocs.local/${path}`);
      if (resolved.origin !== 'https://opendocs.local' || targets.has(id)) {
        throw new Error('슬라이드 연결 경로가 올바르지 않습니다.');
      }
      const part = decodeURIComponent(resolved.pathname.slice(1));
      targets.set(id, part);
      if (rel.getAttribute('Type')?.endsWith('/notesSlide')) notesPath = part;
    }
  }
  return { targets, notesPath };
}

/** The p:sldIdLst order, not the file name, determines a slide's displayed number. */
export async function slidePathsInOrder(zip: JSZip, presentation?: Document): Promise<string[]> {
  const part = 'ppt/presentation.xml';
  const doc = presentation ?? (zip.file(part) ? await readXml(zip, part) : undefined);
  const list = doc && descendants(doc, 'sldIdLst')[0];
  if (!list) {
    return Object.keys(zip.files).filter((path) => /^ppt\/slides\/slide\d+\.xml$/i.test(path))
      .sort((a, b) => Number(a.match(/\d+/)?.[0]) - Number(b.match(/\d+/)?.[0]));
  }
  const { targets } = await slideRelationships(zip, part);
  const paths = children(list, 'sldId').map((el) => {
    const rid = Array.from(el.attributes).find((attr) => attr.localName === 'id' && attr.namespaceURI)?.value;
    const path = rid && targets.get(rid);
    if (!path || !zip.file(path)) throw new Error('슬라이드 순서와 원본 파일의 연결이 일치하지 않습니다.');
    return path;
  });
  if (new Set(paths).size !== paths.length) throw new Error('중복된 슬라이드 경로입니다.');
  return paths;
}

export function shapeIdOf(owner: Element): string | undefined {
  return descendants(owner, 'cNvPr')[0]?.getAttribute('id') ?? undefined;
}

export function slideNotesBody(doc: Document): Element | undefined {
  const shapes = descendants(doc, 'sp').filter((sp) =>
    descendants(sp, 'ph')[0]?.getAttribute('type') === 'body');
  return shapes.length === 1 ? children(shapes[0], 'txBody')[0] : undefined;
}

export function drawingText(body: Element): string {
  return children(body, 'p').map((p) => Array.from(p.children).map((run) =>
    run.localName === 'br' ? '\n' : children(run, 't').map((t) => t.textContent ?? '').join(''),
  ).join('')).join('\n');
}

/** Match a painted run to its DrawingML owner. A table and text box may share an ID. */
export function pptxTextAddress(id: string | undefined, row?: number, column?: number): string {
  return row === undefined ? `도형 ${id}` : `표 ${id} (${row + 1}행 ${column! + 1}열)`;
}

export async function readSlideLayout(zip: JSZip, path: string) {
  const doc = await readXml(zip, path);
  const texts = new Map<string, string[]>();
  const bodies = new Map<string, Element>();
  const collect = (el: Element, id: string | undefined, row?: number, col?: number) => {
    const key = pptxTextAddress(id, row, col);
    const body = children(el, 'txBody')[0];
    if (body) bodies.set(key, body);
    const list = texts.get(key) ?? [];
    list.push(body ? drawingText(body) : '');
    texts.set(key, list);
  };
  const items = Array.from(doc.getElementsByTagName('*')).filter((el) =>
    ['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp'].includes(el.localName));
  const geometry = items.map((el) => {
    const id = shapeIdOf(el);
    if (el.localName === 'sp') collect(el, id);
    const table = el.localName === 'graphicFrame' && descendants(el, 'tbl')[0];
    const rows = table && children(table, 'tr').map((tr, row) => {
      const cells = children(tr, 'tc').map((tc, col) => {
        collect(tc, id, row, col);
        return ['gridSpan', 'rowSpan', 'vMerge', 'hMerge'].map((attr) => tc.getAttribute(attr));
      });
      return [tr.getAttribute('h'), cells];
    });
    const transform = descendants(el, 'xfrm')[0];
    return [el.localName, id, transform && new XMLSerializer().serializeToString(transform),
      table && descendants(table, 'gridCol').map((col) => col.getAttribute('w')), rows];
  });
  return { doc, geometry, texts, bodies };
}

export interface SlideFitTarget { path: string; key: string; before: string; after: string }

// A single contiguous replacement in a plain DrawingML run can acquire its own
// spacing/size. Keep all unrelated glyphs and formatting on the original runs.
function fitDrawingRun(body: Element, target: SlideFitTarget, scale: number) {
  const change = textChange(target.before, target.after);
  const removed = target.before.slice(change.start, change.end);
  if (drawingText(body) !== target.after || children(body, 'p').length !== 1 ||
      !change.text.trim() || /[\r\n\t]/.test(change.text) ||
      [...change.text].some(c => c.trim() && removed.includes(c))) return false;
  const p = children(body, 'p')[0];
  if (Array.from(p.children).some(c => !['pPr', 'r', 'endParaRPr'].includes(c.localName))) return false;
  let cursor = 0;
  for (const run of children(p, 'r')) {
    const node = children(run, 't')[0];
    const value = node?.textContent ?? '';
    const start = change.start - cursor, end = start + change.text.length;
    cursor += value.length;
    if (start < 0 || end > value.length || value.slice(start, end) !== change.text) continue;
    const props = children(run, 'rPr')[0];
    const size = Number(props?.getAttribute('sz'));
    if (!props || !Number.isFinite(size) || size < 750 || descendants(props, 'hlinkClick').length ||
        descendants(props, 'hlinkMouseOver').length || descendants(props, 'extLst').length) return false;
    const split = (text: string) => {
      const sibling = run.cloneNode(true) as Element;
      writeText(children(sibling, 't')[0], text);
      return sibling;
    };
    if (start) p.insertBefore(split(value.slice(0, start)), run);
    if (end < value.length) p.insertBefore(split(value.slice(end)), run.nextSibling);
    writeText(node, change.text);
    const fitSize = Math.max(750, Math.floor(size * scale / 50) * 50);
    if (scale < 1 && fitSize < size) props.setAttribute('sz', String(fitSize));
    const spacing = Math.max(-100, -Math.round(fitSize * 0.05));
    if (Number(props.getAttribute('spc')) > spacing) props.setAttribute('spc', String(spacing));
    return true;
  }
  return false;
}

export async function fitSlideRuns(bytes: Uint8Array, targets: SlideFitTarget[], scale: number) {
  const zip = await JSZip.loadAsync(bytes);
  for (const path of new Set(targets.map(t => t.path))) {
    const { bodies, doc } = await readSlideLayout(zip, path);
    for (const target of targets.filter(t => t.path === path)) {
      const body = bodies.get(target.key);
      if (!body || !fitDrawingRun(body, target, scale)) return null;
    }
    writePackagePart(zip, path, serializeXmlDoc(doc));
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export function resolveSlideElement(slide: SlideData, op: {
  op: 'set_slide_element' | 'set_slide_table_cell'; shapeId?: string; elementId?: string; elementIndex?: number;
}): SlideElement {
  const table = op.op === 'set_slide_table_cell';
  const candidates = slide.elements.filter((e) =>
    (table ? e.type === 'table' : e.type === 'text' || e.type === 'shape') &&
    (op.shapeId === undefined || e.shapeId === op.shapeId) &&
    (op.elementId === undefined || e.id === op.elementId));
  const index = op.elementIndex ?? (op.shapeId === undefined && op.elementId === undefined ? 0 : undefined);
  const el = index === undefined ? candidates[0] : slide.elements[index];
  if (!el || !candidates.includes(el) || (index === undefined && candidates.length !== 1)) {
    throw new Error('원본 도형 또는 표를 하나로 특정할 수 없습니다.');
  }
  return el;
}

interface SlideTextEdit {
  text: string;
  expectedText?: string;
  range?: { start: number; end: number };
}

export function resolveSlideText(before: string, op: SlideTextEdit): string {
  const { start, end } = op.range ?? { start: 0, end: before.length };
  if (!validOffset(before, start) || !validOffset(before, end) || end < start) {
    throw new Error('도형의 텍스트 범위가 올바르지 않습니다.');
  }
  if (op.expectedText !== undefined && before.slice(start, end) !== op.expectedText) {
    throw new Error('원본 슬라이드 텍스트가 변경되었습니다. 다시 확인해 주세요.');
  }
  return before.slice(0, start) + op.text.replace(/\r\n?/g, '\n') + before.slice(end);
}

/** Record the selection now, before duplicate text and separate edits become ambiguous. */
export function recordSlideText(draft: PresentationModel, slide: SlideData, element: SlideElement,
  op: SlideTextEdit & { row?: number; col?: number }): string {
  const { sourcePath } = slide;
  const { shapeId } = element;
  const { row, col } = op;
  const before = row !== undefined && col !== undefined ? element.tableRows?.[row]?.[col] : element.text ?? '';
  if (before === undefined) throw new Error('표 셀을 찾을 수 없습니다.');
  const after = resolveSlideText(before, op);
  if (before !== after && sourcePath && shapeId) {
    // Edits from the structural editor may precede the next anchored command.
    const source = draft.originalSlides?.find((s) => s.sourcePath === sourcePath)
      ?.elements.find((el) => el.id === element.id && el.shapeId === shapeId);
    if (!source) return after;
    let prior = row !== undefined && col !== undefined ? source.tableRows?.[row]?.[col] : source.text ?? '';
    if (prior === undefined) return after;
    for (const edit of draft.slideTextEdits ?? []) {
      if (edit.sourcePath === sourcePath && edit.shapeId === shapeId && edit.row === row && edit.col === col) {
        prior = resolveSlideText(prior, edit);
      }
    }
    const edits = [...(draft.slideTextEdits ?? [])];
    if (prior !== before) {
      const { start, end, text } = textChange(prior, before);
      edits.push({ sourcePath, shapeId, row, col, range: { start, end }, text, expectedText: prior.slice(start, end) });
    }
    const { start, end, text } = op.range ? { ...op.range, text: op.text } : textChange(before, after);
    edits.push({ sourcePath, shapeId, row, col, range: { start, end }, text, expectedText: before.slice(start, end) });
    draft.slideTextEdits = edits;
  }
  return after;
}

/** Retain a:br and a:fld rather than silently converting them into paragraphs or plain text. */
function editDrawingBody(body: Element, edit: SlideTextEdit): boolean {
  const before = drawingText(body);
  const after = resolveSlideText(before, edit);
  if (after === before) return true;
  const doc = body.ownerDocument;
  const oldPs = children(body, 'p');
  const lines = after.split('\n');
  const groups = oldPs.flatMap((p) => {
    const parts: Element[][] = [[]];
    for (const run of Array.from(p.children)) {
      if (run.localName === 'br') parts.push([]);
      if (run.localName === 'r' || run.localName === 'fld') parts[parts.length - 1].push(...children(run, 't'));
    }
    return parts.map((nodes) => ({ p, nodes }));
  });
  if (groups.length !== lines.length && (descendants(body, 'br').length || descendants(body, 'fld').length)) {
    return false;
  }
  const oldLines = before.split('\n');
  let offset = 0;
  for (let i = 0; i < lines.length; i++) {
    const oldText = oldLines[i] ?? '';
    let p = groups[i]?.p;
    const nodes = groups[i]?.nodes ?? [];
    if (!p) {
      p = doc.createElementNS(DRAWING, 'a:p');
      const prior = oldPs.at(-1);
      const pPr = prior && children(prior, 'pPr')[0];
      if (pPr) p.appendChild(pPr.cloneNode(true));
      body.appendChild(p);
    }
    if (lines[i] !== oldText) {
      if (nodes.some((node) => node.parentElement?.localName === 'fld')) return false;
      if (!nodes.length) {
        if (children(p, 'br').length) return false;
        const run = doc.createElementNS(DRAWING, 'a:r');
        const prior = oldPs.at(-1);
        const rPr = prior && descendants(prior, 'rPr').at(-1);
        if (rPr) run.appendChild(rPr.cloneNode(true));
        const t = doc.createElementNS(DRAWING, 'a:t');
        run.appendChild(t);
        p.insertBefore(run, children(p, 'endParaRPr')[0] ?? null);
        nodes.push(t);
      }
      const range = edit.range;
      const exact = range && range.start >= offset && range.end <= offset + oldText.length &&
        !/[\n\r]/.test(edit.text) && groups.length === lines.length;
      if (exact ? !spliceTextNodes(nodes, range.start - offset, range.end - offset, edit.text)
        : !patchTextNodes(nodes, lines[i])) return false;
    }
    offset += oldText.length + 1;
  }
  if (lines.length < oldPs.length) {
    for (const p of oldPs.slice(lines.length)) p.remove();
  }
  return drawingText(body) === after;
}

function getDrawingOwner(doc: Document, el: SlideElement, row?: number, col?: number) {
  if (!el.shapeId) return;
  const shapes = descendants(doc, el.type === 'table' ? 'graphicFrame' : 'sp').filter((owner) =>
    shapeIdOf(owner) === el.shapeId && (el.type !== 'table' || descendants(owner, 'tbl').length === 1));
  if (shapes.length !== 1) return;
  if (el.type !== 'table') return shapes[0];
  if (row === undefined || col === undefined) return;
  const tr = children(descendants(shapes[0], 'tbl')[0], 'tr')[row];
  const cell = tr && children(tr, 'tc')[col];
  if (!cell || ['hMerge', 'vMerge'].some((attr) => /^(1|true)$/.test(cell.getAttribute(attr) ?? ''))) return;
  return cell;
}

export async function applyPptxEdits(bytes: Uint8Array, slides: SlideData[], ops: AgentPatchOp[]) {
  if (!ops.length) return { bytes, log: [] as string[] };
  const zip = await JSZip.loadAsync(bytes);
  const paths = await slidePathsInOrder(zip);
  const docs = new Map<string, Document>();
  const read = async (path: string) => {
    if (!docs.has(path)) docs.set(path, await readXml(zip, path));
    return docs.get(path)!;
  };
  const changed = new Set<string>();
  const log: string[] = [];
  for (const op of ops) {
    if (op.op !== 'replace_text' && op.op !== 'set_slide_notes' && op.op !== 'set_slide_element' &&
      op.op !== 'set_slide_table_cell') return null;
    if (op.slide !== undefined && !paths[op.slide - 1]) return null;
    const indices = op.slide === undefined ? paths.map((_, i) => i) : [op.slide - 1];
    let hits = 0;
    for (const i of indices) {
      const path = paths[i];
      const slide = slides[i];
      if (!slide || slide.sourcePath !== path) return null;
      const doc = await read(path);
      if (op.op === 'replace_text') {
        if (!op.find) return null;
        const { notesPath } = await slideRelationships(zip, path);
        const notes = notesPath && slideNotesBody(await read(notesPath));
        const bodies = [...descendants(doc, 'sp'), ...descendants(doc, 'tc')]
          .flatMap((el) => children(el, 'txBody'));
        if (notes) bodies.push(notes);
        for (const body of bodies) {
          const text = drawingText(body);
          const positions: number[] = [];
          for (let at = text.indexOf(op.find); at >= 0; at = text.indexOf(op.find, at + op.find.length)) {
            positions.push(at);
            if (op.all === false) break;
          }
          for (const start of positions.reverse()) {
            if (!editDrawingBody(body, { range: { start, end: start + op.find.length }, text: op.replace })) return null;
            changed.add(body === notes ? notesPath! : path);
            hits++;
          }
          if (hits && op.all === false) break;
        }
        if (hits && op.all === false) break;
      } else if (op.op === 'set_slide_notes') {
        const { notesPath } = await slideRelationships(zip, path);
        if (!notesPath) return null;
        const body = slideNotesBody(await read(notesPath));
        if (!body || !editDrawingBody(body, { text: op.notes })) return null;
        changed.add(notesPath);
      } else {
        if (op.text === undefined) return null;
        const el = resolveSlideElement(slide, op);
        const owner = op.op === 'set_slide_table_cell' ? getDrawingOwner(doc, el, op.row, op.col) : getDrawingOwner(doc, el);
        if (!owner) return null;
        let body = children(owner, 'txBody')[0];
        if (!body) {
          body = doc.createElementNS(owner.namespaceURI, owner.prefix ? `${owner.prefix}:txBody` : 'txBody');
          body.appendChild(doc.createElementNS(DRAWING, 'a:bodyPr'));
          body.appendChild(doc.createElementNS(DRAWING, 'a:lstStyle'));
          owner.insertBefore(body, children(owner, 'extLst')[0] ?? children(owner, 'tcPr')[0] ?? null);
        }
        if (!editDrawingBody(body, {
          text: op.text, expectedText: op.expectedText,
          range: op.range,
        })) return null;
        changed.add(path);
      }
    }
    log.push(`in-place pptx ${op.op} ${op.op === 'replace_text' ? `${hits} hit(s)` : `slide:${op.slide}`}`);
  }
  if (!changed.size) return { bytes, log };
  for (const path of changed) writePackagePart(zip, path, serializeXmlDoc(docs.get(path)!));
  return { bytes: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), log };
}
