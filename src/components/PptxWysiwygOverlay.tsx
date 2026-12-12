import { useEffect, useRef, useState } from 'react';
import JSZip from 'jszip';
import { ChevronLeft, ChevronRight } from 'lucide-react';
import type { PresentationModel } from '../types/document';
import { parsePptx } from '../formats/pptx';
import { loadOfficeLayout } from '../platform/officeLayout';
import { useElementSize } from '../hooks/useElementSize';

const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const descendants = (root: Element | Document, name: string) =>
  Array.from(root.getElementsByTagName('*')).filter((el) => el.localName === name);
const child = (root: Element | undefined, name: string) =>
  root && Array.from(root.children).find((el) => el.localName === name);
const number = (el: Element | undefined, name: string, fallback = 0) =>
  Number(el?.getAttribute(name) ?? fallback);

export interface PptxEditTarget {
  key: string;
  slidePath: string;
  elementId: string;
  shapeIndex?: number;
  tableIndex?: number;
  row?: number;
  col?: number;
  x: number; y: number; w: number; h: number;
  rotation: number;
  text: string;
  modelText: string;
  fontSize: number;
  fontFamily?: string;
  color?: string;
  bold: boolean;
  italic: boolean;
  align: 'left' | 'center' | 'right';
  padding: [number, number, number, number];
}

function bodyText(body: Element): string {
  return descendants(body, 'p').map((p) => Array.from(p.children).map((run) =>
    run.localName === 'br' ? '\n' : descendants(run, 't').map((t) => t.textContent ?? '').join(''),
  ).join('')).join('\n');
}

async function ancestors(zip: JSZip, path: string): Promise<Document[]> {
  const result: Document[] = [];
  for (let depth = 0; depth < 2; depth++) {
    const slash = path.lastIndexOf('/');
    const rel = zip.file(`${path.slice(0, slash)}/_rels/${path.slice(slash + 1)}.rels`);
    if (!rel) break;
    const doc = new DOMParser().parseFromString(await rel.async('string'), 'application/xml');
    const link = descendants(doc, 'Relationship').find((el) => /\/(slideLayout|slideMaster)$/.test(el.getAttribute('Type') ?? ''));
    const target = link?.getAttribute('Target');
    if (!target) break;
    const parts: string[] = [];
    for (const part of (target.startsWith('/') ? target.slice(1) : `${path.slice(0, slash)}/${target}`).split('/')) {
      if (part === '..') parts.pop(); else if (part !== '.') parts.push(part);
    }
    path = parts.join('/');
    const file = zip.file(path);
    if (!file) break;
    result.push(new DOMParser().parseFromString(await file.async('string'), 'application/xml'));
  }
  return result;
}

// Work in original EMUs, including group transforms, rather than the simplified
// model's clamped bounds. The XML ordinal is the stable edit address.
function bounds(shape: Element, width: number, height: number) {
  const transform = descendants(shape, 'xfrm')[0];
  let x = number(child(transform, 'off'), 'x');
  let y = number(child(transform, 'off'), 'y');
  let w = number(child(transform, 'ext'), 'cx');
  let h = number(child(transform, 'ext'), 'cy');
  let rotation = number(transform, 'rot') / 60000;
  for (let parent = shape.parentElement; parent; parent = parent.parentElement) {
    if (parent.localName !== 'grpSp') continue;
    const group = child(child(parent, 'grpSpPr'), 'xfrm');
    const sx = number(child(group, 'ext'), 'cx', 1) / (number(child(group, 'chExt'), 'cx', 1) || 1);
    const sy = number(child(group, 'ext'), 'cy', 1) / (number(child(group, 'chExt'), 'cy', 1) || 1);
    x = number(child(group, 'off'), 'x') + (x - number(child(group, 'chOff'), 'x')) * sx;
    y = number(child(group, 'off'), 'y') + (y - number(child(group, 'chOff'), 'y')) * sy;
    w *= sx; h *= sy;
    rotation += number(group, 'rot') / 60000;
  }
  return { x: x / width * 100, y: y / height * 100, w: w / width * 100, h: h / height * 100, rotation };
}

export async function mapPptxEditTargets(bytes: Uint8Array, model: PresentationModel): Promise<PptxEditTarget[][]> {
  const zip = await JSZip.loadAsync(bytes);
  const presentation = new DOMParser().parseFromString(await zip.file('ppt/presentation.xml')!.async('string'), 'application/xml');
  const size = descendants(presentation, 'sldSz')[0];
  const width = number(size, 'cx', 9144000);
  const height = number(size, 'cy', 5143500);
  const paths = Object.keys(zip.files).filter((path) => /^ppt\/slides\/slide\d+\.xml$/.test(path))
    .sort((a, b) => Number(a.match(/slide(\d+)/)![1]) - Number(b.match(/slide(\d+)/)![1]));
  // Parse with the same engine as the editor to account for skipped empty shapes.
  const baseline = await parsePptx(bytes);
  return Promise.all(paths.map(async (slidePath, slideIndex) => {
    const doc = new DOMParser().parseFromString(await zip.file(slidePath)!.async('string'), 'application/xml');
    const inherited = await ancestors(zip, slidePath);
    const modelShapes = baseline.slides[slideIndex].elements.filter((el) => el.type === 'text' || el.type === 'shape');
    const modelTables = baseline.slides[slideIndex].elements.filter((el) => el.type === 'table');
    const targets: PptxEditTarget[] = [];
    const make = (shape: Element, body: Element, elementId: string, key: string): PptxEditTarget => {
      const placeholder = descendants(shape, 'ph')[0];
      const inheritedShapes = placeholder ? inherited.flatMap((ancestor) => descendants(ancestor, 'sp').filter((sp) => {
        const ph = descendants(sp, 'ph')[0];
        if (!ph) return false;
        return placeholder.hasAttribute('idx') ? ph.getAttribute('idx') === placeholder.getAttribute('idx')
          : (ph.getAttribute('type') ?? 'obj') === (placeholder.getAttribute('type') ?? 'obj');
      })) : [];
      const geometry = descendants(shape, 'xfrm').length ? shape
        : inheritedShapes.find((sp) => descendants(sp, 'xfrm').length) ?? shape;
      const properties = descendants(body, 'rPr')[0] ?? descendants(body, 'defRPr')[0]
        ?? inheritedShapes.flatMap((sp) => descendants(sp, 'defRPr'))[0];
      const bodyPr = child(body, 'bodyPr');
      const align = descendants(body, 'pPr')[0]?.getAttribute('algn');
      const modelEl = model.slides[slideIndex]?.elements.find((el) => el.id === elementId);
      return {
        key, slidePath, elementId, ...bounds(geometry, width, height), text: bodyText(body), modelText: modelEl?.text ?? '',
        fontSize: number(properties, 'sz', (modelEl?.fontSize ?? 18) * 100) / 100,
        fontFamily: descendants(body, 'latin')[0]?.getAttribute('typeface') ?? undefined,
        color: descendants(properties ?? body, 'srgbClr')[0]?.getAttribute('val')
          ? `#${descendants(properties ?? body, 'srgbClr')[0].getAttribute('val')}` : modelEl?.color,
        bold: properties?.getAttribute('b') === '1', italic: properties?.getAttribute('i') === '1',
        align: align === 'ctr' ? 'center' : align === 'r' ? 'right' : 'left',
        padding: [number(bodyPr, 'tIns', 45720), number(bodyPr, 'rIns', 91440),
          number(bodyPr, 'bIns', 45720), number(bodyPr, 'lIns', 91440)].map((v) => v / 12700) as PptxEditTarget['padding'],
      };
    };
    let modelShapeIndex = 0;
    descendants(doc, 'sp').forEach((shape, shapeIndex) => {
      const body = child(shape, 'txBody');
      const spPr = child(shape, 'spPr');
      const fill = child(spPr, 'solidFill');
      const border = child(child(spPr, 'ln'), 'solidFill');
      // Mirrors parsePptx's omission of shapes with no text, solid fill or border.
      if (!bodyText(body ?? shape).trim() && !descendants(fill ?? document.createElement('i'), 'srgbClr').length &&
        !descendants(border ?? document.createElement('i'), 'srgbClr').length) return;
      const modelEl = modelShapes[modelShapeIndex++];
      if (!modelEl) return;
      const target = make(shape, body ?? doc.createElementNS(DRAWING, 'a:txBody'), modelEl.id, `${slideIndex}:shape:${shapeIndex}`);
      target.shapeIndex = shapeIndex;
      if (target.w > 0 && target.h > 0) targets.push(target);
    });
    descendants(doc, 'tbl').forEach((table, tableIndex) => {
      let frame = table.parentElement;
      while (frame && frame.localName !== 'graphicFrame') frame = frame.parentElement;
      const modelEl = modelTables[tableIndex];
      if (!frame || !modelEl) return;
      const rect = bounds(frame, width, height);
      const columns = descendants(table, 'gridCol').map((col) => number(col, 'w'));
      const rows = Array.from(table.children).filter((el) => el.localName === 'tr');
      const totalW = columns.reduce((a, b) => a + b, 0) || 1;
      const totalH = rows.reduce((sum, row) => sum + number(row, 'h'), 0) || 1;
      let top = 0;
      rows.forEach((row, rowIndex) => {
        let left = 0;
        Array.from(row.children).filter((el) => el.localName === 'tc').forEach((cell, col) => {
          const cellW = columns.slice(col, col + number(cell, 'gridSpan', 1)).reduce((a, b) => a + b, 0);
          const cellH = rows.slice(rowIndex, rowIndex + number(cell, 'rowSpan', 1)).reduce((sum, r) => sum + number(r, 'h'), 0);
          const body = child(cell, 'txBody');
          if (body && cell.getAttribute('hMerge') !== '1' && cell.getAttribute('vMerge') !== '1') {
            targets.push({ ...make(frame, body, modelEl.id, `${slideIndex}:table:${tableIndex}:${rowIndex}:${col}`),
              tableIndex, row: rowIndex, col, modelText: modelEl.tableRows?.[rowIndex]?.[col] ?? '', x: rect.x + left / totalW * rect.w,
              y: rect.y + top / totalH * rect.h, w: cellW / totalW * rect.w, h: cellH / totalH * rect.h });
          }
          left += columns[col] ?? 0;
        });
        top += number(row, 'h');
      });
    });
    return targets;
  }));
}

/** Patch only addressed text bodies; all other ZIP parts remain byte-identical. */
export async function patchPptxTargetText(bytes: Uint8Array, edits: { target: PptxEditTarget; text: string }[]): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const documents = new Map<string, Document>();
  for (const { target, text } of edits) {
    let doc = documents.get(target.slidePath);
    if (!doc) {
      const file = zip.file(target.slidePath);
      if (!file) throw new Error('원본 슬라이드를 찾을 수 없습니다.');
      doc = new DOMParser().parseFromString(await file.async('string'), 'application/xml');
      documents.set(target.slidePath, doc);
    }
    const owner = target.shapeIndex !== undefined ? descendants(doc, 'sp')[target.shapeIndex]
      : descendants(descendants(doc, 'tbl')[target.tableIndex!], 'tr')[target.row!]?.children[target.col!];
    if (!owner) throw new Error('원본 텍스트 영역을 찾을 수 없습니다.');
    let body = child(owner, 'txBody');
    if (!body) {
      body = doc.createElementNS(owner.namespaceURI, `${owner.prefix ?? 'p'}:txBody`);
      body.appendChild(doc.createElementNS(DRAWING, 'a:bodyPr'));
      body.appendChild(doc.createElementNS(DRAWING, 'a:lstStyle'));
      owner.appendChild(body);
    }
    const paragraphs = Array.from(body.children).filter((el) => el.localName === 'p');
    const lines = text.replace(/\r\n?/g, '\n').split('\n');
    lines.forEach((line, index) => {
      let p = paragraphs[index];
      if (!p) {
        p = (paragraphs[paragraphs.length - 1]?.cloneNode(true) as Element | undefined) ?? doc.createElementNS(DRAWING, 'a:p');
        body.appendChild(p);
      }
      // Retain run formatting where possible. New characters inherit the last run.
      const runs = Array.from(p.children).filter((el) => el.localName === 'r' || el.localName === 'fld');
      let offset = 0;
      runs.forEach((run, runIndex) => {
        const t = descendants(run, 't')[0];
        if (!t) return;
        const length = t.textContent?.length ?? 0;
        t.textContent = runIndex === runs.length - 1 ? line.slice(offset) : line.slice(offset, offset + length);
        t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        offset += length;
      });
      for (const br of Array.from(p.children).filter((el) => el.localName === 'br')) br.remove();
      if (!runs.length) {
        const run = doc.createElementNS(DRAWING, 'a:r');
        const t = doc.createElementNS(DRAWING, 'a:t');
        t.textContent = line; run.appendChild(t); p.appendChild(run);
      }
    });
    paragraphs.slice(lines.length).forEach((p) => p.remove());
  }
  for (const [path, doc] of documents) zip.file(path, new XMLSerializer().serializeToString(doc));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export function updatePptxTargetModel(model: PresentationModel, target: PptxEditTarget, text: string): PresentationModel {
  return { ...model, slides: model.slides.map((slide) => ({ ...slide, elements: slide.elements.map((el) => {
    if (el.id !== target.elementId) return el;
    if (target.row === undefined || target.col === undefined) return { ...el, text };
    return { ...el, tableRows: el.tableRows?.map((row, r) => row.map((cell, c) =>
      r === target.row && c === target.col ? text : cell)) };
  }) })) };
}

export function PptxWysiwygOverlay({ model, dirty = false, onChange, onSelectSlide, onSwitchToEdit }: {
  model: PresentationModel; dirty?: boolean; onChange: (model: PresentationModel) => void;
  onSelectSlide?: (index: number) => void; onSwitchToEdit: () => void;
}) {
  const stage = useRef<HTMLDivElement>(null);
  const canvas = useRef<HTMLCanvasElement>(null);
  const size = useElementSize(stage);
  const [targets, setTargets] = useState<PptxEditTarget[][]>([]);
  const [selected, setSelected] = useState<string | null>(null);
  const [editing, setEditing] = useState(false);
  const [error, setError] = useState('');
  const [ready, setReady] = useState(false);
  const hasPaintedRef = useRef(false);
  const composingRef = useRef(false);
  const [pageSize, setPageSize] = useState({ widthPt: 720, heightPt: 405 });
  const current = useRef(model);
  current.current = model;
  const lastHandledSlidesRef = useRef(model.slides);
  const change = useRef(onChange);
  change.current = onChange;
  const dirtyRef = useRef(dirty);
  dirtyRef.current = dirty;
  const generation = useRef(0);
  const pending = useRef(new Map<string, { target: PptxEditTarget; text: string }>());
  const source = useRef(model.originalBytes!);
  const [index, setIndex] = useState(() => Math.min(model.activeSlideIndex, Math.max(0, model.slides.length - 1)));
  const changeSlide = (nextIdx: number) => {
    setIndex(nextIdx);
    onSelectSlide?.(nextIdx);
  };
  useEffect(() => {
    const clamped = Math.min(model.activeSlideIndex, Math.max(0, model.slides.length - 1));
    setIndex((prev) => (prev === clamped ? prev : clamped));
  }, [model.activeSlideIndex, model.slides.length]);
  const ratio = pageSize.widthPt / pageSize.heightPt;
  const width = Math.max(0, Math.floor(Math.min(size.width, size.height * ratio, 1440)));
  const target = targets[index]?.find((item) => item.key === selected);
  const renderTarget = editing ? target : undefined;
  const element = model.slides[index]?.elements.find((el) => el.id === target?.elementId);
  const text = target?.row !== undefined && target.col !== undefined
    ? element?.tableRows?.[target.row]?.[target.col] ?? target.text : element?.text ?? target?.text ?? '';

  useEffect(() => {
    let cancelled = false;
    void mapPptxEditTargets(source.current, current.current).then(async (mapped) => {
      if (cancelled) return;
      lastHandledSlidesRef.current = current.current.slides;
      setTargets(mapped);
      if (!dirtyRef.current) return;
      // Carry text changes made in the simplified editor into the original view.
      for (const item of mapped.flat()) {
        const el = current.current.slides.flatMap((slide) => slide.elements).find((el) => el.id === item.elementId);
        const value = item.row !== undefined && item.col !== undefined
          ? el?.tableRows?.[item.row]?.[item.col] : el?.text;
        if (value !== undefined && value !== item.modelText) pending.current.set(item.key, { target: item, text: value });
      }
      if (!pending.current.size) return;
      const revision = ++generation.current;
      const bytes = await patchPptxTargetText(source.current, [...pending.current.values()]);
      if (cancelled || generation.current !== revision) return;
      const next = { ...current.current, originalBytes: bytes, inPlaceLayoutPatched: true };
      current.current = next; change.current(next);
    }).catch(() => { if (!cancelled) setError('원본 편집 영역을 읽지 못했습니다.'); });
    return () => { cancelled = true; generation.current++; };
  }, []);

  // Re-sync originalBytes & canvas whenever external history undo/redo changes model.slides.
  useEffect(() => {
    if (!targets.length || model.slides === lastHandledSlidesRef.current) return;
    lastHandledSlidesRef.current = model.slides;
    const nextPending = new Map<string, { target: PptxEditTarget; text: string }>();
    for (const item of targets.flat()) {
      const el = model.slides.flatMap((slide) => slide.elements).find((el) => el.id === item.elementId);
      const value = item.row !== undefined && item.col !== undefined
        ? el?.tableRows?.[item.row]?.[item.col] : el?.text;
      if (value !== undefined && value !== item.modelText) nextPending.set(item.key, { target: item, text: value });
    }
    pending.current = nextPending;
    const revision = ++generation.current;
    if (!nextPending.size) {
      const synced = { ...current.current, originalBytes: source.current, inPlaceLayoutPatched: true };
      current.current = synced; change.current(synced);
      return;
    }
    void patchPptxTargetText(source.current, [...nextPending.values()]).then((bytes) => {
      if (generation.current !== revision) return;
      const synced = { ...current.current, originalBytes: bytes, inPlaceLayoutPatched: true };
      current.current = synced; change.current(synced);
    }).catch(() => { if (generation.current === revision) setError('원본 반영에 실패했습니다. 입력 내용은 편집 모델에 남아 있습니다.'); });
  }, [model.slides, targets]);

  useEffect(() => { setSelected(null); setEditing(false); setReady(false); hasPaintedRef.current = false; }, [index]);

  useEffect(() => {
    let cancelled = false;
    let opened: Awaited<ReturnType<typeof loadOfficeLayout>> | undefined;
    const timer = window.setTimeout(() => {
      void (async () => {
        try {
          // The textarea paints the active text. Suppress that one body on the
          // backing canvas so overflowing original text cannot show through.
          const bytes = renderTarget ? await patchPptxTargetText(model.originalBytes!, [{ target: renderTarget, text: '' }])
            : model.originalBytes!;
          opened = await loadOfficeLayout('pptx', bytes);
          if (cancelled) return;
          setPageSize(opened.pageSize(index));
          if (width < 1) return;
          const rendered = document.createElement('canvas');
          await opened.render(rendered, index, width, Math.min(window.devicePixelRatio || 1, 2));
          if (cancelled || !canvas.current) return;
          const context = canvas.current.getContext('2d');
          if (!context) throw new Error('Canvas unavailable');
          canvas.current.width = rendered.width; canvas.current.height = rendered.height;
          context.drawImage(rendered, 0, 0);
          hasPaintedRef.current = true;
          setReady(true); setError('');
        } catch { if (!cancelled) setError('원본 슬라이드를 표시하지 못했습니다.'); }
        finally { opened?.destroy(); opened = undefined; }
      })();
    }, 100);
    return () => { cancelled = true; window.clearTimeout(timer); };
  }, [model.originalBytes, index, width, renderTarget?.key]);

  const edit = (item: PptxEditTarget, value: string) => {
    const next = { ...updatePptxTargetModel(current.current, item, value), inPlaceLayoutPatched: false };
    lastHandledSlidesRef.current = next.slides;
    current.current = next; change.current(next);
    pending.current.set(item.key, { target: item, text: value });
    const revision = ++generation.current;
    void patchPptxTargetText(source.current, [...pending.current.values()]).then((bytes) => {
      if (generation.current !== revision) return;
      lastHandledSlidesRef.current = current.current.slides;
      const synced = { ...current.current, originalBytes: bytes, inPlaceLayoutPatched: true };
      current.current = synced; change.current(synced);
    }).catch(() => { if (generation.current === revision) setError('원본 반영에 실패했습니다. 입력 내용은 편집 모델에 남아 있습니다.'); });
  };

  return <div className="flex flex-col flex-1 min-h-0 bg-[var(--canvas)]" data-testid="pptx-layout-view">
    <div className="flex items-center justify-between px-3 py-1.5 border-b border-[var(--border)] text-xs text-[var(--text-secondary)]">
      <span role="status">{error || (ready ? '텍스트를 눌러 선택하고 한 번 더 누르면 원본 위에서 편집합니다.' : '원본 슬라이드를 불러오는 중…')}</span>
      <div role="group" aria-label="원본 슬라이드 이동" className="flex items-center gap-1">
        <button type="button" className="toolbar-icon-btn" aria-label="이전 슬라이드" disabled={index === 0}
          onClick={() => changeSlide(Math.max(0, index - 1))}><ChevronLeft className="w-4 h-4" /></button>
        <span className="tabular-nums">{index + 1} / {model.slides.length}</span>
        <button type="button" className="toolbar-icon-btn" aria-label="다음 슬라이드" disabled={index + 1 >= model.slides.length}
          onClick={() => changeSlide(Math.min(model.slides.length - 1, index + 1))}><ChevronRight className="w-4 h-4" /></button>
        {error && <button type="button" className="toolbar-seg" onClick={onSwitchToEdit}>슬라이드 편집으로 이동</button>}
      </div>
    </div>
    <div className="flex-1 min-h-0 p-4 sm:p-8">
      <div ref={stage} className="h-full w-full grid place-items-center" aria-busy={!ready}>
        <div className="relative bg-white shadow-md" style={{ width, height: width / ratio }}
          onClick={(event) => { if (event.target === event.currentTarget || event.target === canvas.current) { setSelected(null); setEditing(false); } }}>
          <canvas ref={canvas} role="img" aria-label={`원본 슬라이드 ${index + 1}`} data-testid="pptx-layout-canvas"
            style={{ width: '100%', height: '100%', visibility: (ready || hasPaintedRef.current) ? 'visible' : 'hidden' }} />
          {(ready || hasPaintedRef.current) && targets[index]?.map((item) => <button key={item.key} type="button" data-testid="pptx-layout-target"
            aria-label={`${item.row === undefined ? '텍스트' : `표 ${item.row + 1}행 ${item.col! + 1}열`}: ${item.text || '빈 영역'}`}
            aria-pressed={selected === item.key} className="absolute bg-transparent focus-visible:outline-2 focus-visible:outline-[var(--accent)]"
            style={{ left: `${item.x}%`, top: `${item.y}%`, width: `${item.w}%`, height: `${item.h}%`,
              transform: `rotate(${item.rotation}deg)`, outline: selected === item.key ? '2px solid var(--accent, #2563eb)' : undefined,
              cursor: 'text' }}
            onClick={() => {
              if (selected === item.key) setEditing(true);
              else { setSelected(item.key); setEditing(false); }
            }}
            onDoubleClick={() => { setSelected(item.key); setEditing(true); }}
            onKeyDown={(event) => { if (event.key === 'Enter' || event.key === 'F2') { event.preventDefault(); setSelected(item.key); setEditing(true); } }} />)}
          {(ready || hasPaintedRef.current) && editing && target && <textarea key={target.key} autoFocus aria-label="원본 텍스트 편집" data-testid="pptx-layout-text-editor"
            value={text} wrap="soft" spellCheck={false}
            onCompositionStart={() => { composingRef.current = true; }}
            onCompositionEnd={(event) => { composingRef.current = false; edit(target, event.currentTarget.value); }}
            onChange={(event) => {
              if (composingRef.current) {
                const next = { ...updatePptxTargetModel(current.current, target, event.target.value), inPlaceLayoutPatched: false };
                lastHandledSlidesRef.current = next.slides;
                current.current = next; change.current(next);
                return;
              }
              edit(target, event.target.value);
            }}
            onBlur={() => setEditing(false)} onKeyDown={(event) => {
              if (composingRef.current || event.nativeEvent.isComposing || event.keyCode === 229) return;
              event.stopPropagation();
              if (event.key === 'Escape' || (event.key === 'Enter' && (event.metaKey || event.ctrlKey))) {
                event.preventDefault(); setEditing(false);
              }
            }}
            style={{ position: 'absolute', left: `${target.x}%`, top: `${target.y}%`, width: `${target.w}%`, height: `${target.h}%`,
              transform: `rotate(${target.rotation}deg)`, boxSizing: 'border-box', resize: 'none', margin: 0, border: 0,
              outline: '2px solid var(--accent, #2563eb)', background: element?.fill ?? model.slides[index].background,
              color: target.color ?? '#18181b', fontSize: target.fontSize * width / pageSize.widthPt,
              fontFamily: target.fontFamily ?? 'Arial, sans-serif', fontWeight: target.bold ? 'bold' : 'normal',
              fontStyle: target.italic ? 'italic' : 'normal', textAlign: target.align, lineHeight: 1.2,
              whiteSpace: 'pre-wrap', overflowWrap: 'break-word', padding: target.padding.map((v) => `${v * width / pageSize.widthPt}px`).join(' ') }} />}
        </div>
      </div>
    </div>
  </div>;
}
