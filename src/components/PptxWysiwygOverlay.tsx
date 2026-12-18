import { t } from '../i18n';
import { useDocumentFonts } from '../hooks/useDocumentFonts';
import { useEffect, useRef, useState } from 'react';
import JSZip from 'jszip';
import { ChevronLeft, ChevronRight } from 'lucide-react';
import type { PresentationModel } from '../types/document';
import { parsePptx, patchPresentationModel } from '../formats/pptx';
import { drawingText, recordSlideText, shapeIdOf, slidePathsInOrder } from '../formats/pptxAnchors';
import { loadOfficeLayout } from '../platform/officeLayout';
import { listenJump } from '../platform/documentJump';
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
  shapeId: string;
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
// model's clamped bounds. Match the original shape with the scoped cNvPr ID.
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
  const paths = await slidePathsInOrder(zip, presentation);
  const baseline = model.originalSlides ?? (await parsePptx(bytes)).slides;
  return Promise.all(paths.map(async (slidePath, slideIndex) => {
    const doc = new DOMParser().parseFromString(await zip.file(slidePath)!.async('string'), 'application/xml');
    const inherited = await ancestors(zip, slidePath);
    const slide = baseline[slideIndex];
    if (slide?.sourcePath !== slidePath) throw new Error(t('슬라이드 주소가 변경되었습니다.', 'Slide address changed.'));
    const findShape = (owner: Element, table: boolean) => {
      const shapeId = shapeIdOf(owner);
      const matches = slide.elements.filter((el) => el.shapeId === shapeId &&
        (table ? el.type === 'table' : el.type === 'text' || el.type === 'shape'));
      return shapeId && matches.length === 1 ? matches[0] : undefined;
    };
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
      const modelEl = slide.elements.find((el) => el.id === elementId);
      return {
        key, slidePath, elementId, shapeId: shapeIdOf(shape)!, ...bounds(geometry, width, height), text: drawingText(body), modelText: modelEl?.text ?? '',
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
    descendants(doc, 'sp').forEach((shape, shapeIndex) => {
      const body = child(shape, 'txBody');
      const modelEl = findShape(shape, false);
      if (!modelEl) return;
      const target = make(shape, body ?? doc.createElementNS(DRAWING, 'a:txBody'), modelEl.id, `${slidePath}:shape:${modelEl.shapeId}`);
      target.shapeIndex = shapeIndex;
      if (target.w > 0 && target.h > 0) targets.push(target);
    });
    descendants(doc, 'tbl').forEach((table, tableIndex) => {
      let frame = table.parentElement;
      while (frame && frame.localName !== 'graphicFrame') frame = frame.parentElement;
      const modelEl = frame && findShape(frame, true);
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
          if (body && !['hMerge', 'vMerge'].some((attr) => /^(1|true)$/.test(cell.getAttribute(attr) ?? ''))) {
            targets.push({ ...make(frame, body, modelEl.id, `${slidePath}:table:${modelEl.shapeId}:${rowIndex}:${col}`),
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
  let next = await parsePptx(bytes);
  for (const { target, text } of edits) next = updatePptxTargetModel(next, target, text);
  const patched = await patchPresentationModel(next);
  if (!patched) throw new Error(t('원본 텍스트 영역을 편집할 수 없습니다.', 'Cannot edit the original text area.'));
  return patched;
}

export function updatePptxTargetModel(model: PresentationModel, target: PptxEditTarget, text: string): PresentationModel {
  const slide = model.slides.find((s) => s.sourcePath === target.slidePath);
  const element = slide?.elements.find((el) => el.id === target.elementId && el.shapeId === target.shapeId);
  if (!slide || !element) throw new Error(t('원본 도형 주소가 일치하지 않습니다.', 'Original shape address mismatch.'));
  const { row, col } = target;
  const updated = { ...element };
  const draft = { ...model, inPlaceLayoutPatched: false };
  if (row === undefined || col === undefined) {
    if (element.type !== 'text' && element.type !== 'shape') throw new Error(t('도형을 찾을 수 없습니다.', 'Shape not found.'));
    if (element.text === text) return model;
    updated.text = recordSlideText(draft, slide, element, { text });
  } else {
    if (element.tableRows?.[row]?.[col] === undefined) throw new Error(t('표 셀을 찾을 수 없습니다.', 'Table cell not found.'));
    if (element.tableRows[row][col] === text) return model;
    const next = recordSlideText(draft, slide, element, { text, row, col });
    updated.tableRows = element.tableRows.map((cells, r) => r === row
      ? cells.map((value, c) => c === col ? next : value) : cells);
  }
  const nextSlide = { ...slide, elements: slide.elements.map((el) => el === element ? updated : el) };
  return { ...draft, slides: model.slides.map((s) => s === slide ? nextSlide : s) };
}

export function PptxWysiwygOverlay({ model, dirty = false, onChange, onSelectSlide, onSwitchToEdit }: {
  model: PresentationModel; dirty?: boolean; onChange: (model: PresentationModel) => void;
  onSelectSlide?: (index: number) => void; onSwitchToEdit: () => void;
}) {
  const fonts = useDocumentFonts();
  const stage = useRef<HTMLDivElement>(null);
  const canvas = useRef<HTMLCanvasElement>(null);
  const size = useElementSize(stage);
  const [targets, setTargets] = useState<PptxEditTarget[][]>([]);
  const [selected, setSelected] = useState<string | null>(null);
  const [editing, setEditing] = useState(false);
  const [error, setError] = useState('');
  const [targetError, setTargetError] = useState('');
  const [ready, setReady] = useState(false);
  const [painting, setPainting] = useState(true);
  const hasPaintedRef = useRef(false);
  const composingRef = useRef(false);
  const [pageSize, setPageSize] = useState({ widthPt: 720, heightPt: 405 });
  const current = useRef(model);
  current.current = model;
  const [unavailable, setUnavailable] = useState(false);
  const [index, setIndex] = useState(() => Math.min(model.activeSlideIndex, Math.max(0, model.slides.length - 1)));
  const changeSlide = (nextIdx: number) => {
    setIndex(nextIdx);
    onSelectSlide?.(nextIdx);
  };
  useEffect(() => {
    const clamped = Math.min(model.activeSlideIndex, Math.max(0, model.slides.length - 1));
    setIndex((prev) => (prev === clamped ? prev : clamped));
  }, [model.activeSlideIndex, model.slides.length]);

  useEffect(() => listenJump(({ slide: targetSlide, query }) => {
    if (targetSlide && targetSlide >= 1 && targetSlide <= model.slides.length) {
      changeSlide(targetSlide - 1);
    }
    if (query?.trim()) {
      const q = query.trim().toLowerCase();
      const sIdx = targetSlide ? targetSlide - 1 : index;
      const hit = targets[sIdx]?.find((item) => item.text.toLowerCase().includes(q));
      if (hit) setSelected(hit.key);
    }
  }), [model.slides.length, index, targets]);
  const ratio = pageSize.widthPt / pageSize.heightPt;
  const width = Math.max(0, Math.floor(Math.min(size.width, size.height * ratio, 1440)));
  const target = targets[index]?.find((item) => item.key === selected);
  const renderTarget = editing ? target : undefined;
  const element = model.slides[index]?.elements.find((el) => el.id === target?.elementId);
  const text = target?.row !== undefined && target.col !== undefined
    ? element?.tableRows?.[target.row]?.[target.col] ?? target.text : element?.text ?? target?.text ?? '';

  useEffect(() => {
    let cancelled = false;
    void mapPptxEditTargets(model.originalBytes!, current.current).then((mapped) => {
      if (!cancelled) { setTargets(mapped); setTargetError(''); }
    }).catch(() => {
      if (!cancelled) { setTargets([]); setTargetError(t('원본 편집 영역을 읽지 못했습니다.', 'Cannot read the original editing area.')); }
    });
    return () => { cancelled = true; };
  }, [model.originalBytes]);

  useEffect(() => { setSelected(null); setEditing(false); setReady(false); hasPaintedRef.current = false; }, [index]);

  useEffect(() => {
    let cancelled = false;
    setPainting(true);
    let opened: Awaited<ReturnType<typeof loadOfficeLayout>> | undefined;
    const timer = window.setTimeout(() => {
      void (async () => {
        try {
          // The textarea paints the active text. Suppress that one body on the
          // backing canvas so overflowing original text cannot show through.
          const preview = renderTarget ? updatePptxTargetModel(model, renderTarget, '') : model;
          const patched = dirty || renderTarget ? await patchPresentationModel(preview) : model.originalBytes;
          if (cancelled) return;
          setUnavailable(!patched);
          const bytes = patched ?? model.originalBytes!;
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
        } catch { if (!cancelled) setError(t('원본 슬라이드를 표시하지 못했습니다.', 'Cannot display the original slide.')); }
        finally { opened?.destroy(); opened = undefined; if (!cancelled) setPainting(false); }
      })();
    }, 100);
    return () => { cancelled = true; window.clearTimeout(timer); };
  }, [model, dirty, index, width, renderTarget, fonts]);

  const edit = (item: PptxEditTarget, value: string) => {
    const next = updatePptxTargetModel(current.current, item, value);
    if (next === current.current) return;
    current.current = next;
    onChange(next);
  };

  return <div className="flex flex-col flex-1 min-h-0 bg-[var(--canvas)]" data-testid="pptx-layout-view">
    <div className="flex items-center justify-between px-3 py-1.5 border-b border-[var(--border)] text-xs text-[var(--text-secondary)]">
      <span role="status">{error || targetError || (ready ? t('텍스트를 눌러 선택하고 한 번 더 누르면 원본 위에서 편집합니다.', 'Tap text to select it, then tap again to edit in place.') : t('원본 슬라이드를 불러오는 중…', 'Loading original slide…'))}</span>
      <div role="group" aria-label={t('원본 슬라이드 이동', 'Original slide navigation')} className="flex items-center gap-1">
        <button type="button" className="toolbar-icon-btn" aria-label={t('이전 슬라이드', 'Previous slide')} disabled={index === 0}
          onClick={() => changeSlide(Math.max(0, index - 1))}><ChevronLeft className="w-4 h-4" /></button>
        <span className="tabular-nums">{index + 1} / {model.slides.length}</span>
        <button type="button" className="toolbar-icon-btn" aria-label={t('다음 슬라이드', 'Next slide')} disabled={index + 1 >= model.slides.length}
          onClick={() => changeSlide(Math.min(model.slides.length - 1, index + 1))}><ChevronRight className="w-4 h-4" /></button>
        {(error || targetError) && <button type="button" className="toolbar-seg" onClick={onSwitchToEdit}>{t('슬라이드 편집으로 이동', 'Edit slides')}</button>}
      </div>
    </div>
    {unavailable && <div role="alert" className="px-3 py-1.5 text-xs text-amber-800 dark:text-amber-200">
      {t('이 변경은 원본 양식에 표시할 수 없어 마지막 저장본을 보여 드립니다. 구조 편집에서 내용을 확인해 주세요.', 'Showing the last saved version because this change cannot be displayed in the original layout. Check it in structure editing mode.')}
    </div>}
    <div className="flex-1 min-h-0 p-4 sm:p-8">
      <div ref={stage} className="h-full w-full grid place-items-center" aria-busy={painting}>
        <div className="relative bg-white shadow-md" style={{ width, height: width / ratio }}
          onClick={(event) => { if (event.target === event.currentTarget || event.target === canvas.current) { setSelected(null); setEditing(false); } }}>
          <canvas ref={canvas} role="img" aria-busy={painting} aria-label={t(`원본 슬라이드 ${index + 1}`, `Original slide ${index + 1}`)} data-testid="pptx-layout-canvas"
            style={{ width: '100%', height: '100%', visibility: (ready || hasPaintedRef.current) ? 'visible' : 'hidden' }} />
          {!unavailable && (ready || hasPaintedRef.current) && targets[index]?.map((item) => <button key={item.key} type="button" data-testid="pptx-layout-target"
            aria-label={`${item.row === undefined ? t('텍스트', 'Text') : t(`표 ${item.row + 1}행 ${item.col! + 1}열`, `Table row ${item.row + 1}, column ${item.col! + 1}`)}: ${item.text || t('빈 영역', 'Empty area')}`}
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
          {(ready || hasPaintedRef.current) && editing && target && <textarea key={target.key} autoFocus aria-label={t('원본 텍스트 편집', 'Edit original text')} data-testid="pptx-layout-text-editor"
            value={text} wrap="soft" spellCheck={false}
            onCompositionStart={() => { composingRef.current = true; }}
            onCompositionEnd={(event) => { composingRef.current = false; edit(target, event.currentTarget.value); }}
            onChange={(event) => edit(target, event.target.value)}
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
