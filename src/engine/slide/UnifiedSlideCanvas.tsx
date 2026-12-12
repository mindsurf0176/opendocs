import { useEffect, useRef, useState } from 'react';
import type { PointerEvent } from 'react';
import type { EngineTextStyle } from '../types';
import { computeSnapGuides, defaultSlideTextStyle, pointToElement, resizeElement, wrapSlideText } from './slideEngine';
import type { EngineSlide, ResizeHandle, SlideElement, SnapGuide } from './slideEngine';

export interface UnifiedSlideCanvasProps {
  slide: EngineSlide;
  width?: number;
  height?: number;
  readOnly?: boolean;
  onChange?: (slide: EngineSlide) => void;
  onSelectionChange?: (id: string | null) => void;
}
const handles: ResizeHandle[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];
function handlePoint(e: SlideElement, handle: ResizeHandle) {
  return { x: e.x + (handle.includes('w') ? 0 : handle.includes('e') ? e.w : e.w / 2), y: e.y + (handle.includes('n') ? 0 : handle.includes('s') ? e.h : e.h / 2) };
}
function font(style: EngineTextStyle) { return `${style.italic ? 'italic ' : ''}${style.bold ? 'bold ' : ''}${style.fontSize}px ${style.fontFamily}`; }

export function UnifiedSlideCanvas({ slide, width = 960, height = width * slide.height / slide.width, readOnly = false, onChange, onSelectionChange }: UnifiedSlideCanvasProps) {
  const container = useRef<HTMLDivElement>(null);
  const [measuredWidth, setMeasuredWidth] = useState(width);
  const viewportWidth = Math.min(width, measuredWidth), viewportHeight = height * viewportWidth / width;
  const canvas = useRef<HTMLCanvasElement>(null), proxy = useRef<HTMLTextAreaElement>(null);
  const images = useRef(new Map<string, HTMLImageElement>());
  const [imageRevision, setImageRevision] = useState(0);
  const composing = useRef(false);
  const drag = useRef<{ id: string; startX: number; startY: number; element: SlideElement; handle?: ResizeHandle; moved: boolean } | null>(null);
  const latest = useRef(slide); latest.current = slide;
  const [selectedId, setSelectedId] = useState<string | null>(null), [editing, setEditing] = useState(false);
  const [guides, setGuides] = useState<SnapGuide[]>([]), [draft, setDraft] = useState('');
  const selected = slide.elements.find(e => e.id === selectedId);
  const scaleX = viewportWidth / slide.width, scaleY = viewportHeight / slide.height;

  useEffect(() => {
    if (!container.current || typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(([entry]) => { if (entry.contentRect.width > 0) setMeasuredWidth(entry.contentRect.width); });
    observer.observe(container.current); return () => observer.disconnect();
  }, []);

  useEffect(() => {
    const cache = images.current;
    const sources = new Set(slide.elements.flatMap(element => element.imageDataUrl ? [element.imageDataUrl] : []));
    for (const [source, image] of cache) {
      if (!sources.has(source)) { image.onload = null; image.onerror = null; cache.delete(source); }
    }
    for (const source of sources) {
      let image = cache.get(source);
      if (!image) {
        image = new Image();
        cache.set(source, image);
        image.onload = () => setImageRevision(revision => revision + 1);
        image.src = source;
      } else if (!image.complete) {
        image.onload = () => setImageRevision(revision => revision + 1);
      }
    }
    return () => { for (const image of cache.values()) { image.onload = null; image.onerror = null; } };
  }, [slide]);

  function update(element: SlideElement) {
    const current = latest.current;
    const next = { ...current, elements: current.elements.map(e => e.id === element.id ? element : e) };
    latest.current = next; onChange?.(next);
  }
  function beginEdit(element: SlideElement) {
    if (readOnly || element.kind === 'table' || element.kind === 'image') return;
    setSelectedId(element.id); setDraft(element.text ?? ''); setEditing(true);
    if (proxy.current) { proxy.current.value = element.text ?? ''; proxy.current.focus({ preventScroll: true }); proxy.current.setSelectionRange(proxy.current.value.length, proxy.current.value.length); }
  }
  function position(event: PointerEvent<HTMLCanvasElement>) {
    const bounds = event.currentTarget.getBoundingClientRect();
    return { x: (event.clientX - bounds.left) * slide.width / bounds.width, y: (event.clientY - bounds.top) * slide.height / bounds.height };
  }

  useEffect(() => {
    const ctx = canvas.current?.getContext('2d');
    if (!ctx || !canvas.current || slide.width <= 0 || slide.height <= 0) return;
    const dpr = window.devicePixelRatio || 1;
    canvas.current.width = Math.round(viewportWidth * dpr); canvas.current.height = Math.round(viewportHeight * dpr);
    ctx.setTransform(dpr * scaleX, 0, 0, dpr * scaleY, 0, 0);
    ctx.fillStyle = slide.background ?? '#ffffff'; ctx.fillRect(0, 0, slide.width, slide.height);
    const drawText = (text: string, x: number, y: number, w: number, h: number, style: EngineTextStyle & { align?: 'left' | 'center' | 'right' }, padding: number) => {
      ctx.save(); ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip();
      ctx.font = font(style); ctx.fillStyle = style.color ?? '#18181b'; ctx.textBaseline = 'top';
      ctx.textAlign = style.align ?? 'left';
      const textX = style.align === 'center' ? x + w / 2 : style.align === 'right' ? x + w - padding : x + padding;
      const lines = wrapSlideText(text, Math.max(0, w - padding * 2), value => ctx.measureText(value).width, style);
      const lineHeight = style.fontSize * 1.25;
      lines.forEach((line, i) => ctx.fillText(line, textX, y + padding + i * lineHeight));
      ctx.restore();
    };
    for (const element of slide.elements) {
      const e = element, style = { ...defaultSlideTextStyle, ...e.style }, padding = e.padding ?? 6;
      ctx.save(); ctx.translate(e.x + e.w / 2, e.y + e.h / 2); ctx.rotate((e.rotation ?? 0) * Math.PI / 180); ctx.translate(-e.w / 2, -e.h / 2);
      ctx.beginPath();
      if (e.shape === 'ellipse') ctx.ellipse(e.w / 2, e.h / 2, Math.max(0, e.w / 2), Math.max(0, e.h / 2), 0, 0, Math.PI * 2);
      else if (e.shape === 'roundRect') {
        const radius = Math.max(0, Math.min(12, e.w / 2, e.h / 2));
        if (typeof ctx.roundRect === 'function') ctx.roundRect(0, 0, e.w, e.h, radius);
        else {
          ctx.moveTo(radius, 0);
          ctx.arcTo(e.w, 0, e.w, e.h, radius);
          ctx.arcTo(e.w, e.h, 0, e.h, radius);
          ctx.arcTo(0, e.h, 0, 0, radius);
          ctx.arcTo(0, 0, e.w, 0, radius);
          ctx.closePath();
        }
      }
      else ctx.rect(0, 0, e.w, e.h);
      if (e.fill || e.style?.backgroundColor) { ctx.fillStyle = e.fill ?? e.style?.backgroundColor ?? '#fff'; ctx.fill(); }
      if (e.stroke) { ctx.strokeStyle = e.stroke; ctx.lineWidth = 1; ctx.stroke(); }
      if (e.kind === 'image') {
        const image = e.imageDataUrl ? images.current.get(e.imageDataUrl) : undefined;
        if (image?.complete && image.naturalWidth > 0 && image.naturalHeight > 0) {
          const scale = Math.min(e.w / image.naturalWidth, e.h / image.naturalHeight);
          const w = image.naturalWidth * scale, h = image.naturalHeight * scale;
          ctx.drawImage(image, (e.w - w) / 2, (e.h - h) / 2, w, h);
        }
      } else if (e.kind === 'table') {
        const rows = e.rows ?? [], cols = Math.max(0, ...rows.map(row => row.length));
        if (rows.length && cols) rows.forEach((row, r) => {
          for (let c = 0; c < cols; c++) {
            const w = e.w / cols, h = e.h / rows.length;
            ctx.strokeStyle = e.stroke ?? '#d4d4d8'; ctx.lineWidth = 1; ctx.strokeRect(c * w, r * h, w, h);
            drawText(row[c] ?? '', c * w, r * h, w, h, style, padding);
          }
        });
      } else drawText(editing && e.id === selectedId ? draft : e.text ?? '', 0, 0, e.w, e.h, style, padding);
      ctx.restore();
    }
    if (selected) {
      ctx.strokeStyle = '#2563eb'; ctx.lineWidth = 1.5 / scaleX; ctx.strokeRect(selected.x, selected.y, selected.w, selected.h);
      if (!readOnly) for (const handle of handles) {
        const point = handlePoint(selected, handle), radius = 4 / scaleX;
        ctx.fillStyle = '#ffffff'; ctx.fillRect(point.x - radius, point.y - radius, radius * 2, radius * 2); ctx.strokeRect(point.x - radius, point.y - radius, radius * 2, radius * 2);
      }
    }
    ctx.strokeStyle = '#db2777'; ctx.lineWidth = 1 / scaleX; ctx.setLineDash([4 / scaleX, 3 / scaleX]);
    for (const guide of guides) { ctx.beginPath(); if (guide.axis === 'x') { ctx.moveTo(guide.position, 0); ctx.lineTo(guide.position, slide.height); } else { ctx.moveTo(0, guide.position); ctx.lineTo(slide.width, guide.position); } ctx.stroke(); }
    ctx.setLineDash([]);
  }, [slide, viewportWidth, viewportHeight, scaleX, scaleY, selected, selectedId, editing, draft, guides, readOnly, imageRevision]);

  const style = { ...defaultSlideTextStyle, ...selected?.style };
  return <div ref={container} style={{ position: 'relative', width, aspectRatio: `${width} / ${height}`, maxWidth: '100%', overflow: 'hidden', background: '#fff' }}>
    <canvas ref={canvas} tabIndex={0} role="img" aria-label="슬라이드 편집 영역" style={{ position: 'absolute', inset: 0, width: '100%', height: '100%', display: 'block', touchAction: 'none' }}
      onKeyDown={e => {
        if (!selected || readOnly || composing.current || e.nativeEvent.isComposing || e.keyCode === 229) return;
        if (e.key === 'Enter' || e.key === 'F2') { e.preventDefault(); beginEdit(selected); }
        else if (e.key === 'Escape') { setSelectedId(null); onSelectionChange?.(null); }
        else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); onChange?.({ ...slide, elements: slide.elements.filter(el => el.id !== selected.id) }); setSelectedId(null); onSelectionChange?.(null); }
        else if (e.key.startsWith('Arrow')) {
          e.preventDefault(); const step = e.shiftKey ? 10 : 1;
          update({ ...selected, x: Math.max(0, Math.min(slide.width - selected.w, selected.x + (e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0))), y: Math.max(0, Math.min(slide.height - selected.h, selected.y + (e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0))) });
        }
      }}
      onPointerDown={event => {
        const point = position(event); setEditing(false); event.currentTarget.focus();
        const handle = !readOnly && selected ? handles.find(h => { const p = handlePoint(selected, h); return Math.abs(point.x - p.x) <= (event.pointerType === 'touch' ? 14 : 7) / scaleX && Math.abs(point.y - p.y) <= (event.pointerType === 'touch' ? 14 : 7) / scaleY; }) : undefined;
        const hit = handle ? selected : pointToElement(slide.elements, point.x, point.y);
        if (!hit) { setSelectedId(null); onSelectionChange?.(null); return; }
        // Re-tap is resolved on pointerup so an already selected object can still drag.
        drag.current = { id: hit.id, startX: point.x, startY: point.y, element: hit, handle, moved: false };
        event.currentTarget.dataset.retap = String(selectedId === hit.id && !handle);
        setSelectedId(hit.id); onSelectionChange?.(hit.id); event.currentTarget.setPointerCapture(event.pointerId);
      }}
      onPointerMove={event => {
        const state = drag.current; if (!state || readOnly) return;
        const point = position(event), dx = point.x - state.startX, dy = point.y - state.startY;
        if (!state.moved && Math.hypot(dx * scaleX, dy * scaleY) < 3) return;
        state.moved = true;
        if (state.handle) { update(resizeElement(state.element, state.handle, dx, dy, { width: slide.width, height: slide.height })); return; }
        let next = { ...state.element, x: state.element.x + dx, y: state.element.y + dy };
        const snap = computeSnapGuides(next, latest.current.elements, slide.width, slide.height, 6 / Math.max(scaleX, scaleY));
        for (const guide of snap) next = { ...next, [guide.axis]: next[guide.axis] + guide.delta };
        next.x = Math.max(0, Math.min(Math.max(0, slide.width - next.w), next.x)); next.y = Math.max(0, Math.min(Math.max(0, slide.height - next.h), next.y));
        setGuides(snap.filter(g => g.axis === 'x' ? next.x === state.element.x + dx + g.delta : next.y === state.element.y + dy + g.delta)); update(next);
      }}
      onPointerUp={event => {
        const state = drag.current; drag.current = null; setGuides([]);
        if (event.currentTarget.hasPointerCapture(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId);
        if (state && !state.moved && event.currentTarget.dataset.retap === 'true') beginEdit(state.element);
      }}
      onPointerCancel={() => { drag.current = null; setGuides([]); }}
      onLostPointerCapture={() => { drag.current = null; setGuides([]); }} />
    <textarea ref={proxy} aria-label="선택한 슬라이드 텍스트 편집" value={draft} readOnly={readOnly || !selected} spellCheck={false}
      onCompositionStart={() => { composing.current = true; }} onCompositionEnd={e => { composing.current = false; if (selected && !readOnly) update({ ...selected, text: e.currentTarget.value }); }}
      onChange={e => { setDraft(e.target.value); if (selected && !readOnly) update({ ...selected, text: e.target.value }); }}
      onBlur={() => { if (!composing.current) setEditing(false); }}
      onKeyDown={e => {
        if (composing.current || e.nativeEvent.isComposing || e.keyCode === 229) return;
        if (e.key === 'Escape' || e.key === 'Tab' || (e.key === 'Enter' && (e.ctrlKey || e.metaKey))) { if (e.key !== 'Tab') e.preventDefault(); setEditing(false); if (e.key !== 'Tab') canvas.current?.focus(); }
      }}
      style={{ position: 'absolute', left: `${(selected?.x ?? 0) / slide.width * 100}%`, top: `${(selected?.y ?? 0) / slide.height * 100}%`,
        width: `${(selected?.w ?? 1) / slide.width * 100}%`, height: `${(selected?.h ?? 1) / slide.height * 100}%`,
        opacity: 0, pointerEvents: editing ? 'auto' : 'none', caretColor: 'transparent', resize: 'none', boxSizing: 'border-box',
        margin: 0, border: 0, padding: (selected?.padding ?? 6) * scaleX,
        fontFamily: style.fontFamily, fontSize: style.fontSize * scaleX, fontWeight: style.bold ? 'bold' : 'normal', fontStyle: style.italic ? 'italic' : 'normal',
        lineHeight: 1.25, textAlign: style.align ?? 'left',
        transform: `rotate(${selected?.rotation ?? 0}deg)`, transformOrigin: 'center' }}
      tabIndex={editing ? 0 : -1} />
  </div>;
}
