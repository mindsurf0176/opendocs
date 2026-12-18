import { usePageVisibility } from '../../hooks/usePageVisibility';
import { queuePageWork } from '../../hooks/pageWorkQueue';
import { findPdfHits, spanHighlights } from './pdfSearch';
import { computeTextSpanBox, extractPageGlyphAdvances, type PdfTextStyleMeta } from './pdfGlyphMetrics';
import { useEffect, useMemo, useRef, useState } from 'react';
import { pdfResources } from '../../platform/pdfResources';
import { uniquePdfText } from '../../formats/pdfText';
import type { RedactionBox } from '../../formats/pdfPii';
import * as pdfjsLib from 'pdfjs-dist';
import { Trash2 } from 'lucide-react';
import type { PdfAnnotation, PdfPageItem } from '../../types/document';

export type PdfTool = 'select' | 'text' | 'highlight' | 'draw' | 'note' | 'whiteout' | 'redact';

interface TextSpanItem {
  str: string;
  family?: string;
  left: number;
  top: number;
  fontSize: number;
  width: number;
  angle: number;
  dir: 'ltr' | 'rtl' | 'ttb';
  advances?: number[];
}

let sharedMeasureCtx: CanvasRenderingContext2D | null | undefined;
function getMeasureCtx(): CanvasRenderingContext2D | null {
  if (typeof document === 'undefined') return null;
  if (sharedMeasureCtx === undefined) {
    const c = document.createElement('canvas');
    c.width = 1;
    c.height = 1;
    sharedMeasureCtx = c.getContext('2d');
  }
  return sharedMeasureCtx;
}

function escapeCssFont(family: string): string {
  const clean = family.replace(/["\\\r\n;{}]/g, '').trim();
  if (!clean) return 'sans-serif';
  if (/^(?:serif|sans-serif|monospace|cursive|fantasy|system-ui)$/i.test(clean)) return clean;
  return `"${clean}", sans-serif`;
}

interface PdfPageCanvasProps {
  pdfDoc: pdfjsLib.PDFDocumentProxy | null;
  pageItem: PdfPageItem;
  pageNumber: number;
  zoom: number;
  fitWidth?: number;
  tool: PdfTool;
  color: string;
  searchQuery: string;
  activeHit?: { index: number };
  textIndexed?: boolean;
  annotations: PdfAnnotation[];
  redactionBoxes?: RedactionBox[];
  selectedAnnotId: string | null;
  onSelectAnnotation: (id: string | null) => void;
  onAddAnnotation: (annot: PdfAnnotation) => void;
  onAddRedactionBox?: (box: Omit<RedactionBox, 'id'>) => void;
  onRemoveRedactionBox?: (id: string) => void;
  onUpdateAnnotation: (id: string, patch: Partial<PdfAnnotation>) => void;
  onMoveAnnotation: (id: string, x: number, y: number) => void;
  onResizeAnnotation: (id: string, w: number, h: number) => void;
  onDeleteAnnotation: (id: string) => void;
  onTextExtracted?: (pageId: string, fullText: string) => void;
}

// All inserted pages and thumbnails from one import share the same byte array.
// PDF.js transfers the copy to its worker. Never transfer the model's source.
const imports = new WeakMap<Uint8Array, { task: pdfjsLib.PDFDocumentLoadingTask; users: number }>();

function useExternalPdf(bytes: Uint8Array | undefined, needed: boolean) {
  const [loaded, setLoaded] = useState<{ bytes: Uint8Array; doc: pdfjsLib.PDFDocumentProxy }>();
  useEffect(() => {
    setLoaded(undefined);
    if (!needed || !bytes) return;
    const entry = imports.get(bytes) ?? {
      task: pdfjsLib.getDocument({ data: new Uint8Array(bytes), ...pdfResources() }), users: 0,
    };
    imports.set(bytes, entry);
    entry.users++;
    let active = true;
    void entry.task.promise.then(doc => { if (active) setLoaded({ bytes, doc }); }).catch(() => {});
    return () => {
      active = false;
      if (--entry.users === 0) {
        imports.delete(bytes);
        void entry.task.destroy().catch(() => {});
      }
    };
  }, [bytes, needed]);
  return needed && loaded && loaded.bytes === bytes ? loaded.doc : null;
}

// Keep CSS geometry, text and annotation coordinates at the requested zoom.
// Limit the backing store even for poster-size PDFs on Retina screens.
function rasterScale(width: number, height: number, pixels = 8_000_000, minimum = 1) {
  return Math.min(Math.max(window.devicePixelRatio || 1, minimum), 2, Math.sqrt(pixels / (width * height)), 8192 / Math.max(width, height));
}

export function PdfPageThumbnail({
  pdfDoc,
  pageItem,
}: {
  pdfDoc: pdfjsLib.PDFDocumentProxy | null;
  pageItem: PdfPageItem;
}) {
  const { ref: canvasRef, visible } = usePageVisibility<HTMLCanvasElement>();
  const externalDoc = useExternalPdf(pageItem.externalPdfBytes, visible);

  useEffect(() => {
    let cancelled = false;
    let rendering: pdfjsLib.RenderTask | undefined;
    const canvas = canvasRef.current;
    if (!canvas) return;
    if (!visible) { canvas.width = canvas.height = 0; return; }

    if (pageItem.sourceIndex === -1) {
      const w = 120;
      const h = 170;
      canvas.width = w;
      canvas.height = h;
      const ctx = canvas.getContext('2d');
      if (ctx) {
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, w, h);
      }
      return () => { canvas.width = canvas.height = 0; };
    }

    const activePdf = pageItem.externalPdfBytes ? externalDoc : pdfDoc;
    if (!activePdf) return;

    (async () => {
      let page: pdfjsLib.PDFPageProxy | undefined;
      try {
        page = await activePdf.getPage(pageItem.sourceIndex + 1);
        if (cancelled) return;
        const rotation = (((page.rotate + pageItem.rotation) % 360) + 360) % 360;
        const viewport = page.getViewport({
          scale: 0.22,
          rotation,
        });
        const dpr = rasterScale(viewport.width, viewport.height, 512 * 768);
        canvas.width = Math.max(1, Math.floor(viewport.width * dpr));
        canvas.height = Math.max(1, Math.floor(viewport.height * dpr));
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
        rendering = page.render({ canvasContext: ctx, viewport });
        await rendering.promise;
        if (cancelled) return;
      } catch {
        // Ignore cancelled/destroyed document race
      } finally {
        // PDF.js defers cleanup while another render of this page is active.
        page?.cleanup?.();
      }
    })();

    return () => {
      cancelled = true;
      rendering?.cancel();
      canvas.width = canvas.height = 0;
    };
  }, [pdfDoc, externalDoc, pageItem.sourceIndex, pageItem.rotation, pageItem.externalPdfBytes, visible]);

  return (
    <canvas
      ref={canvasRef}
      data-testid="pdf-thumb-canvas"
      className="w-full aspect-[595/842] rounded-xs bg-white border border-black/10 block object-contain pointer-events-none"
    />
  );
}

export function PdfPageView({
  pdfDoc,
  pageItem,
  pageNumber,
  zoom: magnification,
  fitWidth,
  tool,
  color,
  searchQuery,
  activeHit,
  textIndexed,
  annotations,
  redactionBoxes,
  selectedAnnotId,
  onSelectAnnotation,
  onAddAnnotation,
  onAddRedactionBox,
  onRemoveRedactionBox,
  onUpdateAnnotation,
  onMoveAnnotation,
  onResizeAnnotation,
  onDeleteAnnotation,
  onTextExtracted,
}: PdfPageCanvasProps) {
  const { ref: pageRef, visible } = usePageVisibility<HTMLDivElement>();
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const onTextExtractedRef = useRef(onTextExtracted);
  onTextExtractedRef.current = onTextExtracted;
  const overlayRef = useRef<HTMLDivElement>(null);
  const [baseDims, setBaseDims] = useState({ width: 595, height: 842 });
  const zoom = magnification * (fitWidth ? Math.min(1, fitWidth / baseDims.width) : 1);
  const dims = { width: baseDims.width * zoom, height: baseDims.height * zoom };
  const [textSpans, setTextSpans] = useState<TextSpanItem[]>([]);
  const paintedZoom = useRef<number | undefined>(undefined);
  const [drawingPoints, setDrawingPoints] = useState<Array<{ x: number; y: number }>>([]);
  const [boxDraft, setBoxDraft] = useState<{
    x0: number;
    y0: number;
    x1: number;
    y1: number;
  } | null>(null);
  const [dragPreview, setDragPreview] = useState<{ id: string; x: number; y: number } | null>(null);
  const [resizePreview, setResizePreview] = useState<{ id: string; w: number; h: number } | null>(
    null,
  );
  const indexing = !!searchQuery.trim() && !textIndexed;
  const externalDoc = useExternalPdf(pageItem.externalPdfBytes, visible || indexing);

  useEffect(() => {
    let cancelled = false;
    if (pageItem.sourceIndex === -1) {
      setBaseDims({ width: 595, height: 842 });

      return;
    }
    const activePdf = pageItem.externalPdfBytes ? externalDoc : pdfDoc;
    if (!activePdf) return;
    if (!indexing) return;
    const cancelPending = queuePageWork(async () => {
      if (cancelled) return;
      const page = await activePdf.getPage(pageItem.sourceIndex + 1);
      try {
        if (cancelled) return;
        const viewport = page.getViewport({ scale: 1, rotation: (((page.rotate + pageItem.rotation) % 360) + 360) % 360 });
        setBaseDims({ width: viewport.width, height: viewport.height });
        const content = await page.getTextContent();
        if (!cancelled) onTextExtractedRef.current?.(pageItem.id,
          uniquePdfText(content.items).filter(item => item.str).map(item => item.str).join(' '));
      } finally {
        page.cleanup?.();
      }
    });
    return () => { cancelled = true; cancelPending(); };
  }, [pdfDoc, externalDoc, pageItem.id, pageItem.sourceIndex, pageItem.rotation, pageItem.externalPdfBytes, indexing]);

  useEffect(() => {
    let cancelled = false;
    let rendering: pdfjsLib.RenderTask | undefined;
    const canvas = canvasRef.current;
    if (!canvas) return;
    setTextSpans([]);
    if (!visible) {
      canvas.width = canvas.height = 0;
      return;
    }

    if (pageItem.sourceIndex === -1) {
      const w = Math.round(595 * zoom);
      const h = Math.round(842 * zoom);
      const dpr = rasterScale(w, h);
      canvas.width = w * dpr;
      canvas.height = h * dpr;
      const ctx = canvas.getContext('2d');
      if (ctx) {
        ctx.scale(dpr, dpr);
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, w, h);
      }

      setTextSpans([]);
      return () => { canvas.width = canvas.height = 0; };
    }

    const activePdf = pageItem.externalPdfBytes ? externalDoc : pdfDoc;
    if (!activePdf) return;

    (async () => {
      let page: pdfjsLib.PDFPageProxy | undefined;
      try {
        page = await activePdf.getPage(pageItem.sourceIndex + 1);
        if (cancelled) return;
        const rotation = (((page.rotate + pageItem.rotation) % 360) + 360) % 360;
        const viewport = page.getViewport({
          scale: zoom,
          rotation,
        });
        const base = page.getViewport({ scale: 1, rotation });
        setBaseDims({ width: base.width, height: base.height });
        // Preserve fine form marks while fitting a page into a narrow viewport.
        const dpr = rasterScale(viewport.width, viewport.height, 8_000_000, fitWidth ? 1 / zoom : 1);
        canvas.width = Math.max(1, Math.floor(viewport.width * dpr));
        canvas.height = Math.max(1, Math.floor(viewport.height * dpr));

        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
        rendering = page.render({ canvasContext: ctx, viewport });
        await rendering.promise;
        if (cancelled) return;

        // Only visible pages need positioned selectable text spans.
        const textContent = await page.getTextContent();
        if (cancelled) return;
        const filteredItems = uniquePdfText(textContent.items).filter(item => Boolean(item.str));
        const advancesMap = await extractPageGlyphAdvances(page, filteredItems);
        if (cancelled) return;
        const userUnit = page.userUnit || 1;
        const spans: TextSpanItem[] = filteredItems.map((rawItem, idx) => {
          const style = textContent.styles?.[rawItem.fontName] as PdfTextStyleMeta | undefined;
          const computed = computeTextSpanBox(rawItem, viewport, style, userUnit);
          return {
            str: computed.str,
            family: computed.family,
            left: computed.left,
            top: computed.top,
            angle: computed.angle,
            fontSize: computed.fontSize,
            width: computed.width,
            dir: computed.dir,
            advances: advancesMap.get(idx),
          };
        });
        paintedZoom.current = zoom;
        setTextSpans(spans);
      } catch {
        // Ignore cancelled render tasks
      } finally {
        // PDF.js defers cleanup while another render of this page is active.
        page?.cleanup?.();
      }
    })();

    return () => {
      cancelled = true;
      rendering?.cancel();
      canvas.width = canvas.height = 0;
    };
  }, [
    pdfDoc,
    externalDoc,
    pageItem.id,
    pageItem.sourceIndex,
    pageItem.rotation,
    pageItem.externalPdfBytes,
    fitWidth,
    zoom,
    visible,
  ]);

  const toNorm = (clientX: number, clientY: number) => {
    const rect = overlayRef.current!.getBoundingClientRect();
    return {
      x: Math.max(0, Math.min(1, (clientX - rect.left) / rect.width)),
      y: Math.max(0, Math.min(1, (clientY - rect.top) / rect.height)),
    };
  };

  const handlePointerDown = (e: React.PointerEvent) => {
    if ((e.target as HTMLElement).closest('[data-annot-control="true"]')) return;
    if (tool === 'select') {
      onSelectAnnotation(null);
      return;
    }

    const pt = toNorm(e.clientX, e.clientY);
    if (tool === 'text' || tool === 'note') {
      onAddAnnotation({
        id: `annot-${Date.now().toString(36)}`,
        pageId: pageItem.id,
        type: tool,
        x: pt.x,
        y: pt.y,
        text: tool === 'note' ? '검토 메모' : '텍스트 입력',
        fontSize: tool === 'note' ? 12 : 15,
        color: tool === 'note' ? '#713F12' : color,
      });
      return;
    }

    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    if (tool === 'draw') {
      setDrawingPoints([pt]);
    } else if (tool === 'highlight' || tool === 'whiteout' || tool === 'redact') {
      setBoxDraft({ x0: pt.x, y0: pt.y, x1: pt.x, y1: pt.y });
    }
  };

  const handlePointerMove = (e: React.PointerEvent) => {
    if (tool === 'draw' && drawingPoints.length > 0) {
      setDrawingPoints((prev) => [...prev, toNorm(e.clientX, e.clientY)]);
    } else if ((tool === 'highlight' || tool === 'whiteout' || tool === 'redact') && boxDraft) {
      const pt = toNorm(e.clientX, e.clientY);
      setBoxDraft((prev) => (prev ? { ...prev, x1: pt.x, y1: pt.y } : null));
    }
  };

  const handlePointerUp = () => {
    if (tool === 'draw' && drawingPoints.length >= 2) {
      onAddAnnotation({
        id: `annot-${Date.now().toString(36)}`,
        pageId: pageItem.id,
        type: 'draw',
        x: drawingPoints[0].x,
        y: drawingPoints[0].y,
        color,
        points: drawingPoints,
        strokeWidth: 2.2,
      });
    }
    if ((tool === 'highlight' || tool === 'whiteout' || tool === 'redact') && boxDraft) {
      const x = Math.min(boxDraft.x0, boxDraft.x1);
      const y = Math.min(boxDraft.y0, boxDraft.y1);
      const w = Math.abs(boxDraft.x1 - boxDraft.x0);
      const h = Math.abs(boxDraft.y1 - boxDraft.y0);
      if (w > 0.01 && h > 0.005) {
        if (tool === 'redact') {
          onAddRedactionBox?.({ pageIndex: pageNumber - 1, x, y, w, h });
        } else {
          onAddAnnotation({
            id: `annot-${Date.now().toString(36)}`,
            pageId: pageItem.id,
            type: tool,
            x,
            y,
            w,
            h,
            text: tool === 'whiteout' ? '' : undefined,
            fontSize: tool === 'whiteout' ? 12 : undefined,
            color: tool === 'whiteout' ? '#18181B' : color === '#18181B' ? '#FACC15' : color,
          });
        }
      }
    }
    setDrawingPoints([]);
    setBoxDraft(null);
  };

  const highlights = useMemo(() => {
    if (!searchQuery.trim()) return [];
    const strings = textSpans.map(span => span.str);
    const hits = findPdfHits(strings.join(' '), searchQuery);
    if (!hits.length) return [];
    const ctx = getMeasureCtx();
    return spanHighlights(strings, hits, (index, text) => {
      const span = textSpans[index];
      if (!span) return 0;
      if (span.advances && text.length < span.advances.length) {
        return span.advances[text.length];
      }
      if (!ctx?.measureText || !span.family) return 0;
      ctx.font = `32px ${escapeCssFont(span.family)}`;
      return ctx.measureText(text).width;
    }, { rtl: (index) => textSpans[index]?.dir === 'rtl' });
  }, [textSpans, searchQuery]);
  // First bring the placeholder into view, then center its exact match once
  // the lazy text layer mounts. Manual scrolling away should not pull it back.
  const pendingHit = useRef(false);
  useEffect(() => {
    pendingHit.current = !!activeHit;
    if (activeHit && !pageRef.current?.querySelector('[data-active-hit]')) {
      pageRef.current?.scrollIntoView?.({block:'center', inline:'center'});
    }
  }, [activeHit, pageRef, zoom]);
  useEffect(() => {
    if (!pendingHit.current || paintedZoom.current !== zoom) return;
    const mark = pageRef.current?.querySelector('[data-active-hit]');
    if (mark) {
      mark.scrollIntoView?.({block:'center', inline:'center'});
      pendingHit.current = false;
    }
  }, [activeHit, highlights, pageRef, zoom]);

  const startAnnotDrag = (e: React.PointerEvent, annot: PdfAnnotation) => {
    const rect = overlayRef.current?.getBoundingClientRect();
    if (!rect) return;
    e.stopPropagation();
    onSelectAnnotation(annot.id);
    const startX = e.clientX;
    const startY = e.clientY;
    const origX = annot.x;
    const origY = annot.y;
    let latestX = origX;
    let latestY = origY;

    const onMove = (ev: PointerEvent) => {
      const dx = (ev.clientX - startX) / rect.width;
      const dy = (ev.clientY - startY) / rect.height;
      latestX = Math.max(0, Math.min(0.95, origX + dx));
      latestY = Math.max(0, Math.min(0.95, origY + dy));
      setDragPreview({ id: annot.id, x: latestX, y: latestY });
    };
    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      setDragPreview(null);
      if (Math.hypot(latestX - origX, latestY - origY) > 0.002) {
        onMoveAnnotation(annot.id, latestX, latestY);
      }
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  const annotPos = (a: PdfAnnotation) =>
    dragPreview?.id === a.id ? { x: dragPreview.x, y: dragPreview.y } : { x: a.x, y: a.y };

  const startAnnotResize = (
    e: React.PointerEvent,
    annot: PdfAnnotation,
    defaultW: number,
    defaultH: number,
  ) => {
    const rect = overlayRef.current?.getBoundingClientRect();
    if (!rect) return;
    e.stopPropagation();
    onSelectAnnotation(annot.id);
    const startX = e.clientX;
    const startY = e.clientY;
    const origW = annot.w ?? defaultW;
    const origH = annot.h ?? defaultH;
    let latestW = origW;
    let latestH = origH;

    const onMove = (ev: PointerEvent) => {
      const dx = (ev.clientX - startX) / rect.width;
      const dy = (ev.clientY - startY) / rect.height;
      latestW = Math.max(0.04, Math.min(Math.max(0.04, 1 - annot.x), origW + dx));
      latestH = Math.max(0.02, Math.min(Math.max(0.02, 1 - annot.y), origH + dy));
      setResizePreview({ id: annot.id, w: latestW, h: latestH });
    };
    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      setResizePreview(null);
      if (Math.hypot(latestW - origW, latestH - origH) > 0.002) {
        onResizeAnnotation(annot.id, latestW, latestH);
      }
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  const annotSize = (a: PdfAnnotation, defW: number, defH: number) =>
    resizePreview?.id === a.id
      ? { w: resizePreview.w, h: resizePreview.h }
      : { w: a.w ?? defW, h: a.h ?? defH };

  return (
    <div ref={pageRef} className="flex flex-col items-center gap-1.5" data-page-mounted={visible ? 'true' : 'false'} data-pdf-page-id={pageItem.id}>
      <div
        ref={overlayRef}
        onPointerDown={handlePointerDown}
        onPointerMove={handlePointerMove}
        onPointerUp={handlePointerUp}
        style={{ width: dims.width, height: dims.height }}
        className={`relative bg-white shadow-sm border border-black/15 overflow-hidden ${
          tool === 'select' ? 'select-text' : 'touch-none select-none'
        } ${
          tool === 'draw' || tool === 'highlight' || tool === 'whiteout' || tool === 'redact'
            ? 'cursor-crosshair'
            : tool === 'text' || tool === 'note'
              ? 'cursor-text'
              : 'cursor-default'
        }`}
      >
        <canvas
          ref={canvasRef}
          style={{ width: dims.width, height: dims.height }}
          className="block pointer-events-none"
        />

        {visible && <>
        {/* Selectable & searchable PDF text layer */}
        <div
          className={`absolute inset-0 overflow-hidden ${
            tool === 'select' ? 'pointer-events-auto' : 'pointer-events-none'
          }`}
        >
          {textSpans.map((sp, i) => {

            return (
              <span
                key={i}
                style={{
                  position: 'absolute',
                  left: sp.left,
                  top: sp.top,
                  fontSize: sp.fontSize,
                  fontFamily: sp.family ? escapeCssFont(sp.family) : undefined,
                  lineHeight: 1,
                  whiteSpace: 'pre',
                  direction: sp.dir === 'rtl' ? 'rtl' : 'ltr',
                  color: 'transparent',
                  transform: `rotate(${sp.angle}rad)`,
                  transformOrigin: 'top left',
                }}
              >
                {highlights[i]?.map(part => <span key={part.index} aria-hidden
                  data-active-hit={part.index === activeHit?.index || undefined}
                  style={{position:'absolute', pointerEvents:'none', top:0, height:sp.fontSize,
                    left:part.left*sp.width, width:part.width*sp.width,
                    backgroundColor:part.index === activeHit?.index ? '#f9731680' : '#facc1573'}} />)}
                {sp.str}
              </span>
            );
          })}
        </div>

        {/* Vector SVG layer for freehand & box draft */}
        <svg
          className="absolute inset-0 w-full h-full pointer-events-none"
          viewBox="0 0 100 100"
          preserveAspectRatio="none"
        >
          {boxDraft && (
            <rect
              x={Math.min(boxDraft.x0, boxDraft.x1) * 100}
              y={Math.min(boxDraft.y0, boxDraft.y1) * 100}
              width={Math.abs(boxDraft.x1 - boxDraft.x0) * 100}
              height={Math.abs(boxDraft.y1 - boxDraft.y0) * 100}
              fill={tool === 'redact' ? '#09090b' : tool === 'whiteout' ? '#FFFFFF' : color === '#18181B' ? '#FACC15' : color}
              fillOpacity={tool === 'redact' ? 0.8 : tool === 'whiteout' ? 0.92 : 0.35}
              stroke={tool === 'redact' ? '#e11d48' : tool === 'whiteout' ? '#1D4ED8' : undefined}
              strokeWidth={tool === 'redact' || tool === 'whiteout' ? 0.3 : 0}
            />
          )}
          {annotations
            .filter((a) => a.type === 'draw' && a.points && a.points.length >= 2)
            .map((a) => (
              <polyline
                key={a.id}
                fill="none"
                stroke={a.color}
                strokeWidth={(a.strokeWidth ?? 2) * (selectedAnnotId === a.id ? 0.24 : 0.16)}
                strokeLinecap="round"
                strokeLinejoin="round"
                style={{
                  pointerEvents: tool === 'select' ? 'stroke' : 'none',
                  cursor: tool === 'select' ? 'pointer' : undefined,
                }}
                onClick={(e) => {
                  e.stopPropagation();
                  onSelectAnnotation(a.id);
                }}
                points={a.points!.map((p) => `${p.x * 100},${p.y * 100}`).join(' ')}
              />
            ))}
          {drawingPoints.length >= 2 && (
            <polyline
              fill="none"
              stroke={color}
              strokeWidth={0.35}
              strokeLinecap="round"
              strokeLinejoin="round"
              points={drawingPoints.map((p) => `${p.x * 100},${p.y * 100}`).join(' ')}
            />
          )}
        </svg>

        {/* Pending Redaction Preview Boxes */}
        {redactionBoxes?.map((box) => (
          <div
            key={box.id}
            data-annot-control="true"
            data-testid="pdf-redaction-box"
            style={{
              position: 'absolute',
              left: `${box.x * 100}%`,
              top: `${box.y * 100}%`,
              width: `${box.w * 100}%`,
              height: `${box.h * 100}%`,
            }}
            className="z-[15] bg-zinc-950/75 border-2 border-dashed border-rose-500 group"
          >
            {onRemoveRedactionBox && (
              <button
                type="button"
                onClick={(e) => { e.stopPropagation(); onRemoveRedactionBox(box.id); }}
                className="opacity-0 group-hover:opacity-100 focus:opacity-100 absolute -top-2.5 -right-2.5 p-1 rounded-full bg-rose-600 text-white shadow-xs"
                aria-label="가리기 후보 제거"
              >
                <Trash2 className="w-2.5 h-2.5" />
              </button>
            )}
          </div>
        ))}

        {/* Highlight Boxes (selectable & draggable in select mode) */}
        {annotations
          .filter((a) => a.type === 'highlight')
          .map((a) => {
            const pos = annotPos(a);
            const selected = selectedAnnotId === a.id;
            return (
              <div
                key={a.id}
                data-annot-control="true"
                onClick={(e) => {
                  e.stopPropagation();
                  onSelectAnnotation(a.id);
                }}
                onPointerDown={(e) => startAnnotDrag(e, a)}
                style={{
                  position: 'absolute',
                  left: `${pos.x * 100}%`,
                  top: `${pos.y * 100}%`,
                  width: `${annotSize(a, 0.2, 0.03).w * 100}%`,
                  height: `${annotSize(a, 0.2, 0.03).h * 100}%`,
                }}
                className={`group z-[6] ${
                  tool === 'select' ? 'pointer-events-auto cursor-move' : 'pointer-events-none'
                } ${selected ? 'ring-2 ring-[var(--accent)]' : ''}`}
              >
                <div
                  className="w-full h-full"
                  style={{ backgroundColor: a.color, opacity: 0.35 }}
                />
                {selected && (
                  <div
                    data-annot-control="true"
                    data-testid="pdf-annot-resize-handle"
                    onPointerDown={(e) => startAnnotResize(e, a, 0.2, 0.03)}
                    className="absolute -right-1.5 -bottom-1.5 w-3 h-3 rounded-full bg-[var(--accent)] border-2 border-white cursor-nwse-resize z-20"
                    title="크기 조절"
                  />
                )}
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onDeleteAnnotation(a.id);
                  }}
                  className={`${
                    selected ? 'opacity-100' : 'opacity-0 group-hover:opacity-100'
                  } focus:opacity-100 absolute -top-2.5 -right-2.5 p-1 rounded-full bg-rose-600 text-white shadow-xs`}
                  title="형광펜 삭제"
                  aria-label="형광펜 삭제"
                >
                  <Trash2 className="w-2.5 h-2.5" />
                </button>
              </div>
            );
          })}

        {/* Selected freehand stroke delete pill */}
        {annotations
          .filter(
            (a) =>
              a.type === 'draw' &&
              a.id === selectedAnnotId &&
              a.points &&
              a.points.length >= 2,
          )
          .map((a) => (
            <button
              key={`del-${a.id}`}
              type="button"
              data-annot-control="true"
              onClick={(e) => {
                e.stopPropagation();
                onDeleteAnnotation(a.id);
              }}
              style={{
                position: 'absolute',
                left: `${a.points![0].x * 100}%`,
                top: `${Math.max(0, a.points![0].y * 100 - 3)}%`,
              }}
              className="z-20 p-1 rounded-full bg-rose-600 text-white shadow-xs"
              title="그리기 삭제"
              aria-label="그리기 삭제"
            >
              <Trash2 className="w-3 h-3" />
            </button>
          ))}

        {/* Signature & Stamp Overlays */}
        {annotations
          .filter((a) => a.type === 'signature' && a.imageDataUrl)
          .map((a) => {
            const pos = annotPos(a);
            const selected = selectedAnnotId === a.id;
            return (
              <div
                key={a.id}
                data-annot-control="true"
                onClick={(e) => {
                  e.stopPropagation();
                  onSelectAnnotation(a.id);
                }}
                onPointerDown={(e) => startAnnotDrag(e, a)}
                style={{
                  position: 'absolute',
                  left: `${pos.x * 100}%`,
                  top: `${pos.y * 100}%`,
                  width: `${annotSize(a, 0.24, 0.1).w * 100}%`,
                  height: `${annotSize(a, 0.24, 0.1).h * 100}%`,
                }}
                className={`group z-10 cursor-move rounded-xs p-0.5 ${
                  selected
                    ? 'ring-2 ring-[var(--accent)] bg-blue-50/20'
                    : 'hover:ring-1 hover:ring-blue-400/70'
                }`}
              >
                <img
                  src={a.imageDataUrl}
                  alt="서명"
                  draggable={false}
                  className="w-full h-full object-contain pointer-events-none"
                />
                {selected && (
                  <div
                    data-annot-control="true"
                    data-testid="pdf-annot-resize-handle"
                    onPointerDown={(e) => startAnnotResize(e, a, 0.24, 0.1)}
                    className="absolute -right-1.5 -bottom-1.5 w-3 h-3 rounded-full bg-[var(--accent)] border-2 border-white cursor-nwse-resize z-20"
                    title="크기 조절"
                  />
                )}
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onDeleteAnnotation(a.id);
                  }}
                  className={`${
                    selected ? 'opacity-100' : 'opacity-0 group-hover:opacity-100'
                  } focus:opacity-100 absolute -top-2.5 -right-2.5 p-1 rounded-full bg-rose-600 text-white shadow-xs`}
                  title="서명 삭제"
                  aria-label="서명 삭제"
                >
                  <Trash2 className="w-2.5 h-2.5" />
                </button>
              </div>
            );
          })}

        {/* Whiteout / Text Replacement Boxes */}
        {annotations
          .filter((a) => a.type === 'whiteout')
          .map((a) => {
            const pos = annotPos(a);
            const selected = selectedAnnotId === a.id;
            return (
              <div
                key={a.id}
                data-annot-control="true"
                onClick={(e) => {
                  e.stopPropagation();
                  onSelectAnnotation(a.id);
                }}
                onPointerDown={(e) => {
                  if ((e.target as HTMLElement).tagName === 'INPUT') {
                    onSelectAnnotation(a.id);
                    return;
                  }
                  startAnnotDrag(e, a);
                }}
                style={{
                  position: 'absolute',
                  left: `${pos.x * 100}%`,
                  top: `${pos.y * 100}%`,
                  width: `${annotSize(a, 0.25, 0.04).w * 100}%`,
                  height: `${annotSize(a, 0.25, 0.04).h * 100}%`,
                }}
                className={`group z-10 bg-white border border-dashed flex items-center cursor-move ${
                  selected ? 'border-[var(--accent)] ring-2 ring-[var(--accent)]/40' : 'border-zinc-400/70'
                }`}
              >
                <input
                  type="text"
                  value={a.text ?? ''}
                  onFocus={() => onSelectAnnotation(a.id)}
                  onChange={(e) => onUpdateAnnotation(a.id, { text: e.target.value })}
                  placeholder="덮어쓸 텍스트…"
                  style={{ fontSize: `${(a.fontSize ?? 12) * zoom}px`, color: a.color }}
                  className="w-full h-full px-1 bg-transparent outline-none"
                />
                {selected && (
                  <div
                    data-annot-control="true"
                    data-testid="pdf-annot-resize-handle"
                    onPointerDown={(e) => startAnnotResize(e, a, 0.25, 0.04)}
                    className="absolute -right-1.5 -bottom-1.5 w-3 h-3 rounded-full bg-[var(--accent)] border-2 border-white cursor-nwse-resize z-20"
                    title="크기 조절"
                  />
                )}
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onDeleteAnnotation(a.id);
                  }}
                  className={`${
                    selected ? 'opacity-100' : 'opacity-0 group-hover:opacity-100'
                  } focus:opacity-100 absolute -top-2.5 -right-2.5 p-1 rounded-full bg-rose-600 text-white shadow-xs`}
                  title="지우개 삭제"
                  aria-label="지우개 삭제"
                >
                  <Trash2 className="w-2.5 h-2.5" />
                </button>
              </div>
            );
          })}

        {/* Editable Text & Sticky Note Overlays */}
        {annotations
          .filter((a) => a.type === 'text' || a.type === 'note')
          .map((a) => {
            const pos = annotPos(a);
            const selected = selectedAnnotId === a.id;
            return (
              <div
                key={a.id}
                data-annot-control="true"
                onClick={(e) => {
                  e.stopPropagation();
                  onSelectAnnotation(a.id);
                }}
                onPointerDown={(e) => {
                  if ((e.target as HTMLElement).tagName === 'INPUT') {
                    onSelectAnnotation(a.id);
                    return;
                  }
                  startAnnotDrag(e, a);
                }}
                style={{
                  position: 'absolute',
                  left: `${pos.x * 100}%`,
                  top: `${pos.y * 100}%`,
                }}
                className={`group z-10 cursor-move p-0.5 rounded-xs ${
                  selected ? 'ring-2 ring-[var(--accent)]' : ''
                }`}
              >
                <div className="flex items-start gap-1">
                  <input
                    type="text"
                    value={a.text ?? ''}
                    onFocus={() => onSelectAnnotation(a.id)}
                    onChange={(e) => onUpdateAnnotation(a.id, { text: e.target.value })}
                    style={{
                      fontSize: `${(a.fontSize ?? 14) * zoom}px`,
                      color: a.type === 'note' ? '#713F12' : a.color,
                    }}
                    className={
                      a.type === 'note'
                        ? 'px-2 py-1 rounded-xs bg-amber-100 border border-amber-500 shadow-xs outline-none min-w-[120px]'
                        : 'px-1 py-0.5 rounded-xs bg-white/85 border border-blue-400/70 outline-none font-medium min-w-[100px]'
                    }
                  />
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onDeleteAnnotation(a.id);
                    }}
                    className={`${
                      selected ? 'opacity-100' : 'opacity-0 group-hover:opacity-100'
                    } focus:opacity-100 p-1 rounded bg-rose-600 text-white shadow-xs`}
                    title="주석 삭제"
                    aria-label="주석 삭제"
                  >
                    <Trash2 className="w-3 h-3" />
                  </button>
                </div>
              </div>
            );
          })}
        </>}
      </div>
      <span className="text-[11px] text-[var(--text-secondary)] tabular-nums">
        페이지 {pageNumber}
        {pageItem.rotation % 360 !== 0 ? ` · ${pageItem.rotation}° 회전` : ''}
      </span>
    </div>
  );
}

