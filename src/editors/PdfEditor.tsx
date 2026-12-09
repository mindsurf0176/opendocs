import { useEffect, useMemo, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { PDFDocument } from 'pdf-lib';
import {
  MousePointer2,
  Type,
  Highlighter,
  PenTool,
  StickyNote,
  Eraser,
  RotateCw,
  Trash2,
  FilePlus2,
  FileInput,
  ZoomIn,
  ZoomOut,
  ArrowUp,
  ArrowDown,
  Undo2,
  Redo2,
  Search,
  Stamp,
  Scissors,
  X,
  Upload,
} from 'lucide-react';
import type { PdfAnnotation, PdfModel, PdfPageItem } from '../types/document';
import { serializePdf, splitPdfBytes } from '../formats/pdf';
import { saveBytesToDisk } from '../platform/fileSystem';
import { useUndoHistory } from '../hooks/useHistory';
import { FindBar } from '../components/FindBar';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorkerUrl;

interface PdfEditorProps {
  docId: string;
  docName?: string;
  model: PdfModel;
  onChange: (next: PdfModel) => void;
  findOpen: boolean;
  onFindOpenChange: (open: boolean) => void;
}

type PdfTool = 'select' | 'text' | 'highlight' | 'draw' | 'note' | 'whiteout';

const ANNOT_COLORS = ['#DC2626', '#1D4ED8', '#059669', '#FACC15', '#18181B'];
const SIG_INK_COLORS = ['#18181B', '#1D4ED8', '#DC2626'];

function parsePageSpec(spec: string, totalPages: number): number[] {
  const cleaned = spec.trim();
  if (!cleaned) throw new Error('추출할 페이지 범위(예: 1-2, 4)를 입력하세요.');
  const seen = new Set<number>();
  const ordered: number[] = [];
  for (const part of cleaned.split(',')) {
    const token = part.trim();
    if (!token) continue;
    if (/^\d+$/.test(token)) {
      const p = Number(token);
      if (p < 1 || p > totalPages) {
        throw new Error(`페이지 ${p}는 유효 범위(1~${totalPages})를 벗어났습니다.`);
      }
      if (!seen.has(p)) {
        seen.add(p);
        ordered.push(p);
      }
      continue;
    }
    const rangeMatch = token.match(/^(\d+)\s*-\s*(\d+)$/);
    if (rangeMatch) {
      const a = Number(rangeMatch[1]);
      const b = Number(rangeMatch[2]);
      if (a < 1 || b < 1 || a > totalPages || b > totalPages) {
        throw new Error(`범위 "${token}"가 전체 ${totalPages}쪽을 벗어났습니다.`);
      }
      const step = a <= b ? 1 : -1;
      for (let p = a; step > 0 ? p <= b : p >= b; p += step) {
        if (!seen.has(p)) {
          seen.add(p);
          ordered.push(p);
        }
      }
      continue;
    }
    throw new Error(`잘못된 페이지 지정입니다: "${token}"`);
  }
  if (ordered.length === 0) throw new Error('추출할 페이지가 없습니다.');
  return ordered;
}

interface TextSpanItem {
  str: string;
  left: number;
  top: number;
  fontSize: number;
  width: number;
}

interface PdfPageCanvasProps {
  pdfDoc: pdfjsLib.PDFDocumentProxy | null;
  pageItem: PdfPageItem;
  pageNumber: number;
  zoom: number;
  tool: PdfTool;
  color: string;
  searchQuery: string;
  annotations: PdfAnnotation[];
  selectedAnnotId: string | null;
  onSelectAnnotation: (id: string | null) => void;
  onAddAnnotation: (annot: PdfAnnotation) => void;
  onUpdateAnnotation: (id: string, patch: Partial<PdfAnnotation>) => void;
  onMoveAnnotation: (id: string, x: number, y: number) => void;
  onResizeAnnotation: (id: string, w: number, h: number) => void;
  onDeleteAnnotation: (id: string) => void;
  onTextExtracted?: (pageId: string, fullText: string) => void;
}

function PdfPageThumbnail({
  pdfDoc,
  pageItem,
}: {
  pdfDoc: pdfjsLib.PDFDocumentProxy | null;
  pageItem: PdfPageItem;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [externalDoc, setExternalDoc] = useState<pdfjsLib.PDFDocumentProxy | null>(null);

  useEffect(() => {
    let active = true;
    if (!pageItem.externalPdfBytes) {
      setExternalDoc(null);
      return;
    }
    const loading = pdfjsLib.getDocument({ data: new Uint8Array(pageItem.externalPdfBytes) });
    loading.promise
      .then((d) => {
        if (active) setExternalDoc(d);
      })
      .catch(() => {});
    return () => {
      active = false;
      loading.destroy().catch(() => {});
    };
  }, [pageItem.externalPdfBytes]);

  useEffect(() => {
    let cancelled = false;
    const canvas = canvasRef.current;
    if (!canvas) return;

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
      return;
    }

    const activePdf = pageItem.externalPdfBytes ? externalDoc : pdfDoc;
    if (!activePdf) return;

    (async () => {
      try {
        const page = await activePdf.getPage(pageItem.sourceIndex + 1);
        if (cancelled) return;
        const viewport = page.getViewport({
          scale: 0.22,
          rotation: (page.rotate + pageItem.rotation) % 360,
        });
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        canvas.width = Math.max(1, Math.floor(viewport.width * dpr));
        canvas.height = Math.max(1, Math.floor(viewport.height * dpr));
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
        await page.render({ canvasContext: ctx, viewport }).promise;
      } catch {
        // Ignore cancelled/destroyed document race
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [pdfDoc, externalDoc, pageItem.sourceIndex, pageItem.rotation, pageItem.externalPdfBytes]);

  return (
    <canvas
      ref={canvasRef}
      data-testid="pdf-thumb-canvas"
      className="w-full aspect-[595/842] rounded-xs bg-white border border-black/10 block object-contain pointer-events-none"
    />
  );
}

function PdfPageView({
  pdfDoc,
  pageItem,
  pageNumber,
  zoom,
  tool,
  color,
  searchQuery,
  annotations,
  selectedAnnotId,
  onSelectAnnotation,
  onAddAnnotation,
  onUpdateAnnotation,
  onMoveAnnotation,
  onResizeAnnotation,
  onDeleteAnnotation,
  onTextExtracted,
}: PdfPageCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const overlayRef = useRef<HTMLDivElement>(null);
  const [dims, setDims] = useState({ width: 595 * zoom, height: 842 * zoom });
  const [textSpans, setTextSpans] = useState<TextSpanItem[]>([]);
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
  const [externalDoc, setExternalDoc] = useState<pdfjsLib.PDFDocumentProxy | null>(null);

  useEffect(() => {
    let active = true;
    if (!pageItem.externalPdfBytes) {
      setExternalDoc(null);
      return;
    }
    const loading = pdfjsLib.getDocument({ data: new Uint8Array(pageItem.externalPdfBytes) });
    loading.promise
      .then((d) => {
        if (active) setExternalDoc(d);
      })
      .catch(() => {});
    return () => {
      active = false;
      loading.destroy().catch(() => {});
    };
  }, [pageItem.externalPdfBytes]);

  useEffect(() => {
    let cancelled = false;
    const canvas = canvasRef.current;
    if (!canvas) return;

    if (pageItem.sourceIndex === -1) {
      const w = Math.round(595 * zoom);
      const h = Math.round(842 * zoom);
      const dpr = window.devicePixelRatio || 1;
      canvas.width = w * dpr;
      canvas.height = h * dpr;
      const ctx = canvas.getContext('2d');
      if (ctx) {
        ctx.scale(dpr, dpr);
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, w, h);
      }
      setDims({ width: w, height: h });
      setTextSpans([]);
      onTextExtracted?.(pageItem.id, '');
      return;
    }

    const activePdf = pageItem.externalPdfBytes ? externalDoc : pdfDoc;
    if (!activePdf) return;

    (async () => {
      try {
        const page = await activePdf.getPage(pageItem.sourceIndex + 1);
        if (cancelled) return;
        const viewport = page.getViewport({
          scale: zoom,
          rotation: (page.rotate + pageItem.rotation) % 360,
        });
        const dpr = window.devicePixelRatio || 1;
        canvas.width = Math.floor(viewport.width * dpr);
        canvas.height = Math.floor(viewport.height * dpr);
        setDims({ width: viewport.width, height: viewport.height });
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
        await page.render({ canvasContext: ctx, viewport }).promise;

        // Extract selectable text layer & full-text search index
        const textContent = await page.getTextContent();
        if (cancelled) return;
        const spans: TextSpanItem[] = [];
        const parts: string[] = [];
        for (const rawItem of textContent.items) {
          if (!('str' in rawItem) || !rawItem.str) continue;
          parts.push(rawItem.str);
          const tx = pdfjsLib.Util.transform(viewport.transform, rawItem.transform);
          const fontHeight = Math.hypot(tx[2], tx[3]) || 12 * zoom;
          spans.push({
            str: rawItem.str,
            left: tx[4],
            top: tx[5] - fontHeight,
            fontSize: fontHeight,
            width: Math.max(8, (rawItem.width ?? 0) * zoom),
          });
        }
        setTextSpans(spans);
        onTextExtracted?.(pageItem.id, parts.join(' '));
      } catch {
        // Ignore cancelled render tasks
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [
    pdfDoc,
    externalDoc,
    pageItem.id,
    pageItem.sourceIndex,
    pageItem.rotation,
    pageItem.externalPdfBytes,
    zoom,
    onTextExtracted,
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
    } else if (tool === 'highlight' || tool === 'whiteout') {
      setBoxDraft({ x0: pt.x, y0: pt.y, x1: pt.x, y1: pt.y });
    }
  };

  const handlePointerMove = (e: React.PointerEvent) => {
    if (tool === 'draw' && drawingPoints.length > 0) {
      setDrawingPoints((prev) => [...prev, toNorm(e.clientX, e.clientY)]);
    } else if ((tool === 'highlight' || tool === 'whiteout') && boxDraft) {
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
    if ((tool === 'highlight' || tool === 'whiteout') && boxDraft) {
      const x = Math.min(boxDraft.x0, boxDraft.x1);
      const y = Math.min(boxDraft.y0, boxDraft.y1);
      const w = Math.abs(boxDraft.x1 - boxDraft.x0);
      const h = Math.abs(boxDraft.y1 - boxDraft.y0);
      if (w > 0.01 && h > 0.005) {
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
    setDrawingPoints([]);
    setBoxDraft(null);
  };

  const lowerQuery = searchQuery.trim().toLowerCase();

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
    <div className="flex flex-col items-center gap-1.5" data-pdf-page-id={pageItem.id}>
      <div
        ref={overlayRef}
        onPointerDown={handlePointerDown}
        onPointerMove={handlePointerMove}
        onPointerUp={handlePointerUp}
        style={{ width: dims.width, height: dims.height }}
        className={`relative bg-white shadow-sm border border-black/15 overflow-hidden ${
          tool === 'select' ? 'select-text' : 'touch-none select-none'
        } ${
          tool === 'draw' || tool === 'highlight' || tool === 'whiteout'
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

        {/* Selectable & searchable PDF text layer */}
        <div
          className={`absolute inset-0 overflow-hidden ${
            tool === 'select' ? 'pointer-events-auto' : 'pointer-events-none'
          }`}
        >
          {textSpans.map((sp, i) => {
            const matched = lowerQuery.length > 0 && sp.str.toLowerCase().includes(lowerQuery);
            return (
              <span
                key={i}
                style={{
                  position: 'absolute',
                  left: sp.left,
                  top: sp.top,
                  fontSize: sp.fontSize,
                  lineHeight: 1,
                  whiteSpace: 'pre',
                  color: 'transparent',
                  backgroundColor: matched ? 'rgba(250, 204, 21, 0.45)' : 'transparent',
                  borderRadius: matched ? '2px' : undefined,
                }}
              >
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
              fill={tool === 'whiteout' ? '#FFFFFF' : color === '#18181B' ? '#FACC15' : color}
              fillOpacity={tool === 'whiteout' ? 0.92 : 0.35}
              stroke={tool === 'whiteout' ? '#1D4ED8' : undefined}
              strokeWidth={tool === 'whiteout' ? 0.25 : 0}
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
      </div>
      <span className="text-[11px] text-[var(--text-secondary)] tabular-nums">
        페이지 {pageNumber}
        {pageItem.rotation % 360 !== 0 ? ` · ${pageItem.rotation}° 회전` : ''}
      </span>
    </div>
  );
}

export function PdfEditor({
  docId,
  docName,
  model,
  onChange,
  findOpen,
  onFindOpenChange,
}: PdfEditorProps) {
  const history = useUndoHistory(model, onChange, docId);
  const [pdfDoc, setPdfDoc] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [activePageId, setActivePageId] = useState<string>(model.pages[0]?.id ?? '');
  const [tool, setTool] = useState<PdfTool>('select');
  const [color, setColor] = useState('#DC2626');
  const [zoom, setZoom] = useState(1.0);
  const [searchQuery, setSearchQuery] = useState('');
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);
  const [pageTexts, setPageTexts] = useState<Record<string, string>>({});
  const [selectedAnnotId, setSelectedAnnotId] = useState<string | null>(null);
  const [signatureModalOpen, setSignatureModalOpen] = useState(false);
  const [sigTab, setSigTab] = useState<'draw' | 'upload'>('draw');
  const [sigInkColor, setSigInkColor] = useState('#18181B');
  const [sigHasStroke, setSigHasStroke] = useState(false);
  const [sigUploadedUrl, setSigUploadedUrl] = useState<string | null>(null);
  const [extractModalOpen, setExtractModalOpen] = useState(false);
  const [extractSpec, setExtractSpec] = useState('1');
  const [extractError, setExtractError] = useState<string | null>(null);
  const [extractBusy, setExtractBusy] = useState(false);

  const sigCanvasRef = useRef<HTMLCanvasElement>(null);
  const sigDrawingRef = useRef(false);
  const mergeInputRef = useRef<HTMLInputElement>(null);
  const scrollerRef = useRef<HTMLDivElement>(null);
  const pinchRef = useRef<{ dist: number; startZoom: number } | null>(null);

  useEffect(() => {
    let cancelled = false;
    const task = pdfjsLib.getDocument({ data: new Uint8Array(model.sourceBytes) });
    task.promise
      .then((loaded) => {
        if (!cancelled) setPdfDoc(loaded);
      })
      .catch(() => {});
    return () => {
      cancelled = true;
      task.destroy().catch(() => {});
    };
  }, [model.sourceBytes]);

  useEffect(() => {
    if (!model.pages.some((p) => p.id === activePageId) && model.pages[0]) {
      setActivePageId(model.pages[0].id);
    }
  }, [model.pages, activePageId]);

  const matchedPageIds = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return [];
    return model.pages
      .filter((p) => (pageTexts[p.id] ?? '').toLowerCase().includes(q))
      .map((p) => p.id);
  }, [model.pages, pageTexts, searchQuery]);

  const jumpToPageId = (pageId: string) => {
    setActivePageId(pageId);
    const el = scrollerRef.current?.querySelector(`[data-pdf-page-id="${pageId}"]`);
    el?.scrollIntoView({ behavior: 'smooth', block: 'center' });
  };

  useEffect(() => {
    setActiveMatchIdx(0);
    if (matchedPageIds[0]) jumpToPageId(matchedPageIds[0]);
  }, [searchQuery, matchedPageIds.length]);

  const activeIdx = Math.max(
    0,
    model.pages.findIndex((p) => p.id === activePageId),
  );

  useEffect(() => {
    if (!selectedAnnotId || signatureModalOpen || extractModalOpen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Delete' && e.key !== 'Backspace') return;
      const tag = (e.target as HTMLElement | null)?.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
      e.preventDefault();
      history.push({
        ...model,
        annotations: model.annotations.filter((a) => a.id !== selectedAnnotId),
      });
      setSelectedAnnotId(null);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [selectedAnnotId, signatureModalOpen, extractModalOpen, model, history]);

  const insertSignatureAnnotation = (dataUrl: string) => {
    const targetPage = model.pages[activeIdx]?.id ?? model.pages[0]?.id;
    if (!targetPage) return;
    const id = `annot-sig-${Date.now().toString(36)}`;
    history.push({
      ...model,
      annotations: [
        ...model.annotations,
        {
          id,
          pageId: targetPage,
          type: 'signature',
          x: 0.68,
          y: 0.8,
          w: 0.24,
          h: 0.1,
          color: sigInkColor,
          imageDataUrl: dataUrl,
        },
      ],
    });
    setTool('select');
    setSelectedAnnotId(id);
    setSignatureModalOpen(false);
    setSigHasStroke(false);
    setSigUploadedUrl(null);
  };

  const clearSignatureCanvas = () => {
    const canvas = sigCanvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    ctx?.clearRect(0, 0, canvas.width, canvas.height);
    setSigHasStroke(false);
  };

  const handleExtractPages = async () => {
    try {
      setExtractBusy(true);
      setExtractError(null);
      const pageNums = parsePageSpec(extractSpec, model.pages.length);
      const fullBytes = await serializePdf(model);
      const extracted = await splitPdfBytes(fullBytes, pageNums);
      const stem = (docName ?? 'document').replace(/\.[^.]+$/, '');
      await saveBytesToDisk(`${stem}-pages.pdf`, extracted, {
        forceSaveAs: true,
        mimeType: 'application/pdf',
      });
      setExtractModalOpen(false);
    } catch (err) {
      if ((err as Error).name !== 'AbortError') {
        setExtractError((err as Error).message || '페이지 추출에 실패했습니다.');
      }
    } finally {
      setExtractBusy(false);
    }
  };

  const rotateActivePage = () => {
    history.push({
      ...model,
      pages: model.pages.map((p, idx) =>
        idx === activeIdx ? { ...p, rotation: (p.rotation + 90) % 360 } : p,
      ),
    });
  };

  const moveActivePage = (dir: -1 | 1) => {
    const target = activeIdx + dir;
    if (target < 0 || target >= model.pages.length) return;
    const nextPages = [...model.pages];
    const [moved] = nextPages.splice(activeIdx, 1);
    nextPages.splice(target, 0, moved);
    history.push({ ...model, pages: nextPages });
  };

  const insertBlankPage = () => {
    const newPage: PdfPageItem = {
      id: `pdf-blank-${Date.now().toString(36)}`,
      sourceIndex: -1,
      rotation: 0,
    };
    const nextPages = [
      ...model.pages.slice(0, activeIdx + 1),
      newPage,
      ...model.pages.slice(activeIdx + 1),
    ];
    history.push({ ...model, pages: nextPages });
    setActivePageId(newPage.id);
  };

  const deleteActivePage = () => {
    if (model.pages.length <= 1) return;
    const removedId = model.pages[activeIdx]?.id;
    const nextPages = model.pages.filter((_, idx) => idx !== activeIdx);
    history.push({
      ...model,
      pages: nextPages,
      annotations: model.annotations.filter((a) => a.pageId !== removedId),
    });
  };

  const handleMergePdf = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const bytes = new Uint8Array(await file.arrayBuffer());
    const extPdf = await PDFDocument.load(bytes, { ignoreEncryption: true });
    const count = extPdf.getPageCount();
    const appended: PdfPageItem[] = Array.from({ length: count }, (_, idx) => ({
      id: `pdf-merged-${Date.now().toString(36)}-${idx}`,
      sourceIndex: idx,
      rotation: 0,
      externalPdfBytes: bytes,
    }));
    history.push({ ...model, pages: [...model.pages, ...appended] });
    e.target.value = '';
  };

  return (
    <div className="flex flex-col h-full min-h-0 relative">
      <FindBar
        open={findOpen}
        onClose={() => {
          onFindOpenChange(false);
          setSearchQuery('');
        }}
        query={searchQuery}
        onQueryChange={setSearchQuery}
        matchCount={matchedPageIds.length}
        activeMatchIndex={activeMatchIdx}
        onPrev={() => {
          if (matchedPageIds.length === 0) return;
          const next = (activeMatchIdx - 1 + matchedPageIds.length) % matchedPageIds.length;
          setActiveMatchIdx(next);
          jumpToPageId(matchedPageIds[next]);
        }}
        onNext={() => {
          if (matchedPageIds.length === 0) return;
          const next = (activeMatchIdx + 1) % matchedPageIds.length;
          setActiveMatchIdx(next);
          jumpToPageId(matchedPageIds[next]);
        }}
      />

      {/* PDF Toolbar */}
      <div className="editor-subbar flex items-center gap-1.5 px-3 py-1.5 border-b border-[var(--border)] bg-[var(--surface)] overflow-x-auto shrink-0">
        <button
          type="button"
          onClick={history.undo}
          disabled={!history.canUndo}
          className="toolbar-icon-btn disabled:opacity-35"
          title="실행 취소 (Cmd/Ctrl+Z)"
          aria-label="실행 취소"
        >
          <Undo2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={history.redo}
          disabled={!history.canRedo}
          className="toolbar-icon-btn disabled:opacity-35"
          title="다시 실행 (Cmd/Ctrl+Shift+Z)"
          aria-label="다시 실행"
        >
          <Redo2 className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        <div className="inline-flex rounded-md border border-[var(--border)] bg-[var(--surface-muted)] p-0.5 shrink-0">
          <button
            type="button"
            onClick={() => setTool('select')}
            className={`toolbar-seg ${tool === 'select' ? 'active' : ''}`}
            title="텍스트 선택 / 열람"
          >
            <MousePointer2 className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">선택</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('text')}
            className={`toolbar-seg ${tool === 'text' ? 'active' : ''}`}
            title="텍스트 추가"
          >
            <Type className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">텍스트</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('whiteout')}
            className={`toolbar-seg ${tool === 'whiteout' ? 'active' : ''}`}
            title="기존 내용 지우기 / 덮어쓰기"
          >
            <Eraser className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">덮어쓰기</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('highlight')}
            className={`toolbar-seg ${tool === 'highlight' ? 'active' : ''}`}
            title="형광펜"
          >
            <Highlighter className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">형광펜</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('draw')}
            className={`toolbar-seg ${tool === 'draw' ? 'active' : ''}`}
            title="펜 그리기"
          >
            <PenTool className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">펜</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('note')}
            className={`toolbar-seg ${tool === 'note' ? 'active' : ''}`}
            title="메모 추가"
          >
            <StickyNote className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">메모</span>
          </button>
        </div>

        <div className="flex items-center gap-1 px-1 shrink-0">
          {ANNOT_COLORS.map((hex) => (
            <button
              key={hex}
              type="button"
              onClick={() => setColor(hex)}
              className={`w-4 h-4 rounded-full border ${
                color === hex ? 'ring-2 ring-[var(--accent)] border-white' : 'border-black/20'
              }`}
              style={{ backgroundColor: hex }}
              title={`주석 색상 ${hex}`}
            />
          ))}
        </div>

        <div className="toolbar-divider" />

        <button
          type="button"
          data-testid="pdf-signature-btn"
          onClick={() => {
            setSigHasStroke(false);
            setSigUploadedUrl(null);
            setSignatureModalOpen(true);
          }}
          className="toolbar-btn"
          title="손글씨 서명 또는 도장 이미지 삽입"
        >
          <Stamp className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">서명/도장</span>
        </button>

        <div className="toolbar-divider" />

        <button type="button" onClick={rotateActivePage} className="toolbar-icon-btn" title="90° 회전">
          <RotateCw className="w-4 h-4" />
        </button>
        <button type="button" onClick={insertBlankPage} className="toolbar-btn" title="빈 페이지 삽입">
          <FilePlus2 className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">빈 페이지</span>
        </button>
        <button
          type="button"
          onClick={() => mergeInputRef.current?.click()}
          className="toolbar-btn"
          title="다른 PDF 병합"
        >
          <FileInput className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">PDF 병합</span>
        </button>
        <button
          type="button"
          data-testid="pdf-extract-btn"
          onClick={() => {
            setExtractSpec(String(activeIdx + 1));
            setExtractError(null);
            setExtractModalOpen(true);
          }}
          className="toolbar-btn"
          title="원하는 페이지 범위만 새 PDF로 추출"
        >
          <Scissors className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">페이지 추출</span>
        </button>
        <input
          ref={mergeInputRef}
          type="file"
          accept=".pdf,application/pdf"
          className="hidden"
          onChange={handleMergePdf}
        />
        <button
          type="button"
          onClick={deleteActivePage}
          disabled={model.pages.length <= 1}
          className="toolbar-icon-btn text-rose-600 disabled:opacity-35"
          title="현재 페이지 삭제"
        >
          <Trash2 className="w-4 h-4" />
        </button>

        <div className="flex-1" />

        <button
          type="button"
          onClick={() => onFindOpenChange(!findOpen)}
          className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
          title="본문 검색 (Cmd/Ctrl+F)"
          aria-label="본문 검색"
        >
          <Search className="w-4 h-4" />
        </button>

        <div className="flex items-center gap-1 shrink-0 tabular-nums">
          <button
            type="button"
            onClick={() => setZoom((z) => Math.max(0.5, Math.round((z - 0.15) * 100) / 100))}
            className="toolbar-icon-btn"
            title="축소"
          >
            <ZoomOut className="w-4 h-4" />
          </button>
          <span className="text-xs font-mono w-11 text-center">{Math.round(zoom * 100)}%</span>
          <button
            type="button"
            onClick={() => setZoom((z) => Math.min(2.0, Math.round((z + 0.15) * 100) / 100))}
            className="toolbar-icon-btn"
            title="확대"
          >
            <ZoomIn className="w-4 h-4" />
          </button>
        </div>
      </div>

      {/* Body: Page List + Viewer */}
      <div className="flex-1 min-h-0 flex flex-col-reverse md:flex-row overflow-hidden bg-[var(--canvas)]">
        {/* Page Manager Sidebar */}
        <aside className="md:w-44 border-t md:border-t-0 md:border-r border-[var(--border)] bg-[var(--surface)] p-2 flex md:flex-col gap-1.5 overflow-x-auto md:overflow-y-auto shrink-0">
          {model.pages.map((p, idx) => {
            const active = p.id === activePageId;
            const annotCount = model.annotations.filter((a) => a.pageId === p.id).length;
            const isSearchHit = matchedPageIds.includes(p.id);
            return (
              <div
                key={p.id}
                onClick={() => jumpToPageId(p.id)}
                className={`cursor-pointer rounded-md p-2 border text-xs flex flex-col gap-1.5 w-28 md:w-full shrink-0 ${
                  active
                    ? 'border-[var(--accent)] bg-blue-50/70 dark:bg-blue-950/30 text-[var(--accent)] font-semibold'
                    : isSearchHit
                      ? 'border-amber-400 bg-amber-50/70 dark:bg-amber-950/30 text-[var(--text-primary)]'
                      : 'border-[var(--border)] text-[var(--text-primary)] hover:bg-[var(--surface-muted)]'
                }`}
              >
                <PdfPageThumbnail pdfDoc={pdfDoc} pageItem={p} />
                <div className="flex items-center justify-between gap-1">
                  <span className="tabular-nums truncate">
                    {idx + 1}쪽{annotCount > 0 ? ` · 주석 ${annotCount}` : ''}
                  </span>
                  {active && (
                    <span className="hidden md:inline-flex items-center gap-0.5 shrink-0">
                      <button
                        type="button"
                        disabled={idx === 0}
                        onClick={(e) => {
                          e.stopPropagation();
                          moveActivePage(-1);
                        }}
                        className="p-0.5 disabled:opacity-30"
                        title="위로 이동"
                      >
                        <ArrowUp className="w-3 h-3" />
                      </button>
                      <button
                        type="button"
                        disabled={idx === model.pages.length - 1}
                        onClick={(e) => {
                          e.stopPropagation();
                          moveActivePage(1);
                        }}
                        className="p-0.5 disabled:opacity-30"
                        title="아래로 이동"
                      >
                        <ArrowDown className="w-3 h-3" />
                      </button>
                    </span>
                  )}
                </div>
              </div>
            );
          })}
        </aside>

        {/* Scrollable PDF Pages */}
        <div
          ref={scrollerRef}
          onTouchStart={(e) => {
            if (e.touches.length === 2) {
              pinchRef.current = {
                dist: Math.hypot(
                  e.touches[0].clientX - e.touches[1].clientX,
                  e.touches[0].clientY - e.touches[1].clientY,
                ),
                startZoom: zoom,
              };
            }
          }}
          onTouchMove={(e) => {
            if (e.touches.length === 2 && pinchRef.current && pinchRef.current.dist > 0) {
              const dist = Math.hypot(
                e.touches[0].clientX - e.touches[1].clientX,
                e.touches[0].clientY - e.touches[1].clientY,
              );
              const next = Math.max(
                0.5,
                Math.min(
                  2.0,
                  Math.round((pinchRef.current.startZoom * (dist / pinchRef.current.dist)) * 100) /
                    100,
                ),
              );
              setZoom(next);
            }
          }}
          onTouchEnd={(e) => {
            if (e.touches.length < 2) pinchRef.current = null;
          }}
          onTouchCancel={() => {
            pinchRef.current = null;
          }}
          className="flex-1 min-h-0 overflow-auto p-4 sm:p-8 flex flex-col items-center gap-6"
        >
          {model.pages.map((pageItem, idx) => (
            <div key={pageItem.id} onClick={() => setActivePageId(pageItem.id)}>
              <PdfPageView
                pdfDoc={pdfDoc}
                pageItem={pageItem}
                pageNumber={idx + 1}
                zoom={zoom}
                tool={tool}
                color={color}
                searchQuery={searchQuery}
                annotations={model.annotations.filter((a) => a.pageId === pageItem.id)}
                selectedAnnotId={selectedAnnotId}
                onSelectAnnotation={setSelectedAnnotId}
                onAddAnnotation={(annot) => {
                  history.push({ ...model, annotations: [...model.annotations, annot] });
                  setSelectedAnnotId(annot.id);
                }}
                onUpdateAnnotation={(id, patch) =>
                  onChange({
                    ...model,
                    annotations: model.annotations.map((a) =>
                      a.id === id ? { ...a, ...patch } : a,
                    ),
                  })
                }
                onMoveAnnotation={(id, x, y) =>
                  history.push({
                    ...model,
                    annotations: model.annotations.map((a) =>
                      a.id === id ? { ...a, x, y } : a,
                    ),
                  })
                }
                onResizeAnnotation={(id, w, h) =>
                  history.push({
                    ...model,
                    annotations: model.annotations.map((a) =>
                      a.id === id ? { ...a, w, h } : a,
                    ),
                  })
                }
                onDeleteAnnotation={(id) => {
                  history.push({
                    ...model,
                    annotations: model.annotations.filter((a) => a.id !== id),
                  });
                  if (selectedAnnotId === id) setSelectedAnnotId(null);
                }}
                onTextExtracted={(pageId, fullText) =>
                  setPageTexts((prev) =>
                    prev[pageId] === fullText ? prev : { ...prev, [pageId]: fullText },
                  )
                }
              />
            </div>
          ))}
        </div>
      </div>
      {/* Signature & Stamp Modal */}
      {signatureModalOpen && (
        <div
          role="dialog"
          aria-label="서명 및 도장 삽입"
          className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4"
          onClick={() => setSignatureModalOpen(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-md rounded-xl border border-[var(--border)] bg-[var(--surface)] shadow-xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-4 py-3 border-b border-[var(--border)]">
              <div className="flex items-center gap-2">
                <Stamp className="w-4 h-4 text-[var(--accent)]" />
                <h2 className="text-sm font-semibold">서명 / 도장 삽입 ({activeIdx + 1}쪽)</h2>
              </div>
              <button
                type="button"
                onClick={() => setSignatureModalOpen(false)}
                className="toolbar-icon-btn"
                aria-label="닫기"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex border-b border-[var(--border)] text-xs font-medium">
              <button
                type="button"
                onClick={() => setSigTab('draw')}
                className={`flex-1 py-2 border-b-2 transition-colors ${
                  sigTab === 'draw'
                    ? 'border-[var(--accent)] text-[var(--accent)]'
                    : 'border-transparent text-[var(--text-secondary)]'
                }`}
              >
                직접 서명 그리기
              </button>
              <button
                type="button"
                onClick={() => setSigTab('upload')}
                className={`flex-1 py-2 border-b-2 transition-colors ${
                  sigTab === 'upload'
                    ? 'border-[var(--accent)] text-[var(--accent)]'
                    : 'border-transparent text-[var(--text-secondary)]'
                }`}
              >
                도장/이미지 업로드
              </button>
            </div>

            <div className="p-4 space-y-3">
              {sigTab === 'draw' ? (
                <>
                  <div className="flex items-center justify-between text-xs">
                    <div className="flex items-center gap-1.5">
                      <span className="text-[var(--text-secondary)]">펜 색</span>
                      {SIG_INK_COLORS.map((hex) => (
                        <button
                          key={hex}
                          type="button"
                          onClick={() => setSigInkColor(hex)}
                          className={`w-4 h-4 rounded-full border ${
                            sigInkColor === hex
                              ? 'ring-2 ring-[var(--accent)] border-white'
                              : 'border-black/20'
                          }`}
                          style={{ backgroundColor: hex }}
                          aria-label={`서명 잉크 ${hex}`}
                        />
                      ))}
                    </div>
                    <button
                      type="button"
                      onClick={clearSignatureCanvas}
                      className="text-[var(--text-secondary)] hover:text-[var(--text-primary)] underline"
                    >
                      지우기
                    </button>
                  </div>
                  <div className="rounded-lg border border-dashed border-[var(--border)] bg-white overflow-hidden">
                    <canvas
                      ref={sigCanvasRef}
                      width={400}
                      height={160}
                      onPointerDown={(e) => {
                        const canvas = sigCanvasRef.current;
                        if (!canvas) return;
                        const rect = canvas.getBoundingClientRect();
                        const ctx = canvas.getContext('2d');
                        if (!ctx) return;
                        (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
                        sigDrawingRef.current = true;
                        ctx.beginPath();
                        ctx.strokeStyle = sigInkColor;
                        ctx.lineWidth = 3;
                        ctx.lineCap = 'round';
                        ctx.lineJoin = 'round';
                        ctx.moveTo(
                          ((e.clientX - rect.left) / rect.width) * canvas.width,
                          ((e.clientY - rect.top) / rect.height) * canvas.height,
                        );
                        setSigHasStroke(true);
                      }}
                      onPointerMove={(e) => {
                        if (!sigDrawingRef.current) return;
                        const canvas = sigCanvasRef.current;
                        if (!canvas) return;
                        const rect = canvas.getBoundingClientRect();
                        const ctx = canvas.getContext('2d');
                        if (!ctx) return;
                        ctx.lineTo(
                          ((e.clientX - rect.left) / rect.width) * canvas.width,
                          ((e.clientY - rect.top) / rect.height) * canvas.height,
                        );
                        ctx.stroke();
                      }}
                      onPointerUp={() => {
                        sigDrawingRef.current = false;
                      }}
                      className="w-full h-40 touch-none cursor-crosshair block"
                    />
                  </div>
                  <div className="flex justify-end gap-2">
                    <button
                      type="button"
                      onClick={() => setSignatureModalOpen(false)}
                      className="toolbar-btn"
                    >
                      취소
                    </button>
                    <button
                      type="button"
                      disabled={!sigHasStroke}
                      onClick={() => {
                        const url = sigCanvasRef.current?.toDataURL('image/png');
                        if (url) insertSignatureAnnotation(url);
                      }}
                      className="px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white disabled:opacity-40 hover:opacity-90"
                    >
                      서명 삽입
                    </button>
                  </div>
                </>
              ) : (
                <>
                  <label className="flex flex-col items-center justify-center gap-2 p-5 rounded-lg border border-dashed border-[var(--border)] bg-[var(--surface-muted)] cursor-pointer hover:border-[var(--accent)] transition-colors">
                    <Upload className="w-5 h-5 text-[var(--text-secondary)]" />
                    <span className="text-xs text-[var(--text-secondary)]">
                      PNG 또는 JPEG 서명/도장 이미지를 선택하세요
                    </span>
                    <input
                      type="file"
                      accept="image/png,image/jpeg"
                      className="hidden"
                      onChange={(e) => {
                        const file = e.target.files?.[0];
                        if (!file) return;
                        const reader = new FileReader();
                        reader.onload = () => {
                          if (typeof reader.result === 'string') {
                            setSigUploadedUrl(reader.result);
                          }
                        };
                        reader.readAsDataURL(file);
                        e.target.value = '';
                      }}
                    />
                  </label>
                  {sigUploadedUrl && (
                    <div className="h-28 rounded-lg border border-[var(--border)] bg-white flex items-center justify-center p-2">
                      <img
                        src={sigUploadedUrl}
                        alt="업로드된 서명 미리보기"
                        className="max-h-full max-w-full object-contain"
                      />
                    </div>
                  )}
                  <div className="flex justify-end gap-2">
                    <button
                      type="button"
                      onClick={() => setSignatureModalOpen(false)}
                      className="toolbar-btn"
                    >
                      취소
                    </button>
                    <button
                      type="button"
                      disabled={!sigUploadedUrl}
                      onClick={() => {
                        if (sigUploadedUrl) insertSignatureAnnotation(sigUploadedUrl);
                      }}
                      className="px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white disabled:opacity-40 hover:opacity-90"
                    >
                      이미지 삽입
                    </button>
                  </div>
                </>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Extract Pages Modal */}
      {extractModalOpen && (
        <div
          role="dialog"
          aria-label="페이지 추출"
          className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4"
          onClick={() => setExtractModalOpen(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-sm rounded-xl border border-[var(--border)] bg-[var(--surface)] shadow-xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-4 py-3 border-b border-[var(--border)]">
              <div className="flex items-center gap-2">
                <Scissors className="w-4 h-4 text-[var(--accent)]" />
                <h2 className="text-sm font-semibold">페이지 추출 (전체 {model.pages.length}쪽)</h2>
              </div>
              <button
                type="button"
                onClick={() => setExtractModalOpen(false)}
                className="toolbar-icon-btn"
                aria-label="닫기"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3">
              <div>
                <label className="block text-xs font-medium mb-1">추출할 페이지 범위</label>
                <input
                  type="text"
                  value={extractSpec}
                  onChange={(e) => setExtractSpec(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') void handleExtractPages();
                  }}
                  placeholder="예: 1-2, 4"
                  className="w-full h-8 px-2.5 text-sm font-mono rounded-md border border-[var(--border)] bg-[var(--surface-muted)] outline-none focus:border-[var(--accent)]"
                />
                <p className="text-[11px] text-[var(--text-secondary)] mt-1">
                  현재 주석과 회전 상태를 반영한 새 PDF 파일로 저장합니다.
                </p>
              </div>
              {extractError && (
                <p className="text-xs text-rose-600 font-medium">{extractError}</p>
              )}
              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setExtractModalOpen(false)}
                  className="toolbar-btn"
                >
                  취소
                </button>
                <button
                  type="button"
                  disabled={extractBusy}
                  onClick={() => void handleExtractPages()}
                  className="px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white disabled:opacity-40 hover:opacity-90"
                >
                  {extractBusy ? '추출 중…' : '추출 저장'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
