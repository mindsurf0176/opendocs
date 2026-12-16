import { useCallback, useLayoutEffect, useMemo, useRef, useState, type PointerEvent, type RefObject } from 'react';
import { markInRegion, type ComparedPage, type EditRegion } from '../platform/layoutComparison';

type CanvasEvent = PointerEvent<HTMLCanvasElement>;
type Point = { x: number; y: number };
type Reviewed = { boxes: EditRegion[]; outside: number };

export function point(event: CanvasEvent): Point {
  const canvas = event.currentTarget;
  const rect = canvas.getBoundingClientRect();
  // object-fit: contain can leave padding on both sides of the paper.
  const scale = Math.min(rect.width / canvas.width, rect.height / canvas.height);
  const pixel = (value: number, extent: number, pixels: number) =>
    Math.max(0, Math.min(pixels - 1, Math.floor((value - extent / 2) / scale + pixels / 2)));
  return { x: pixel(event.clientX - rect.left, rect.width, canvas.width),
    y: pixel(event.clientY - rect.top, rect.height, canvas.height) };
}

export function region(a: Point, b: Point): EditRegion {
  return { left: Math.min(a.x, b.x), top: Math.min(a.y, b.y),
    right: Math.max(a.x, b.x), bottom: Math.max(a.y, b.y) };
}

// Keep only the selected rectangles and counts across pages, never a second
// copy of the entire document. A paper change cannot be marked as a text edit.
export function useEditRegions(canvas: RefObject<HTMLCanvasElement | null>, page: ComparedPage | undefined,
  difference: boolean, image: ImageData | undefined, blocked: boolean) {
  const [reviewed, setReviewed] = useState(new Map<number, Reviewed>());
  const [drawing, setDrawing] = useState(false);
  const [draft, setDraft] = useState<EditRegion>();
  const start = useRef<{ id: number; position: Point } | undefined>(undefined);
  const reset = useCallback(() => setReviewed(new Map()), []);
  const canDraw = !!page?.difference && !page.sizeChanged && !!page.changedPixels && difference && !blocked;
  const active = drawing && canDraw;
  const boxes = page && reviewed.get(page.index)?.boxes;
  const painted = useMemo(() => {
    if (!page?.difference || !boxes?.length || !difference) return image;
    const { overlay } = markInRegion(page.difference, boxes);
    return new ImageData(overlay, page.difference.width, page.difference.height);
  }, [boxes, difference, image, page]);

  const cancel = () => {
    start.current = undefined;
    setDraft(undefined);
  };
  useLayoutEffect(() => {
    cancel();
    setDrawing(false);
  }, [page, canDraw]);
  useLayoutEffect(() => {
    const target = canvas.current;
    if (!target || !painted) return;
    if (target.width !== painted.width) target.width = painted.width;
    if (target.height !== painted.height) target.height = painted.height;
    const ctx = target.getContext('2d');
    if (!ctx) return;
    ctx.putImageData(painted, 0, 0);
    if (!difference) return;
    const outline = (box: EditRegion) => {
      ctx.lineWidth = Math.max(2, Math.ceil(target.width / Math.max(1, target.clientWidth)));
      ctx.strokeStyle = '#165bdc';
      ctx.strokeRect(box.left, box.top, box.right - box.left + 1, box.bottom - box.top + 1);
    };
    boxes?.forEach(outline);
    if (draft) outline(draft);
  }, [canvas, painted, boxes, difference, draft, blocked]);

  const choose = (next: EditRegion[]) => {
    if (!page?.difference || !canDraw) return;
    const updated = new Map(reviewed);
    if (!next.length) updated.delete(page.index);
    else {
      const { inside } = markInRegion(page.difference, next);
      updated.set(page.index, { boxes: next, outside: page.changedPixels - inside });
    }
    setReviewed(updated);
    cancel();
    setDrawing(false);
  };
  const add = (box: EditRegion) => choose([...(boxes ?? []), box]);
  const handlers = {
    onPointerDown(event: CanvasEvent) {
      if (!active || event.button !== 0 || !event.isPrimary) return;
      event.currentTarget.setPointerCapture(event.pointerId);
      start.current = { id: event.pointerId, position: point(event) };
    },
    onPointerMove(event: CanvasEvent) {
      if (active && start.current?.id === event.pointerId)
        setDraft(region(start.current.position, point(event)));
    },
    onPointerUp(event: CanvasEvent) {
      if (active && start.current?.id === event.pointerId) add(region(start.current.position, point(event)));
    },
    onLostPointerCapture: cancel,
    onPointerCancel: cancel,
  };
  return { active, canDraw, reviewed, reset, handlers, add,
    toggle: () => { cancel(); setDrawing(!active); },
    undo: () => choose(boxes?.slice(0, -1) ?? []),
  };
}
