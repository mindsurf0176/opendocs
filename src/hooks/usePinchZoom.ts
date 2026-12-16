import { useEffect, useRef } from 'react';

interface UsePinchZoomOptions {
  scrollerRef: React.RefObject<HTMLDivElement | null>;
  contentRef: React.RefObject<HTMLDivElement | null>;
  enabled?: boolean;
  currentZoom: number;
  minZoom: number;
  maxZoom: number;
  onCommitZoom: (nextZoom: number) => void;
}

interface PinchState {
  startDist: number;
  startZoom: number;
  lastZoom: number;
  /** Pinch midpoint relative to scroller's viewport top-left. */
  midX: number;
  midY: number;
  /** Pinch midpoint inside contentRef's coordinate space (including scroll offset). */
  originX: number;
  originY: number;
}

/**
 * Smooth 2-finger pinch-to-zoom for scrollable document viewers.
 * Prevents native WebView page zoom, previews with GPU CSS scale during touchmove,
 * and commits the final zoom + anchored scroll offset on touchend.
 */
export function usePinchZoom({
  scrollerRef,
  contentRef,
  currentZoom,
  enabled = true,
  minZoom,
  maxZoom,
  onCommitZoom,
}: UsePinchZoomOptions): void {
  const stateRef = useRef<PinchState | null>(null);
  const rafRef = useRef<number | null>(null);
  const latestRef = useRef({ currentZoom, minZoom, maxZoom, onCommitZoom });
  latestRef.current = { currentZoom, minZoom, maxZoom, onCommitZoom };

  useEffect(() => {
    const scroller = scrollerRef.current;
    if (!enabled || !scroller) return;

    const getTouchMetrics = (t1: Touch, t2: Touch) => {
      const dist = Math.hypot(t1.clientX - t2.clientX, t1.clientY - t2.clientY);
      const rect = scroller.getBoundingClientRect();
      const midX = (t1.clientX + t2.clientX) / 2 - rect.left;
      const midY = (t1.clientY + t2.clientY) / 2 - rect.top;
      return { dist, midX, midY };
    };

    const clearPreviewTransform = () => {
      if (rafRef.current !== null) {
        cancelAnimationFrame(rafRef.current);
        rafRef.current = null;
      }
      const content = contentRef.current;
      if (content) {
        content.style.transform = '';
        content.style.transformOrigin = '';
        content.style.willChange = '';
      }
    };

    const onTouchStart = (e: TouchEvent) => {
      if (e.touches.length === 2) {
        const { dist, midX, midY } = getTouchMetrics(e.touches[0], e.touches[1]);
        if (dist <= 0) return;
        const { currentZoom: zoom } = latestRef.current;
        stateRef.current = {
          startDist: dist,
          startZoom: zoom,
          lastZoom: zoom,
          midX,
          midY,
          originX: scroller.scrollLeft + midX,
          originY: scroller.scrollTop + midY,
        };
      }
    };

    const onTouchMove = (e: TouchEvent) => {
      const st = stateRef.current;
      if (e.touches.length < 2 || !st) return;

      // Prevent iOS WKWebView / mobile browser from zooming the entire app shell.
      if (e.cancelable) e.preventDefault();

      const { dist } = getTouchMetrics(e.touches[0], e.touches[1]);
      if (dist <= 0) return;

      const { minZoom: minZ, maxZoom: maxZ } = latestRef.current;
      const raw = st.startZoom * (dist / st.startDist);
      const nextZoom = Math.max(minZ, Math.min(maxZ, Math.round(raw * 100) / 100));
      st.lastZoom = nextZoom;

      const factor = nextZoom / st.startZoom;
      if (rafRef.current !== null) cancelAnimationFrame(rafRef.current);
      rafRef.current = requestAnimationFrame(() => {
        const content = contentRef.current;
        if (!content || !stateRef.current) return;
        content.style.willChange = 'transform';
        content.style.transformOrigin = `${st.originX}px ${st.originY}px`;
        content.style.transform = `scale(${factor})`;
      });
    };

    const finishPinch = (e: TouchEvent) => {
      if (e.touches.length >= 2) return;
      const st = stateRef.current;
      if (!st) return;
      stateRef.current = null;
      clearPreviewTransform();

      if (Math.abs(st.lastZoom - st.startZoom) < 0.01) return;

      const ratio = st.lastZoom / st.startZoom;
      const targetScrollLeft = Math.max(0, st.originX * ratio - st.midX);
      const targetScrollTop = Math.max(0, st.originY * ratio - st.midY);

      latestRef.current.onCommitZoom(st.lastZoom);
      requestAnimationFrame(() => {
        scroller.scrollLeft = targetScrollLeft;
        scroller.scrollTop = targetScrollTop;
      });
    };

    scroller.addEventListener('touchstart', onTouchStart, { passive: true });
    scroller.addEventListener('touchmove', onTouchMove, { passive: false });
    scroller.addEventListener('touchend', finishPinch, { passive: true });
    scroller.addEventListener('touchcancel', finishPinch, { passive: true });

    return () => {
      clearPreviewTransform();
      scroller.removeEventListener('touchstart', onTouchStart);
      scroller.removeEventListener('touchmove', onTouchMove);
      scroller.removeEventListener('touchend', finishPinch);
      scroller.removeEventListener('touchcancel', finishPinch);
    };
  }, [scrollerRef, contentRef, enabled]);
}
