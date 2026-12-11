import { useEffect, useState, type RefObject } from 'react';

export interface ElementSize {
  width: number;
  height: number;
}

/** Tracks an element's content dimensions via ResizeObserver (with window resize fallback). */
export function useElementSize(
  ref: RefObject<HTMLElement | null>,
  initial: ElementSize = { width: 0, height: 0 },
): ElementSize {
  const [size, setSize] = useState<ElementSize>(initial);

  useEffect(() => {
    const el = ref.current;
    if (!el) return;

    const updateFromClient = () => {
      if (el.clientWidth > 0 || el.clientHeight > 0) {
        setSize({ width: el.clientWidth, height: el.clientHeight });
      }
    };

    if (typeof ResizeObserver !== 'undefined') {
      const observer = new ResizeObserver(([entry]) => {
        if (!entry) return;
        setSize({
          width: entry.contentRect.width,
          height: entry.contentRect.height,
        });
      });
      observer.observe(el);
      return () => observer.disconnect();
    }

    updateFromClient();
    window.addEventListener('resize', updateFromClient);
    return () => window.removeEventListener('resize', updateFromClient);
  }, [ref]);

  return size;
}
