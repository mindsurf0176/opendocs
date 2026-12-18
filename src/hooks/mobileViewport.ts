import { useEffect, useState } from 'react';

export interface VirtualKeyboardState {
  open: boolean;
  occluded: number;
}

export function useVirtualKeyboard(): VirtualKeyboardState {
  const [state, setState] = useState<VirtualKeyboardState>(() => ({
    open: typeof document !== 'undefined' && document.documentElement.dataset.keyboardOpen === 'true',
    occluded: 0,
  }));

  useEffect(() => {
    const onKeyboard = (event: Event) => {
      const detail = (event as CustomEvent<VirtualKeyboardState>).detail;
      if (detail) setState({ open: Boolean(detail.open), occluded: Number(detail.occluded) || 0 });
    };
    window.addEventListener('opendocs:keyboard', onKeyboard);
    return () => window.removeEventListener('opendocs:keyboard', onKeyboard);
  }, []);

  return state;
}

/** Scroll only the distance needed to expose the caret within the visual viewport. */
export function caretScrollDelta(top: number, bottom: number, visibleTop: number, visibleBottom: number) {
  if (bottom > visibleBottom) return bottom - visibleBottom;
  if (top < visibleTop) return top - visibleTop;
  return 0;
}

function editable(element: Element | null): element is HTMLElement {
  return element instanceof HTMLElement && (
    element.isContentEditable || element.matches('textarea, input:not([type=button]):not([type=checkbox]):not([type=radio])')
  );
}

/** Install once at the app boundary; no editor-specific selection state is changed. */
export function installMobileViewport(root: HTMLElement) {
  const viewport = window.visualViewport;
  if (!viewport) return () => {};
  const previousHeight = root.style.height;
  let app: HTMLElement | null = null;
  let previousMaxHeight = '';
  let frame = 0;
  let disposed = false;
  let padded: HTMLElement | undefined;
  let previousPadding = '';
  let orientationBucket = Math.round((window.innerWidth || 0) / 120);
  let baselineHeight = Math.max(window.innerHeight || 0, viewport.height || 0);
  let lastKeyboardOpen = false;
  let lastOccluded = 0;

  const setKeyboardAttr = (open: boolean, occluded: number) => {
    document.documentElement.dataset.keyboardOpen = open ? 'true' : 'false';
    if (!open) delete document.documentElement.dataset.toolbarExpanded;
    if (open !== lastKeyboardOpen || Math.abs(occluded - lastOccluded) >= 8) {
      lastKeyboardOpen = open;
      lastOccluded = occluded;
      window.dispatchEvent(new CustomEvent('opendocs:keyboard', { detail: { open, occluded } }));
    }
  };
  const restorePadding = () => {
    if (padded) padded.style.paddingBottom = previousPadding;
    padded = undefined;
  };
  const update = () => {
    frame = 0;
    if (disposed) return;
    const widthBucket = Math.round((window.innerWidth || 0) / 120);
    if (widthBucket !== orientationBucket) {
      orientationBucket = widthBucket;
      baselineHeight = Math.max(window.innerHeight || 0, viewport.height || 0);
    } else if (viewport.height >= baselineHeight - 20) {
      baselineHeight = Math.max(window.innerHeight || 0, viewport.height || 0);
    }

    const active = document.activeElement;
    const editing = editable(active) && root.contains(active);
    const scroller = editing ? active.closest<HTMLElement>('[data-layout-scroller]') : null;
    if (padded !== scroller) restorePadding();
    // Keep the user's zoom. Original-source inputs still need caret scrolling
    // at that zoom, while the app dimensions must remain unchanged.
    const zoomed = Math.abs(viewport.scale - 1) > 0.01;
    if (zoomed && !editing) {
      root.style.height = previousHeight;
      if (app) app.style.maxHeight = previousMaxHeight;
      setKeyboardAttr(false, 0);
      return;
    }
    if (zoomed && !active?.matches('[data-testid="layout-live-editor"]')) return;
    const referenceHeight = Math.max(window.innerHeight, baselineHeight);
    const occluded = Math.max(0, referenceHeight - viewport.height - viewport.offsetTop);
    const keyboardOpen = editing && occluded > 80;
    setKeyboardAttr(keyboardOpen, Math.round(occluded));
    if (!zoomed) root.style.height = keyboardOpen ? `${viewport.height}px` : previousHeight;
    // App also declares 100dvh, which can exceed the keyboard-reduced root on iOS.
    const child = root.firstElementChild instanceof HTMLElement ? root.firstElementChild : null;
    if (child !== app) {
      if (app) app.style.maxHeight = previousMaxHeight;
      app = child;
      previousMaxHeight = app?.style.maxHeight ?? '';
    }
    if (app && !zoomed) app.style.maxHeight = keyboardOpen ? '100%' : previousMaxHeight;
    if (!editing || (!keyboardOpen && !window.matchMedia?.('(pointer: coarse)').matches && !scroller)) return;
    let rect = active.getBoundingClientRect();
    const selection = window.getSelection();
    if (active.isContentEditable && selection?.rangeCount && active.contains(selection.focusNode)) {
      const range = document.createRange();
      range.setStart(selection.focusNode!, selection.focusOffset);
      range.collapse(true);
      const caret = range.getBoundingClientRect?.();
      if (caret && caret.height > 0) rect = caret;
    }
    // DOMRect coordinates are prototype getters. Spreading the rect loses
    // left/right after a vertical scroll in Safari.
    let caretTop = rect.top;
    let caretBottom = rect.bottom;
    let top = viewport.offsetTop + 12;
    let bottom = viewport.offsetTop + viewport.height - 20;
    const tools = document.querySelector('[data-original-input-tools]')?.getBoundingClientRect();
    if (tools && tools.height > 0) bottom = Math.min(bottom, tools.top - 8);
    // Reserve real scroll range at the bottom of the last page. Scroll
    // padding alone cannot move a caret past the maximum scrollTop.
    if (scroller && tools && tools.height > 0) {
      if (!padded) {
        padded = scroller;
        previousPadding = padded.style.paddingBottom;
      }
      const inset = Math.max(0, Math.ceil(scroller.getBoundingClientRect().bottom - bottom));
      padded.style.paddingBottom = inset ? inset + 'px' : previousPadding;
    } else restorePadding();
    // Prefer the nearest scroll container; recompute after each scroll to avoid overshoot.
    for (let parent = active.parentElement; parent && root.contains(parent); parent = parent.parentElement) {
      if (!/(auto|scroll)/.test(getComputedStyle(parent).overflowY) || parent.scrollHeight <= parent.clientHeight) continue;
      const bounds = parent.getBoundingClientRect();
      const min = Math.max(top, bounds.top);
      const max = Math.min(bottom, bounds.bottom);
      if (max <= min) continue;
      const delta = caretScrollDelta(caretTop, caretBottom, min, max);
      const before = parent.scrollTop;
      // Browsers can round scrollTop to device pixels. Round outwards so a
      // fractional glyph box does not remain under the keyboard/tools edge.
      parent.scrollTop += delta > 0 ? Math.ceil(delta) : Math.floor(delta);
      const moved = parent.scrollTop - before;
      caretTop -= moved;
      caretBottom -= moved;
      top = Math.max(top, bounds.top);
      bottom = Math.min(bottom, bounds.bottom);
    }
    // Horizontally scrolled pages remain editable from both edges on a phone.
    if (scroller) {
      const bounds = scroller.getBoundingClientRect();
      const left = Math.max(viewport.offsetLeft ?? 0, bounds.left) + 12;
      const right = Math.min((viewport.offsetLeft ?? 0) + viewport.width, bounds.right) - 12;
      if (right > left) {
        if (rect.left < left) scroller.scrollLeft += Math.floor(rect.left - left);
        else if (rect.right > right) scroller.scrollLeft += Math.ceil(rect.right - right);
      }
    }
  };
  const schedule = () => { if (!frame) frame = requestAnimationFrame(update); };
  const events = ['focusin', 'focusout', 'input', 'selectionchange', 'keyup', 'compositionupdate', 'compositionend', 'opendocs:input-tools'] as const;
  for (const event of events) document.addEventListener(event, schedule);
  viewport.addEventListener('resize', schedule);
  viewport.addEventListener('scroll', schedule);
  window.addEventListener('resize', schedule);
  schedule();
  return () => {
    disposed = true;
    restorePadding();
    cancelAnimationFrame(frame);
    for (const event of events) document.removeEventListener(event, schedule);
    viewport.removeEventListener('resize', schedule);
    viewport.removeEventListener('scroll', schedule);
    window.removeEventListener('resize', schedule);
    root.style.height = previousHeight;
    if (app) app.style.maxHeight = previousMaxHeight;
    document.documentElement.dataset.keyboardOpen = 'false';
    delete document.documentElement.dataset.toolbarExpanded;
  };
}
