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
  const update = () => {
    frame = 0;
    if (disposed) return;
    const active = document.activeElement;
    const editing = editable(active) && root.contains(active);
    // Keep the user's zoom. Original-source inputs still need caret scrolling
    // at that zoom, while the app dimensions must remain unchanged.
    const zoomed = Math.abs(viewport.scale - 1) > 0.01;
    if (zoomed && (!editing || !active.matches('[data-testid="layout-live-editor"]'))) return;
    const occluded = Math.max(0, window.innerHeight - viewport.height - viewport.offsetTop);
    const keyboardOpen = editing && occluded > 80;
    if (!zoomed) root.style.height = keyboardOpen ? `${viewport.height}px` : previousHeight;
    // App also declares 100dvh, which can exceed the keyboard-reduced root on iOS.
    const child = root.firstElementChild instanceof HTMLElement ? root.firstElementChild : null;
    if (child !== app) {
      if (app) app.style.maxHeight = previousMaxHeight;
      app = child;
      previousMaxHeight = app?.style.maxHeight ?? '';
    }
    if (app && !zoomed) app.style.maxHeight = keyboardOpen ? '100%' : previousMaxHeight;
    if (!editing || (!keyboardOpen && !window.matchMedia?.('(pointer: coarse)').matches)) return;
    let rect = active.getBoundingClientRect();
    const selection = window.getSelection();
    if (active.isContentEditable && selection?.rangeCount && active.contains(selection.focusNode)) {
      const range = document.createRange();
      range.setStart(selection.focusNode!, selection.focusOffset);
      range.collapse(true);
      const caret = range.getBoundingClientRect?.();
      if (caret && caret.height > 0) rect = caret;
    }
    let top = viewport.offsetTop + 12;
    let bottom = viewport.offsetTop + viewport.height - 20;
    const tools = document.querySelector('[data-original-input-tools]')?.getBoundingClientRect();
    if (tools && tools.height > 0) bottom = Math.min(bottom, tools.top - 8);
    // Prefer the nearest scroll container; recompute after each scroll to avoid overshoot.
    for (let parent = active.parentElement; parent && root.contains(parent); parent = parent.parentElement) {
      if (!/(auto|scroll)/.test(getComputedStyle(parent).overflowY) || parent.scrollHeight <= parent.clientHeight) continue;
      const bounds = parent.getBoundingClientRect();
      const min = Math.max(top, bounds.top);
      const max = Math.min(bottom, bounds.bottom);
      if (max <= min) continue;
      const delta = caretScrollDelta(rect.top, rect.bottom, min, max);
      const before = parent.scrollTop;
      // Browsers can round scrollTop to device pixels. Round outwards so a
      // fractional glyph box does not remain under the keyboard/tools edge.
      parent.scrollTop += delta > 0 ? Math.ceil(delta) : Math.floor(delta);
      const moved = parent.scrollTop - before;
      rect = { ...rect, top: rect.top - moved, bottom: rect.bottom - moved } as DOMRect;
      top = Math.max(top, bounds.top);
      bottom = Math.min(bottom, bounds.bottom);
    }
    // Horizontally scrolled pages remain editable from both edges on a phone.
    const scroller = active.closest<HTMLElement>('[data-layout-scroller]');
    if (scroller) {
      const bounds = scroller.getBoundingClientRect();
      const left = Math.max(viewport.offsetLeft ?? 0, bounds.left) + 12;
      const right = Math.min((viewport.offsetLeft ?? 0) + viewport.width, bounds.right) - 12;
      if (rect.left < left) scroller.scrollLeft += rect.left - left;
      else if (rect.right > right) scroller.scrollLeft += rect.right - right;
    }
  };
  const schedule = () => { if (!frame) frame = requestAnimationFrame(update); };
  const events = ['focusin', 'focusout', 'input', 'selectionchange', 'keyup', 'compositionend', 'opendocs:input-tools'] as const;
  for (const event of events) document.addEventListener(event, schedule);
  viewport.addEventListener('resize', schedule);
  viewport.addEventListener('scroll', schedule);
  window.addEventListener('resize', schedule);
  schedule();
  return () => {
    disposed = true;
    cancelAnimationFrame(frame);
    for (const event of events) document.removeEventListener(event, schedule);
    viewport.removeEventListener('resize', schedule);
    viewport.removeEventListener('scroll', schedule);
    window.removeEventListener('resize', schedule);
    root.style.height = previousHeight;
    if (app) app.style.maxHeight = previousMaxHeight;
  };
}
