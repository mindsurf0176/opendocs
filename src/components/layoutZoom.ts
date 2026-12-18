/** Anchor toolbar zoom to the visible insertion point, or preserve the reading position. */
export function layoutZoomPoint(scroller: HTMLElement, page: HTMLElement, bounds: DOMRect, rect: DOMRect) {
  const active = document.activeElement;
  if (active instanceof HTMLElement && active.matches('[data-testid="layout-live-editor"]') && page.contains(active)) {
    const selection = window.getSelection();
    if (selection?.rangeCount && active.contains(selection.focusNode)) {
      const range = selection.getRangeAt(0).cloneRange();
      range.collapse(selection.focusNode === range.startContainer && selection.focusOffset === range.startOffset);
      const caret = range.getBoundingClientRect?.();
      if (caret?.height && caret.left >= bounds.left && caret.left <= bounds.right &&
          caret.top >= bounds.top && caret.top < bounds.bottom) {
        return { cx: caret.left, cy: caret.top };
      }
    }
    const box = active.getBoundingClientRect();
    const left = Math.max(bounds.left, box.left), right = Math.min(bounds.right, box.right);
    const top = Math.max(bounds.top, box.top), bottom = Math.min(bounds.bottom, box.bottom);
    if (right > left && bottom > top) return { cx: (left + right) / 2, cy: (top + bottom) / 2 };
  }
  return {
    cx: scroller.scrollLeft <= 1 ? rect.left : bounds.left + scroller.clientWidth / 2,
    cy: scroller.scrollTop <= 1 ? rect.top : bounds.top + scroller.clientHeight / 2,
  };
}
