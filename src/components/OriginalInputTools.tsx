import { useEffect, useLayoutEffect, useState } from 'react';
import { createPortal } from 'react-dom';

/** Input assistance is outside the scaled page. It never changes document zoom,
 * source formatting or the native selection/IME owner. */
export function OriginalInputTools({ input, pos, finish }: {
  input: HTMLElement; pos: number; finish: () => void;
}) {
  const [, update] = useState(0);
  const [magnify, setMagnify] = useState(true);
  useEffect(() => {
    const changed = () => update(n => n + 1);
    const viewport = window.visualViewport;
    for (const event of ['selectionchange', 'input', 'compositionupdate']) document.addEventListener(event, changed);
    viewport?.addEventListener('resize', changed);
    viewport?.addEventListener('scroll', changed);
    // Deferred pages can mount after the caret has scrolled to the next page.
    // Refresh navigation when their addressed focus targets become available.
    const observer = new MutationObserver(changed);
    const scope = input.closest('[data-layout-scroller]') ?? input.parentElement?.parentElement;
    if (scope) observer.observe(scope, { childList: true, subtree: true });
    return () => {
      for (const event of ['selectionchange', 'input', 'compositionupdate']) document.removeEventListener(event, changed);
      viewport?.removeEventListener('resize', changed);
      viewport?.removeEventListener('scroll', changed);
      observer.disconnect();
    };
  }, [input]);
  const scope = input.closest('[data-layout-scroller]') ?? input.parentElement?.parentElement ?? document;
  const targets = Array.from(scope.querySelectorAll<HTMLElement>('[data-layout-input-target]'));
  const current = targets.findIndex(target => Number(target.dataset.layoutPos) === pos);
  const adjacent = (step: number) => {
    for (let i = current + step; current >= 0 && i >= 0 && i < targets.length; i += step) {
      if (Number(targets[i].dataset.layoutPos) !== pos && targets[i].tabIndex >= 0) return targets[i];
    }
  };
  const selection = window.getSelection();
  let offset = 0;
  if (selection?.focusNode && input.contains(selection.focusNode)) {
    const range = document.createRange();
    range.selectNodeContents(input);
    range.setEnd(selection.focusNode, selection.focusOffset);
    offset = range.toString().length;
  }
  const text = input.textContent ?? '';
  const before = text.slice(Math.max(0, offset - 18), offset);
  const after = text.slice(offset, offset + 18);
  const viewport = window.visualViewport;
  const coarse = window.matchMedia?.('(pointer: coarse)').matches || navigator.maxTouchPoints > 0;
  useLayoutEffect(() => {
    // The viewport resize can be handled before React has moved this toolbar.
    // Recheck the caret once the actual reserved rectangle is in the DOM.
    document.dispatchEvent(new Event('opendocs:input-tools'));
  }, [magnify, viewport?.height, viewport?.offsetTop]);
  if (!coarse) return null;
  return createPortal(<div data-testid="original-input-tools" role="toolbar" aria-label="원본 입력 도구"
    data-original-input-tools="true"
    style={{ position: 'fixed', zIndex: 100, left: (viewport?.offsetLeft ?? 0) + 8,
      top: (viewport?.offsetTop ?? 0) + (viewport?.height ?? window.innerHeight) - (magnify ? 100 : 52),
      width: Math.max(0, (viewport?.width ?? window.innerWidth) - 16), maxWidth: 480,
      border: '1px solid var(--border, #cbd5e1)', borderRadius: 8,
      background: 'var(--surface, white)', color: 'var(--text-primary, #111827)', boxShadow: '0 2px 8px #0002',
      padding: 4, boxSizing: 'border-box' }}
    // WebKit suppresses the tap's click when pointerdown is cancelled.
    // Stop the page handler here and prevent the focus transfer on mousedown.
    onPointerDown={event => event.stopPropagation()}
    onMouseDown={event => { event.preventDefault(); event.stopPropagation(); }}
    onClick={event => event.stopPropagation()}>
    {magnify && <div aria-label="커서 주변 확대" style={{ fontSize: 18, lineHeight: '36px', height: 40,
      overflow: 'hidden', whiteSpace: 'pre', paddingInline: 8 }}>
      {before}<span aria-hidden="true" style={{ borderLeft: '2px solid #2563eb' }} />{after || '\u00a0'}
    </div>}
    <div style={{ display: 'flex', gap: 4, alignItems: 'center', overflowX: 'auto', whiteSpace: 'nowrap' }}>
      <button type="button" disabled={!adjacent(-1)} onClick={() => adjacent(-1)?.focus({ preventScroll: true })}
        style={{ minHeight: 44, paddingInline: 10 }}>이전 칸</button>
      <button type="button" disabled={!adjacent(1)} onClick={() => adjacent(1)?.focus({ preventScroll: true })}
        style={{ minHeight: 44, paddingInline: 10 }}>다음 칸</button>
      <button type="button" aria-pressed={magnify} onClick={() => setMagnify(value => !value)}
        style={{ minHeight: 44, paddingInline: 8 }}>확대 도움</button>
      <button type="button" onClick={finish} style={{ minHeight: 44, marginLeft: 'auto', paddingInline: 10 }}>완료</button>
    </div>
  </div>, document.body);
}
