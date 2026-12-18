import { t } from '../i18n';
import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { layoutTextOffset, readLayoutText } from './originalInputMetrics';
import { createPortal } from 'react-dom';

/** Input assistance is outside the scaled page. It never changes document zoom,
 * source formatting or the native selection/IME owner. */
export function OriginalInputTools({ input, pos, finish }: {
  input: HTMLElement; pos: number; finish: () => void;
}) {
  const [, update] = useState(0);
  const [magnify, setMagnify] = useState(true);
  const barRef = useRef<HTMLDivElement>(null);
  const [barHeight, setBarHeight] = useState(100);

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

  useLayoutEffect(() => {
    const el = barRef.current;
    if (!el) return;
    const measure = () => {
      const h = el.getBoundingClientRect().height;
      if (h > 0) setBarHeight(Math.ceil(h));
    };
    measure();
    let ro: ResizeObserver | undefined;
    if (typeof ResizeObserver === 'function') {
      ro = new ResizeObserver(measure);
      ro.observe(el);
    }
    return () => ro?.disconnect();
  }, [magnify]);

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
    offset = layoutTextOffset(input, selection.focusNode, selection.focusOffset);
  }
  const text = readLayoutText(input);
  const before = text.slice(Math.max(0, offset - 18), offset).split('\n').at(-1);
  const after = text.slice(offset, offset + 18).split('\n')[0];
  const viewport = window.visualViewport;
  const coarse = window.matchMedia?.('(pointer: coarse)').matches || navigator.maxTouchPoints > 0;
  useLayoutEffect(() => {
    // The viewport resize can be handled before React has moved this toolbar.
    // Recheck the caret once the actual reserved rectangle is in the DOM.
    document.dispatchEvent(new Event('opendocs:input-tools'));
  }, [magnify, barHeight, viewport?.height, viewport?.offsetTop]);
  if (!coarse) return null;
  const fallbackH = magnify ? 100 : 52;
  const effectiveH = Math.max(fallbackH, barHeight);
  return createPortal(<div ref={barRef} data-testid="original-input-tools" role="toolbar" aria-label={t("원본 입력 도구", "Original layout input tools")}
    data-original-input-tools="true"
    style={{ position: 'fixed', zIndex: 100, left: (viewport?.offsetLeft ?? 0) + 8,
      top: Math.max(4, (viewport?.offsetTop ?? 0) + (viewport?.height ?? window.innerHeight) - effectiveH),
      width: Math.max(0, (viewport?.width ?? window.innerWidth) - 16), maxWidth: 480,
      border: '1px solid var(--border, #cbd5e1)', borderRadius: 8,
      background: 'var(--surface, white)', color: 'var(--text-primary, #111827)', boxShadow: '0 2px 8px #0002',
      padding: 4, boxSizing: 'border-box' }}
    // WebKit suppresses the tap's click when pointerdown is cancelled.
    // Stop the page handler here and prevent the focus transfer on mousedown.
    onPointerDown={event => event.stopPropagation()}
    onMouseDown={event => { event.preventDefault(); event.stopPropagation(); }}
    onClick={event => event.stopPropagation()}>
    {magnify && <div aria-label={t("커서 주변 확대", "Magnify around the cursor")} style={{ fontSize: 18, lineHeight: '36px', height: 40,
      overflow: 'hidden', whiteSpace: 'pre', paddingInline: 8 }}>
      {before}<span aria-hidden="true" style={{ borderLeft: '2px solid #2563eb' }} />{after || '\u00a0'}
    </div>}
    <div style={{ display: 'flex', gap: 4, alignItems: 'center', overflowX: 'auto', whiteSpace: 'nowrap' }}>
      <button type="button" disabled={!adjacent(-1)} onClick={() => adjacent(-1)?.focus({ preventScroll: true })}
        style={{ minHeight: 44, paddingInline: 10 }}>{t("이전 칸", "Previous")}</button>
      <button type="button" disabled={!adjacent(1)} onClick={() => adjacent(1)?.focus({ preventScroll: true })}
        style={{ minHeight: 44, paddingInline: 10 }}>{t("다음 칸", "Next")}</button>
      <button type="button" aria-pressed={magnify} onClick={() => setMagnify(value => !value)}
        style={{ minHeight: 44, paddingInline: 8 }}>{t("확대 도움", "Magnify")}</button>
      <button type="button" onClick={finish} style={{ minHeight: 44, marginLeft: 'auto', paddingInline: 10 }}>{t("완료", "Done")}</button>
    </div>
  </div>, document.body);
}
