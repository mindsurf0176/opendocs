import { act, createRef } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { DeferredLayoutPage } from '../../components/LayoutViewShell';
import { caretScrollDelta, installMobileViewport } from '../mobileViewport';
import { queuePageWork } from '../pageWorkQueue';

let host: HTMLDivElement;
let root: Root;
let notify: IntersectionObserverCallback;
const observed = new Set<Element>();
const flush = async () => { await act(async () => { await new Promise(resolve => setTimeout(resolve, 0)); }); };
beforeEach(() => {
  (globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true;
  observed.clear();
  vi.stubGlobal('IntersectionObserver', class {
    constructor(cb: IntersectionObserverCallback) { notify = cb; }
    observe(el: Element) { observed.add(el); }
    unobserve(el: Element) { observed.delete(el); }
    disconnect() { observed.clear(); }
  });
  host = document.createElement('div'); document.body.append(host); root = createRoot(host);
});
afterEach(async () => { await act(async () => root.unmount()); host.remove(); vi.unstubAllGlobals(); vi.restoreAllMocks(); });
function intersect(element: Element, visible: boolean) {
  notify([{ target: element, isIntersecting: visible } as IntersectionObserverEntry], {} as IntersectionObserver);
}

describe('page lifecycle', () => {
  it('mounts nearby pages, preserves jump targets and releases distant DOM', async () => {
    const paint = vi.fn(() => <svg><text>page</text></svg>);
    await act(async () => root.render(<>{Array.from({ length: 100 }, (_, i) =>
      <DeferredLayoutPage key={i} data-page-index={i} style={{ height: 842 }}>{paint}</DeferredLayoutPage>)}</>));
    expect(observed.size).toBe(100);
    expect(host.querySelectorAll('svg')).toHaveLength(0);
    const target = host.querySelector('[data-page-index="99"]')!;
    await act(async () => intersect(target, true));
    expect(host.querySelectorAll('svg')).toHaveLength(1);
    await act(async () => intersect(target, false));
    expect(host.querySelectorAll('svg')).toHaveLength(0);
    expect(target.isConnected).toBe(true);
    expect((target as HTMLElement).style.height).toBe('842px');
  });
  it('keeps a focused editor mounted and restores all pages for print', async () => {
    const field = createRef<HTMLInputElement>();
    await act(async () => root.render(<DeferredLayoutPage>{() => <input ref={field} />}</DeferredLayoutPage>));
    const page = host.firstElementChild!;
    await act(async () => intersect(page, true));
    await act(async () => field.current!.focus());
    await act(async () => intersect(page, false));
    expect(field.current?.isConnected).toBe(true);
    await act(async () => field.current!.blur());
    expect(host.querySelector('input')).toBeNull();
    await act(async () => window.dispatchEvent(new Event('beforeprint')));
    expect(host.querySelector('input')).not.toBeNull();
    await act(async () => window.dispatchEvent(new Event('afterprint')));
    expect(host.querySelector('input')).toBeNull();
  });
  it('bounds metadata concurrency and skips abandoned queued pages', async () => {
    let running = 0, peak = 0;
    const releases: Array<() => void> = [];
    const work = vi.fn(() => new Promise<void>(resolve => {
      running++; peak = Math.max(peak, running);
      releases.push(() => { running--; resolve(); });
    }));
    queuePageWork(work); queuePageWork(work);
    const cancel = queuePageWork(work); cancel();
    expect(work).toHaveBeenCalledTimes(2);
    releases.forEach(release => release()); await flush();
    expect(work).toHaveBeenCalledTimes(2); expect(peak).toBe(2);
  });
});

describe('mobile viewport', () => {
  it('computes only the caret overflow, including above-viewport carets', () => {
    expect(caretScrollDelta(490, 510, 12, 400)).toBe(110);
    expect(caretScrollDelta(0, 20, 12, 400)).toBe(-12);
    expect(caretScrollDelta(100, 120, 12, 400)).toBe(0);
  });
  it('shrinks the app for keyboard, scrolls the caret and restores on blur/dispose', async () => {
    const viewport = Object.assign(new EventTarget(), { height: 400, offsetTop: 0, scale: 1 });
    vi.stubGlobal('visualViewport', viewport);
    vi.stubGlobal('requestAnimationFrame', (cb: FrameRequestCallback) => setTimeout(() => cb(0), 0));
    vi.stubGlobal('cancelAnimationFrame', clearTimeout);
    host.style.height = '100dvh';
    host.innerHTML = '<div style="overflow-y:auto"><input /></div>';
    const scroller = host.firstElementChild as HTMLElement;
    const input = scroller.firstElementChild as HTMLInputElement;
    Object.defineProperties(scroller, { scrollHeight: { value: 1000 }, clientHeight: { value: 400 } });
    vi.spyOn(scroller, 'getBoundingClientRect').mockReturnValue({ top: 0, bottom: 400 } as DOMRect);
    vi.spyOn(input, 'getBoundingClientRect').mockImplementation(() => ({ top: 500 - scroller.scrollTop, bottom: 530 - scroller.scrollTop }) as DOMRect);
    const dispose = installMobileViewport(host);
    input.focus(); await flush();
    expect(host.style.height).toBe('400px'); expect(scroller.style.maxHeight).toBe('100%'); expect(scroller.scrollTop).toBe(150);
    input.blur(); await flush(); expect(host.style.height).toBe('100dvh');
    dispose(); expect(host.style.height).toBe('100dvh'); expect(scroller.style.maxHeight).toBe('');
  });
  it('uses the contenteditable caret instead of the full editor box and ignores pinch zoom', async () => {
    const viewport = Object.assign(new EventTarget(), { height: 400, offsetTop: 10, scale: 1 });
    vi.stubGlobal('visualViewport', viewport);
    vi.stubGlobal('requestAnimationFrame', (cb: FrameRequestCallback) => setTimeout(() => cb(0), 0));
    vi.stubGlobal('cancelAnimationFrame', clearTimeout);
    host.innerHTML = '<div style="overflow-y:auto"><div contenteditable="true" tabindex="0">editable text</div></div>';
    const scroller = host.firstElementChild as HTMLElement;
    const editor = scroller.firstElementChild as HTMLElement;
    Object.defineProperty(editor, 'isContentEditable', { value: true });
    Object.defineProperties(scroller, { scrollHeight: { value: 1200 }, clientHeight: { value: 400 } });
    vi.spyOn(scroller, 'getBoundingClientRect').mockReturnValue({ top: 0, bottom: 400 } as DOMRect);
    vi.spyOn(editor, 'getBoundingClientRect').mockReturnValue({ top: 0, bottom: 1200 } as DOMRect);
    vi.spyOn(window, 'getSelection').mockReturnValue({ rangeCount: 1, focusNode: editor.firstChild, focusOffset: 3 } as Selection);
    vi.spyOn(document, 'createRange').mockReturnValue({ setStart: vi.fn(), collapse: vi.fn(),
      getBoundingClientRect: () => ({ top: 500 - scroller.scrollTop, bottom: 520 - scroller.scrollTop, height: 20 }),
    } as unknown as Range);
    const dispose = installMobileViewport(host);
    editor.focus(); await flush();
    expect(scroller.scrollTop).toBe(130);
    viewport.scale = 2; viewport.height = 200; viewport.dispatchEvent(new Event('resize')); await flush();
    expect(scroller.scrollTop).toBe(130); // no scroll or app relayout while pinching
    expect(host.style.height).toBe('400px');
    dispose();
  });

});
