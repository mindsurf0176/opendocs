import { act, useRef } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { LayoutPageNumber, useRendererActive } from '../../components/LayoutViewShell';
import { layoutHit } from '../../platform/layoutHit';
import { installMobileViewport } from '../mobileViewport';

let host: HTMLDivElement;
let root: Root;
beforeEach(() => {
  (globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.append(host);
  root = createRoot(host);
});
afterEach(async () => {
  await act(async () => root.unmount());
  host.remove();
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

it('keeps a blank merged Hangul cell addressable and rejects ambiguous nested siblings', () => {
  const step = (cellIndex: number) => ({ controlIndex: 0, cellIndex, cellParaIndex: 0 });
  const blank = { x: 10, y: 10, width: 0, height: 12, text: '',
    cell: { x: 0, y: 0, width: 200, height: 80 },
    source: { sectionIndex: 0, paragraphIndex: 1, charOffset: 0, cellPath: [step(0)] } };
  const nested = (n: number) => ({ ...blank, source: { ...blank.source, cellPath: [step(0), step(n)] },
    cell: { x: 100, y: 40, width: 90, height: 40 } });
  const inner = nested(0);
  expect(layoutHit([blank], 199, 79)).toBe(blank);
  expect(layoutHit([blank], 200, 79)).toBeUndefined();
  expect(layoutHit([blank, inner], 180, 60)).toBe(inner);
  expect(layoutHit([inner, blank, nested(1)], 180, 60)).toBeUndefined();
});

it('keeps Word text ahead of a coincident blank marker independent of paint order', () => {
  const mark = { x: 10, y: 10, width: 0, height: 12, text: '',
    cell: { x: 0, y: 0, width: 200, height: 80 },
    docx: { source: { story: 'body' as const, storyInstance: 'body', path: [0, 1, 0, 0] } } };
  const text = { ...mark, text: '값', width: 30 };
  expect(layoutHit([mark, text], 10, 12)).toBe(text);
  expect(layoutHit([text, mark], 10, 12)).toBe(text);
});

it('jumps directly to a one-based page and rejects invalid input', async () => {
  const jump = vi.fn();
  await act(async () => root.render(<LayoutPageNumber index={0} count={500} onJump={jump}>1 / 500</LayoutPageNumber>));
  await act(async () => host.querySelector('button')!.click());
  const field = host.querySelector('input')!;
  for (const value of ['0', '501', '3.5', '412']) {
    field.value = value;
    await act(async () => field.form!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true })));
  }
  expect(jump.mock.calls).toEqual([[411]]);
});

it('suspends background renderers after idle, preserves focused input and resumes', async () => {
  vi.useFakeTimers();
  let hidden = false;
  vi.spyOn(document, 'hidden', 'get').mockImplementation(() => hidden);
  function View() {
    const ref = useRef<HTMLDivElement>(null);
    return <div ref={ref}><input />{String(useRendererActive(ref))}</div>;
  }
  await act(async () => root.render(<View />));
  const input = host.querySelector('input')!;
  input.focus();
  hidden = true;
  document.dispatchEvent(new Event('visibilitychange'));
  await act(async () => { vi.advanceTimersByTime(30000); });
  expect(host.textContent).toBe('true');
  input.blur();
  await act(async () => { vi.advanceTimersByTime(30000); });
  expect(host.textContent).toBe('false');
  hidden = false;
  await act(async () => { document.dispatchEvent(new Event('visibilitychange')); });
  expect(host.textContent).toBe('true');
});

it('reserves scroll room for the last line and restores inline padding on blur', async () => {
  vi.stubGlobal('visualViewport', Object.assign(new EventTarget(), { width: 300, height: 400, offsetTop: 0, scale: 1 }));
  vi.stubGlobal('requestAnimationFrame', (cb: FrameRequestCallback) => setTimeout(() => cb(0), 0));
  vi.stubGlobal('cancelAnimationFrame', clearTimeout);
  host.innerHTML = '<div data-layout-scroller style="padding-bottom:12px"><input></div><div data-original-input-tools></div>';
  const scroller = host.firstElementChild as HTMLElement;
  vi.spyOn(scroller, 'getBoundingClientRect').mockReturnValue(new DOMRect(0, 0, 300, 400));
  vi.spyOn(host.lastElementChild!, 'getBoundingClientRect').mockReturnValue(new DOMRect(0, 300, 300, 100));
  const dispose = installMobileViewport(host);
  try {
    host.querySelector('input')!.focus();
    await new Promise(resolve => setTimeout(resolve, 5));
    expect(scroller.style.paddingBottom).toBe('108px');
    host.querySelector('input')!.blur();
    await new Promise(resolve => setTimeout(resolve, 5));
    expect(scroller.style.paddingBottom).toBe('12px');
  } finally { dispose(); }
});

it('moves across locked paragraphs and keeps the same focused caret on zoom', async () => {
  const { Editor } = await import('@tiptap/react');
  const { default: StarterKit } = await import('@tiptap/starter-kit');
  const { nativeDocument } = await import('../../formats/nativeRich');
  const { LiveLayoutLayer } = await import('../../components/HangulLayoutView');
  const editor = new Editor({ extensions: [StarterKit], content: '<p>앞</p><p>고정</p><p>뒤</p>' });
  const native = nativeDocument(new Uint8Array(), ['앞', '고정', '뒤'].map((text, i) => ({
    id: String(i), part: 'body', path: [i], layoutKey: String(i), text, locked: i === 1,
  })), '');
  const runs = native.paragraphs.map(({ text }, i) => ({ text, x: 10, y: 10 + 20 * i, width: 30, height: 16,
    docx: { source: { story: 'body' as const, storyInstance: 'body', path: [i] } } }));
  const show = (scale: number) => <LiveLayoutLayer editor={editor} runs={runs} native={native} width={320} displayScale={scale} />;
  try {
    await act(async () => root.render(show(1)));
    await act(async () => host.querySelector<HTMLElement>('[data-layout-pos="0"]')!.focus());
    const input = host.querySelector<HTMLElement>('[data-testid="layout-live-editor"]')!;
    await act(async () => { input.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true })); });
    expect(input.textContent).toBe('뒤');
    expect(window.getSelection()?.focusOffset).toBe(0);
    await act(async () => root.render(show(2)));
    expect(document.activeElement).toBe(input);
    expect(window.getSelection()?.focusOffset).toBe(0);
    await act(async () => { input.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowLeft', bubbles: true })); });
    expect(input.textContent).toBe('앞');
    expect(window.getSelection()?.focusOffset).toBe(1);
  } finally {
    await act(async () => root.render(null));
    editor.destroy();
  }
});

it('accepts a blank Hangul tap only with a verified cursor in the addressed cell', async () => {
  const { Editor } = await import('@tiptap/react');
  const { default: StarterKit } = await import('@tiptap/starter-kit');
  const { nativeDocument } = await import('../../formats/nativeRich');
  const { LiveLayoutLayer } = await import('../../components/HangulLayoutView');
  const editor = new Editor({ extensions: [StarterKit], content: '<p></p>' });
  const native = nativeDocument(new Uint8Array(), [{ id: 'a', part: 'body', path: [0],
    layoutKey: '0/1/0/0/0', text: '', cell: { row: 0, col: 0 } }], '');
  const runs = [{ text: '', x: 8, y: 8, width: 1, height: 12,
    source: { sectionIndex: 0, paragraphIndex: 1, charOffset: 0,
      cellPath: [{ controlIndex: 0, cellIndex: 0, cellParaIndex: 0 }] },
    cell: { x: 0, y: 0, width: 180, height: 60 } }];
  let x = 185;
  const session = { hitTest: () => null, cursorRect: () => ({ pageIndex: 0, x, y: 8, height: 12 }) } as unknown as
    import('../../platform/hangulSession').HangulSession;
  try {
    await act(async () => root.render(<LiveLayoutLayer editor={editor} runs={runs} native={native} session={session} width={320} />));
    const surface = host.querySelector<HTMLElement>('[data-testid="layout-edit-surface"]')!;
    vi.spyOn(surface, 'getBoundingClientRect').mockReturnValue(new DOMRect(0, 0, 320, 500));
    const tap = () => act(async () => {
      surface.dispatchEvent(new MouseEvent('click', { bubbles: true, clientX: 179, clientY: 59 }));
    });
    await tap();
    expect(host.querySelector('[data-testid="layout-live-editor"]')).toBeNull();
    x = 8;
    await tap();
    expect(document.activeElement).toBe(host.querySelector('[data-testid="layout-live-editor"]'));
  } finally {
    await act(async () => root.render(null));
    editor.destroy();
  }
});

it('waits for the requested Hangul page box during progressive indexing and aborts the idle session', async () => {
  const renderer = await import('../../platform/rhwpRenderer');
  const { HangulLayoutView } = await import('../../components/HangulLayoutView');
  const pages = Array.from({ length: 12 }, (_, pageIndex) => ({
    pageIndex, pageNumber: pageIndex + 1, width: 600, height: 800, plainText: '', svg: '<svg/>',
  }));
  let finish!: () => void;
  let signal: AbortSignal | undefined;
  vi.spyOn(renderer, 'renderHangulBytesProgressive').mockImplementation(async (_, callbacks) => {
    signal = callbacks?.signal;
    callbacks?.onPagesChunk?.(pages.slice(0, 1), pages.length);
    await new Promise<void>(resolve => { finish = resolve; });
    return { pages, pageCount: pages.length, version: 'test' };
  });
  const original = HTMLElement.prototype.scrollIntoView;
  const scroll = vi.fn();
  HTMLElement.prototype.scrollIntoView = scroll;
  try {
    await act(async () => root.render(<HangulLayoutView bytes={new Uint8Array()} format="hwpx"
      isEditedPreview={false} activeMatchPageIndex={null} onSwitchToEdit={() => {}} />));
    await act(async () => host.querySelector<HTMLElement>('[data-testid="hangul-page-indicator"]')!.click());
    const input = host.querySelector('input')!;
    input.value = '11';
    await act(async () => { input.form!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true })); });
    expect(scroll).not.toHaveBeenCalled();
    await act(async () => finish());
    expect(scroll.mock.contexts[0]).toBe(host.querySelector('[data-page-index="10"]'));
    expect(host.querySelector('[data-testid="hangul-page-indicator"]')!.textContent).toContain('11 / 12');
    vi.useFakeTimers();
    vi.spyOn(document, 'hidden', 'get').mockReturnValue(true);
    document.dispatchEvent(new Event('visibilitychange'));
    await act(async () => { vi.advanceTimersByTime(30000); });
    expect(signal?.aborted).toBe(true);
    expect(host.querySelector('[data-page-index]')).toBeNull();
  } finally { HTMLElement.prototype.scrollIntoView = original; }
});
