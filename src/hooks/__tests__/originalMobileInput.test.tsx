import { act } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Editor, Extension } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { LiveLayoutLayer, paintedOffset, readLayoutText, type LayoutPaintRun, type MappedLayoutRun } from '../../components/HangulLayoutView';
import { letterEdges, paintedLineMetrics } from '../../components/originalInputMetrics';
import { nativeDocument } from '../../formats/nativeRich';
import { installMobileViewport } from '../mobileViewport';

let host: HTMLDivElement;
let root: Root;
let editor: Editor;
const flush = async () => { await act(async () => { await new Promise(resolve => setTimeout(resolve, 0)); }); };
const bindings = Extension.create({
  name: 'inputTestBindings',
  addGlobalAttributes: () => [{ types: ['paragraph'], attributes: { sourceId: { default: null } } }],
});
beforeEach(() => {
  (globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true;
  vi.stubGlobal('matchMedia', () => ({ matches: true }));
  vi.stubGlobal('requestAnimationFrame', (cb: FrameRequestCallback) => setTimeout(() => cb(0), 0));
  vi.stubGlobal('cancelAnimationFrame', clearTimeout);
  Object.defineProperty(Range.prototype, 'getBoundingClientRect', { configurable: true,
    value: () => ({ left: 10, right: 11, top: 10, bottom: 26, height: 16 }) });
  host = document.createElement('div');
  host.dataset.layoutScroller = 'true';
  document.body.append(host);
  root = createRoot(host);
});
afterEach(async () => {
  await act(async () => root.unmount());
  editor?.destroy(); host.remove(); vi.unstubAllGlobals(); vi.restoreAllMocks();
});
async function mount(locked = false) {
  editor = new Editor({ extensions: [StarterKit, bindings], content: { type: 'doc', content:
    ['원문', '고정', '마지막'].map((text, i) => ({ type: 'paragraph', attrs: { sourceId: `p${i}` },
      content: [{ type: 'text', text }] })) } });
  const originalBytes = new Uint8Array([1, 2]);
  const native = nativeDocument(originalBytes, ['원문', '고정', '마지막'].map((text, i) => ({
    id: `p${i}`, part: 'body', path: [i], layoutKey: `${i}`, text, locked: locked && i === 1,
  })), '');
  const runs: LayoutPaintRun[] = native.paragraphs.map((p, i) => ({ text: p.text, x: 20, y: 20 + i * 30,
    width: 60, height: 16, fontSize: 12,
    docx: { source: { story: 'body', storyInstance: 'body', path: [i] }, sourceRunIndex: 0 } }));
  await act(async () => root.render(<LiveLayoutLayer editor={editor} runs={runs} native={native} width={600} />));
  await act(async () => (host.querySelector('[data-layout-pos="0"]') as HTMLElement).focus());
  return { native, originalBytes };
}
const input = () => host.querySelector<HTMLElement>('[data-testid="layout-live-editor"]')!;
async function composingText(text: string) {
  await act(async () => input().dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })));
  input().textContent = text;
  const selection = window.getSelection()!;
  selection.setBaseAndExtent(input().firstChild!, text.length, input().firstChild!, text.length);
  await act(async () => input().dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', isComposing: true })));
}
function tool(text: string) {
  return Array.from(document.querySelectorAll<HTMLButtonElement>('[data-original-input-tools] button')).find(b => b.textContent === text)!;
}

describe('original mobile input', () => {
  it('commits Hangul on blur even without compositionend and keeps original bytes', async () => {
    const { native, originalBytes } = await mount();
    await composingText('한글');
    expect(editor.getText()).toContain('원문');
    await act(async () => input().blur());
    expect(editor.getText()).toBe('한글\n\n고정\n\n마지막');
    expect(originalBytes).toEqual(new Uint8Array([1, 2]));
    expect(native.paragraphs.map(p => p.text)).toEqual(['원문', '고정', '마지막']);
    await act(async () => { editor.commands.undo(); });
    expect(editor.getText()).toContain('원문');
  });
  it('flushes a pending composition before save without requiring blur', async () => {
    await mount();
    await composingText('가나다');
    await act(async () => window.dispatchEvent(new Event('opendocs:flush-layout')));
    expect(editor.getText()).toContain('가나다');
    await act(async () => input().dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '가나다' })));
    await act(async () => { editor.commands.undo(); });
    expect(editor.getText()).toContain('원문');
  });
  it('preserves the marked span across save, continued input and a rapid field change', async () => {
    await mount();
    await composingText('ㅎ');
    input().innerHTML = '<span>ㅎ</span>';
    const marked = input().firstChild!;
    await act(async () => window.dispatchEvent(new Event('opendocs:flush-layout')));
    expect(editor.getText()).toBe('ㅎ\n\n고정\n\n마지막');
    marked.textContent = '한';
    await act(async () => {
      input().dispatchEvent(new InputEvent('input', { bubbles: true, isComposing: true }));
      editor.view.dispatch(editor.state.tr.setMeta('unrelated', true));
    });
    expect(input().firstChild).toBe(marked);
    expect(input().textContent).toBe('한');
    await act(async () => tool('다음 칸').click());
    await act(async () => tool('다음 칸').click());
    await act(async () => input().dispatchEvent(new CompositionEvent('compositionend', { bubbles: true })));
    await flush();
    expect(input().textContent).toBe('마지막');
    expect(editor.getText()).toBe('한\n\n고정\n\n마지막');
  });
  it('keeps the WebKit line and UTF-16 caret together in the editor and magnifier', async () => {
    await mount();
    input().innerHTML = '앞<div>한글</div>';
    const line = input().lastChild!.firstChild!;
    window.getSelection()!.setBaseAndExtent(line, 1, line, 1);
    await act(async () => input().dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertParagraph' })));
    expect(editor.state.doc.firstChild?.textBetween(0, 4, '\n', '\n')).toBe('앞\n한글');
    expect(editor.state.selection.$head.parentOffset).toBe(3);
    expect(document.querySelector('[aria-label="커서 주변 확대"]')?.textContent).toBe('한글');
  });
  it('keeps a DOM-only filler after Shift+Enter without introducing a second saved break', async () => {
    await mount();
    await act(async () => input().dispatchEvent(new KeyboardEvent('keydown', {
      bubbles: true, key: 'Enter', shiftKey: true, cancelable: true,
    })));
    expect(input().lastElementChild?.hasAttribute('data-layout-filler')).toBe(true);
    expect(readLayoutText(input())).toBe('원문\n');
    expect(window.getSelection()?.focusOffset).toBe(2);
    expect(editor.getHTML()).not.toContain('data-layout-filler');
    await act(async () => input().blur());
    expect(editor.state.doc.firstChild?.content.size).toBe(3);
  });
  it('moves across eligible fields, skips locked paragraphs, and completes without changing zoom', async () => {
    await mount(true);
    host.style.transform = 'scale(1.75)';
    expect(tool('이전 칸').disabled).toBe(true);
    expect(host.querySelectorAll('[data-layout-input-target]')).toHaveLength(2);
    await act(async () => tool('다음 칸').click());
    expect(input().textContent).toBe('마지막');
    expect(document.activeElement).toBe(input());
    expect(tool('다음 칸').disabled).toBe(true);
    await act(async () => tool('이전 칸').click());
    expect(input().textContent).toBe('원문');
    await composingText('완성');
    await act(async () => tool('완료').click());
    expect(editor.getText()).toContain('완성');
    expect(host.style.transform).toBe('scale(1.75)');
    expect(document.querySelector('[data-original-input-tools]')).toBeNull();
  });
  it('finishes composition on its original field before navigation', async () => {
    await mount();
    await composingText('한');
    await act(async () => tool('다음 칸').click());
    await flush();
    expect(editor.getText()).toBe('한\n\n고정\n\n마지막');
    expect(input().textContent).toBe('고정');
    expect(document.activeElement).toBe(input());
  });
  it('keeps intermediate composition DOM intact during editor transactions', async () => {
    await mount();
    await composingText('ㅎ');
    await act(async () => editor.view.dispatch(editor.state.tr.setMeta('unrelated', true)));
    expect(input().textContent).toBe('ㅎ');
    await act(async () => input().dispatchEvent(new CompositionEvent('compositionend', { bubbles: true })));
    expect(editor.getText()).toContain('ㅎ');
  });
  it('commits the composition before the app window save shortcut runs', async () => {
    await mount();
    await composingText('저장');
    let seen = '';
    const save = () => { seen = editor.getText(); };
    window.addEventListener('keydown', save);
    try {
      await act(async () => input().dispatchEvent(new KeyboardEvent('keydown', {
        bubbles: true, key: 's', metaKey: true, isComposing: true,
      })));
      expect(seen).toBe('저장\n\n고정\n\n마지막');
    } finally { window.removeEventListener('keydown', save); }
  });
});

describe('painted letter and line positions', () => {
  it('uses painted line spacing and wrapped width for the live editor without inserting newlines', async () => {
    editor = new Editor({ extensions: [StarterKit], content: '<p>첫줄둘째줄</p>' });
    await act(async () => root.render(<LiveLayoutLayer editor={editor} width={600} runs={[
      { text: '첫줄', x: 20, y: 10, width: 45, height: 12 },
      { text: '둘째줄', x: 20, y: 34, width: 60, height: 12 },
    ]} />));
    await act(async () => (host.querySelector('[data-layout-input-target]') as HTMLElement).focus());
    expect(input().style.lineHeight).toBe('24px');
    expect(input().style.width).toBe('60.5px');
    expect(input().textContent).toBe('첫줄둘째줄');
    expect(editor.getHTML()).toBe('<p>첫줄둘째줄</p>');
  });
  it('never targets inside combining accents, Hangul jamo or joined emoji', () => {
    const text = 'i한é👩‍💻W';
    const run = { text, x: 0, width: 140, from: 0, to: text.length } as MappedLayoutRun;
    for (let x = 0; x < 140; x++) expect(letterEdges(text)).toContain(paintedOffset(run, x));
    expect(paintedOffset(run, -10)).toBe(0);
    expect(paintedOffset(run, 160)).toBe(text.length);
  });
  it('uses proportional renderer advances and snaps clusters to grapheme boundaries', () => {
    const run = { text: 'iW', x: 30, y: 0, height: 16, width: 30, from: 4, to: 6, paragraph: 0, painted: {} as LayoutPaintRun,
      docx: { clusterBoxes: [{ start: 0, end: 1, x: 0, width: 3, rtl: false },
        { start: 1, end: 2, x: 3, width: 27, rtl: false }] } } as MappedLayoutRun;
    expect(paintedOffset(run, 35)).toBe(5);
    expect(paintedOffset(run, 58)).toBe(6);
  });
  it('measures wrapped line spacing instead of the font bounding box', () => {
    expect(paintedLineMetrics([{ x: 20, y: 10, width: 100, height: 12 },
      { x: 120, y: 11, width: 60, height: 15 }, { x: 20, y: 34, width: 120, height: 12 }]))
      .toEqual({ count: 2, lineHeight: 24, right: 180 });
  });
  it('retains WebKit paragraph breaks and does not invent breaks for soft line spans', () => {
    const div = document.createElement('div');
    div.innerHTML = '앞<div>뒤</div><div>끝</div>';
    expect(readLayoutText(div)).toBe('앞\n뒤\n끝');
    div.innerHTML = '<span>첫줄</span><span>둘째줄</span><br>다음';
    expect(readLayoutText(div)).toBe('첫줄둘째줄\n다음');
    div.innerHTML = '앞<div><br></div>';
    expect(readLayoutText(div)).toBe('앞\n');
  });
});

it('scrolls the source caret at user zoom without resizing the app and reserves input tools', async () => {
  const viewport = Object.assign(new EventTarget(), { height: 400, width: 200, offsetTop: 0, offsetLeft: 0, scale: 2 });
  vi.stubGlobal('visualViewport', viewport);
  host.style.height = '100dvh'; host.style.overflowY = 'auto';
  // This unit test does not mount React; keep its content outside the React host.
  const scroller = document.createElement('div');
  scroller.dataset.layoutScroller = 'true'; scroller.style.overflowY = 'auto';
  scroller.innerHTML = '<div contenteditable="true" tabindex="0" data-testid="layout-live-editor">text</div>';
  host.append(scroller);
  const field = scroller.firstElementChild as HTMLElement;
  Object.defineProperty(field, 'isContentEditable', { value: true });
  Object.defineProperties(scroller, { scrollHeight: { value: 1000 }, clientHeight: { value: 400 } });
  vi.spyOn(scroller, 'getBoundingClientRect').mockReturnValue({ top: 0, bottom: 400, left: 0, right: 200 } as DOMRect);
  vi.spyOn(field, 'getBoundingClientRect').mockReturnValue({ top: 500, bottom: 520, left: 240, right: 241 } as DOMRect);
  vi.spyOn(Range.prototype, 'getBoundingClientRect').mockImplementation(() =>
    new DOMRect(240 - scroller.scrollLeft, 500.25 - scroller.scrollTop, 1, 20));
  const tools = document.createElement('div'); tools.dataset.originalInputTools = 'true'; document.body.append(tools);
  let toolsTop = 300;
  vi.spyOn(tools, 'getBoundingClientRect').mockImplementation(() => ({ top: toolsTop, height: 100 } as DOMRect));
  const dispose = installMobileViewport(host);
  field.focus(); await flush();
  expect(scroller.scrollTop).toBe(229);
  expect(scroller.scrollLeft).toBe(53);
  expect(host.style.height).toBe('100dvh');
  toolsTop = 260;
  document.dispatchEvent(new Event('opendocs:input-tools'));
  await flush();
  expect(scroller.scrollTop).toBe(269);
  dispose(); tools.remove(); scroller.remove();
});
