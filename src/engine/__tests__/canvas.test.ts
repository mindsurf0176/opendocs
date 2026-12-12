import { afterEach, describe, expect, it, vi } from 'vitest';
import { createElement, act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import type { LayoutPageBox } from '../types';
import { computeFitScale, paintPage } from '../canvas/paint';
import { UnifiedDocCanvas, consumeCompositionInput, endComposition, initialCompositionState, startComposition, updateComposition } from '../canvas/UnifiedDocCanvas';

function context() {
  return {
    save: vi.fn(), restore: vi.fn(), clearRect: vi.fn(), fillRect: vi.fn(), strokeRect: vi.fn(),
    beginPath: vi.fn(), rect: vi.fn(), clip: vi.fn(), fillText: vi.fn(), moveTo: vi.fn(), lineTo: vi.fn(), stroke: vi.fn(),
    setTransform: vi.fn(), measureText: vi.fn(() => ({ width: 40 })),
    fillStyle: '', strokeStyle: '', lineWidth: 1, font: '', textAlign: '', textBaseline: '',
  };
}
function page(): LayoutPageBox {
  return {
    pageIndex: 0, width: 800, height: 1100, headerText: '머리글', footerText: '꼬리글',
    tableBoxes: [{ x: 40, y: 80, w: 300, h: 40, color: '#333', fill: '#eee' }],
    lines: [{ blockId: 'p1', lineIndex: 0, startOffset: 0, endOffset: 2, x: 50, y: 85, w: 40, h: 24, baselineY: 103,
      runs: [{ blockId: 'p1', runId: 'r1', startOffset: 0, endOffset: 2, text: '한글', x: 50, y: 85, w: 40, h: 24, baselineY: 103,
        style: { fontFamily: '"Noto Sans KR", sans-serif', fontSize: 20, bold: true, italic: true, underline: true, color: '#123456', backgroundColor: '#fff000' } }] }],
  };
}

describe('computeFitScale', () => {
  it.each([[390, 0.4475], [768, 0.92], [1440, 1]])('fits an 800px page inside %ipx with padding', (width, scale) => {
    expect(computeFitScale(800, width, 16)).toBe(scale);
    expect(800 * scale + 32).toBeLessThanOrEqual(width);
  });
  it('supports fractional A4 dimensions without clipping', () => {
    expect(computeFitScale(793.7, 390, 12) * 793.7 + 24).toBeCloseTo(390);
  });
  it.each([0, -1, NaN, Infinity])('rejects invalid page widths %s', value => {
    expect(computeFitScale(value, 390)).toBe(0);
  });
  it('never returns a negative scale for a hidden or very narrow container', () => {
    expect(computeFitScale(800, 0)).toBe(0);
    expect(computeFitScale(800, 10, 16)).toBe(0);
    expect(computeFitScale(800, Infinity)).toBe(0);
    expect(computeFitScale(800, 390, -20)).toBe(390 / 800);
  });
});

describe('paintPage', () => {
  it('paints paper, table geometry, text, furniture, selection, and caret in logical coordinates', () => {
    const ctx = context();
    paintPage(ctx as unknown as CanvasRenderingContext2D, page(), {
      selectionRects: [{ x: 50, y: 85, w: 40, h: 24 }], caret: { x: 90, y: 85, w: 1, h: 24 },
    });
    expect(ctx.fillRect).toHaveBeenCalledWith(0, 0, 800, 1100);
    expect(ctx.strokeRect).toHaveBeenCalledWith(0.5, 0.5, 799, 1099);
    expect(ctx.fillRect).toHaveBeenCalledWith(40, 80, 300, 40);
    expect(ctx.strokeRect).toHaveBeenCalledWith(40, 80, 300, 40);
    expect(ctx.fillText).toHaveBeenCalledWith('한글', 50, 103);
    expect(ctx.fillText).toHaveBeenCalledWith('머리글', 400, 28);
    expect(ctx.fillText).toHaveBeenCalledWith('꼬리글', 400, 1084);
    expect(ctx.fillRect).toHaveBeenCalledWith(90, 85, 1, 24);
    expect(ctx.restore).toHaveBeenCalledOnce();
  });
  it('uses the exact run font/color and draws its underline', () => {
    const ctx = context();
    const samples: unknown[] = [];
    ctx.fillText.mockImplementation(() => { samples.push([ctx.font, ctx.fillStyle]); });
    paintPage(ctx as unknown as CanvasRenderingContext2D, page());
    expect(samples[0]).toEqual(['italic bold 20px "Noto Sans KR", sans-serif', '#123456']);
    expect(ctx.moveTo).toHaveBeenCalledWith(50, 105);
    expect(ctx.lineTo).toHaveBeenCalledWith(90, 105);
    expect(ctx.fillRect.mock.invocationCallOrder[2]).toBeLessThan(ctx.fillText.mock.invocationCallOrder[0]);
  });
  it('suppresses a hidden caret and paints an underlined composition preview', () => {
    const ctx = context();
    paintPage(ctx as unknown as CanvasRenderingContext2D, page(), {
      caret: { x: 90, y: 85, w: 1, h: 24 }, caretVisible: false,
      composition: { text: '조합', rect: { x: 90, y: 85, w: 40, h: 24 }, style: { fontFamily: 'sans-serif', fontSize: 20 } },
    });
    expect(ctx.fillRect).not.toHaveBeenCalledWith(90, 85, 1, 24);
    expect(ctx.fillText).toHaveBeenCalledWith('조합', 90, 105);
    expect(ctx.lineTo).toHaveBeenCalledWith(130, 109);
  });
  it('restores context state even when a draw fails', () => {
    const ctx = context();
    ctx.fillText.mockImplementation(() => { throw new Error('draw'); });
    expect(() => paintPage(ctx as unknown as CanvasRenderingContext2D, page())).toThrow('draw');
    expect(ctx.restore).toHaveBeenCalledOnce();
  });
});

describe('IME state', () => {
  it('keeps live Korean syllable updates provisional', () => {
    let state = startComposition();
    for (const text of ['ㅎ', '하', '한']) {
      state = updateComposition(state, text);
      expect(consumeCompositionInput(state, text).commit).toBeNull();
    }
    expect(state).toMatchObject({ active: true, text: '한' });
    expect(initialCompositionState.active).toBe(false);
  });
  it('deduplicates the browser input after compositionend exactly once', () => {
    const ended = endComposition(updateComposition(startComposition(), '한'), '한');
    const duplicate = consumeCompositionInput(ended, '한');
    expect(duplicate.commit).toBeNull();
    expect(consumeCompositionInput(duplicate.state, '한').commit).toBe('한');
  });
  it('allows different text immediately after compositionend', () => {
    expect(consumeCompositionInput(endComposition(startComposition(), '한'), '!').commit).toBe('!');
  });
  it('does not leave cancelled composition active', () => {
    expect(endComposition(startComposition(), '')).toEqual(initialCompositionState);
  });
});

describe('native input surface', () => {
  let root: Root | undefined;
  let host: HTMLDivElement;
  afterEach(async () => {
    if (root) await act(async () => root?.unmount());
    root = undefined;
    host?.remove();
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });
  async function mount(overrides: Partial<Parameters<typeof UnifiedDocCanvas>[0]> = {}) {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    const ctx = context();
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(ctx as unknown as CanvasRenderingContext2D);
    vi.spyOn(HTMLElement.prototype, 'clientWidth', 'get').mockReturnValue(390);
    host = document.createElement('div'); document.body.append(host); root = createRoot(host);
    await act(async () => root?.render(createElement(UnifiedDocCanvas, { pages: [page()], caret: { pageIndex: 0, x: 50, y: 85, w: 1, h: 24 }, ...overrides })));
    return { ctx, input: host.querySelector('textarea')!, canvas: host.querySelector('canvas')! };
  }
  it('fits mobile, caps DPR, and places the native input at the scaled caret', async () => {
    vi.spyOn(window, 'devicePixelRatio', 'get').mockReturnValue(4);
    const { input, canvas } = await mount();
    expect(parseFloat(canvas.style.width)).toBe(358);
    expect(canvas.width).toBe(716);
    expect(parseFloat(input.style.left)).toBeCloseTo(16 + 50 * 0.4475);
    expect(parseFloat(input.style.top)).toBeCloseTo(16 + 85 * 0.4475);
    expect(input.getAttribute('aria-label')).toBe('문서 편집 입력');
    expect(input.autocomplete).toBe('off');
    expect(input.getAttribute('spellcheck')).toBe('false');
    expect(input.value).toBe('\u200b');
    expect(input.selectionStart).toBe(1);
  });
  it('commits Korean composition once and ignores IME navigation keys', async () => {
    const onCommitText = vi.fn(); const onKeyCommand = vi.fn(); const onCompositionChange = vi.fn();
    const { input } = await mount({ onCommitText, onKeyCommand, onCompositionChange });
    await act(async () => {
      input.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
      input.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '한' }));
      input.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter', isComposing: true }));
      input.dispatchEvent(new InputEvent('input', { bubbles: true, data: '한', isComposing: true }));
    });
    expect(onCommitText).not.toHaveBeenCalled(); expect(onKeyCommand).not.toHaveBeenCalled();
    await act(async () => {
      input.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '한' }));
      input.dispatchEvent(new InputEvent('input', { bubbles: true, data: '한', inputType: 'insertFromComposition' }));
    });
    expect(onCommitText.mock.calls).toEqual([['한']]);
    expect(onCompositionChange).toHaveBeenCalledWith('한', true);
    expect(onCompositionChange).toHaveBeenLastCalledWith('', false);
  });
  it('dispatches keyboard and software keyboard deletion commands', async () => {
    const onKeyCommand = vi.fn();
    const { input } = await mount({ onKeyCommand });
    await act(async () => {
      input.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, cancelable: true, key: 'z', metaKey: true, shiftKey: true }));
      input.value = '';
      input.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'deleteContentBackward' }));
    });
    expect(onKeyCommand.mock.calls.map(([event]) => event.command)).toEqual(['redo', 'backspace']);
    expect(input.value).toBe('\u200b');
  });
  it('preserves modifiers on navigation commands', async () => {
    const onKeyCommand = vi.fn();
    const { input } = await mount({ onKeyCommand });
    await act(async () => {
      input.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, cancelable: true, key: 'ArrowLeft', metaKey: true, shiftKey: true }));
    });
    expect(onKeyCommand).toHaveBeenCalledWith(expect.objectContaining({ command: 'left', metaKey: true, shiftKey: true }));
  });
  it('uses plain-text native clipboard events without double insertion', async () => {
    const onCommitText = vi.fn(); const onKeyCommand = vi.fn();
    const { input } = await mount({ selectedText: '선택', onCommitText, onKeyCommand });
    const setData = vi.fn();
    const copy = new Event('copy', { bubbles: true, cancelable: true });
    Object.defineProperty(copy, 'clipboardData', { value: { setData } });
    const paste = new Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(paste, 'clipboardData', { value: { getData: () => '붙여넣기\n본문' } });
    await act(async () => { input.dispatchEvent(copy); input.dispatchEvent(paste); });
    expect(setData).toHaveBeenCalledWith('text/plain', '선택');
    expect(onCommitText.mock.calls).toEqual([['붙여넣기\n본문']]);
    expect(paste.defaultPrevented).toBe(true);
  });
  it('does not mount an editable input in read-only mode', async () => {
    await mount({ readOnly: true });
    expect(host.querySelector('textarea')).toBeNull();
  });
});
