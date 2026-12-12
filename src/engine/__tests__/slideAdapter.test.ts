import { afterEach, describe, expect, it, vi } from 'vitest';
import { act, createElement } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import type { PresentationModel, SlideData } from '../../types/document';
import { createDirtyBlockTracker } from '../index';
import { engineSlideToPresentationSlide, presentationSlideToEngineSlide } from '../adapters/slideAdapter';
import type { PresentationEngineElement } from '../adapters/slideAdapter';
import { UnifiedSlideEditorBridge } from '../adapters/UnifiedSlideEditorBridge';
import type { UnifiedSlideCanvasProps } from '../slide/UnifiedSlideCanvas';

const canvas = vi.hoisted(() => ({ props: null as UnifiedSlideCanvasProps | null }));
vi.mock('../slide/UnifiedSlideCanvas', () => ({ UnifiedSlideCanvas: (props: UnifiedSlideCanvasProps) => { canvas.props = props; return null; } }));

function fixture(): SlideData {
  return { id: 'slide:1', background: '#123456', notes: '원본 노트', elements: [
    { id: 'text', type: 'text', x: 12.345, y: 23.456, w: 50, h: 20, text: '한글 中文\nEnglish', fontSize: 28, bold: true, italic: true, color: '#abcdef', align: 'right' },
    { id: 'shape', type: 'shape', x: 50, y: 10, w: 25, h: 30, shapeKind: 'ellipse', fill: '#ff0000', borderColor: '#111111', text: '도형', align: 'center' },
    { id: 'table', type: 'table', x: 10, y: 60, w: 80, h: 25, tableRows: [['이름', '값'], ['한글', '42']], fontSize: 16 },
    { id: 'image', type: 'image', x: 0, y: 0, w: 10, h: 10, imageDataUrl: 'data:image/png;base64,AA==' },
  ] };
}

describe('slide model adapter', () => {
  it.each(['16:9', '4:3'] as const)('round trips %s without dirtying or replacing untouched objects', ratio => {
    const base = fixture(), tracker = createDirtyBlockTracker();
    const engine = presentationSlideToEngineSlide(base, ratio);
    expect(engine).toMatchObject({ width: 960, height: ratio === '16:9' ? 540 : 720, background: '#123456' });
    expect(engine.elements[0].x).toBeCloseTo(118.512);
    expect(engine.elements[0].y).toBeCloseTo(23.456 / 100 * engine.height);
    expect(engineSlideToPresentationSlide(base, engine.elements, ratio, tracker)).toBe(base);
    expect(tracker.getDirtyIds()).toEqual([]);
  });

  it.each(['16:9', '4:3'] as const)('converts %s move and resize edits to percentages', ratio => {
    const base = fixture(), engine = presentationSlideToEngineSlide(base, ratio);
    const next = engineSlideToPresentationSlide(base, engine.elements.map((e, i) => i ? e : {
      ...e, x: 240, y: engine.height / 2, w: 480, h: engine.height / 4,
    }), ratio);
    expect(next.elements[0]).toMatchObject({ x: 25, y: 50, w: 50, h: 25 });
    expect(next.elements[1]).toBe(base.elements[1]);
    expect(next.elements[2]).toBe(base.elements[2]);
    expect(next.notes).toBe(base.notes);
    expect(base.elements[0].x).toBe(12.345);
  });

  it('maps text, formatting, shape colors and table contents', () => {
    const engine = presentationSlideToEngineSlide(fixture(), '16:9');
    expect(engine.elements[0]).toMatchObject({ kind: 'text', text: '한글 中文\nEnglish', style: { fontSize: 28, bold: true, italic: true, color: '#abcdef', align: 'right' } });
    expect(engine.elements[1]).toMatchObject({ kind: 'shape', shape: 'ellipse', fill: '#ff0000', stroke: '#111111', style: { align: 'center' } });
    expect(engine.elements[2]).toMatchObject({ kind: 'table', rows: [['이름', '값'], ['한글', '42']] });
  });

  it('copies table rows in both directions without mutating the source', () => {
    const base = fixture(), engine = presentationSlideToEngineSlide(base, '16:9');
    engine.elements[2].rows![1][1] = '수정';
    const next = engineSlideToPresentationSlide(base, engine.elements, '16:9');
    expect(next.elements[2].tableRows![1][1]).toBe('수정');
    expect(base.elements[2].tableRows![1][1]).toBe('42');
    engine.elements[2].rows![1][1] = '재수정';
    expect(next.elements[2].tableRows![1][1]).toBe('수정');
  });

  it('marks only changed text and table elements dirty', () => {
    const base = fixture(), tracker = createDirtyBlockTracker();
    const engine = presentationSlideToEngineSlide(base, '16:9');
    engine.elements[0].text = '새 텍스트'; engine.elements[2].rows![0][0] = '새 셀';
    const next = engineSlideToPresentationSlide(base, engine.elements, '16:9', tracker);
    expect(next.elements[0].text).toBe('새 텍스트');
    expect(next.elements[1]).toBe(base.elements[1]);
    expect(tracker.getDirtyIds()).toEqual(['slide:1:text', 'slide:1:table']);
    tracker.clear();
    engineSlideToPresentationSlide(next, engine.elements, '16:9', tracker);
    expect(tracker.hasChanges()).toBe(false);
  });

  it('retains absent defaults and roundRect metadata during geometry edits', () => {
    const base: SlideData = { ...fixture(), elements: [{ id: 'r', type: 'shape', x: 0, y: 0, w: 20, h: 20, shapeKind: 'roundRect' }] };
    const engine = presentationSlideToEngineSlide(base, '16:9'); engine.elements[0].x = 96;
    const next = engineSlideToPresentationSlide(base, engine.elements, '16:9');
    expect(next.elements[0]).toEqual({ ...base.elements[0], x: 10 });
    expect(next.elements[0]).not.toHaveProperty('fontSize');
  });

  it('writes edited styles and shape properties while retaining unrelated fields', () => {
    const base = fixture(), engine = presentationSlideToEngineSlide(base, '16:9');
    engine.elements[0].style = { ...engine.elements[0].style, fontSize: 32, bold: false, italic: false, align: 'left', color: '#112233' };
    engine.elements[1].fill = '#ffffff'; engine.elements[1].stroke = '#000000'; engine.elements[1].shape = 'rect';
    const next = engineSlideToPresentationSlide(base, engine.elements, '16:9');
    expect(next.elements[0]).toMatchObject({ fontSize: 32, bold: false, italic: false, align: 'left', color: '#112233' });
    expect(next.elements[1]).toMatchObject({ shapeKind: 'rect', fill: '#ffffff', borderColor: '#000000', text: '도형' });
  });

  it('preserves images omitted by the engine and marks deletions dirty', () => {
    const base = fixture(), tracker = createDirtyBlockTracker();
    const next = engineSlideToPresentationSlide(base, [], '16:9', tracker);
    expect(next.elements).toEqual([base.elements[3]]); expect(next.elements[0]).toBe(base.elements[3]);
    expect(tracker.getDirtyIds()).toEqual(['slide:1:text', 'slide:1:shape', 'slide:1:table']);
  });

  it('accepts added elements and tracks their ids', () => {
    const base = fixture(), engine = presentationSlideToEngineSlide(base, '4:3'), tracker = createDirtyBlockTracker();
    const added: PresentationEngineElement = { id: 'new', kind: 'text', x: 96, y: 72, w: 192, h: 144, text: '추가', style: { align: 'center' } };
    const next = engineSlideToPresentationSlide(base, [...engine.elements, added], '4:3', tracker);
    expect(next.elements.at(-1)).toMatchObject({ id: 'new', type: 'text', x: 10, y: 10, w: 20, h: 20, text: '추가', align: 'center' });
    expect(tracker.getDirtyIds()).toEqual(['slide:1:new']);
  });
});

describe('slide editor bridge', () => {
  let root: Root | undefined, host: HTMLDivElement | undefined;
  afterEach(() => { act(() => root?.unmount()); host?.remove(); root = undefined; host = undefined; canvas.props = null; });
  function mount(model: PresentationModel, readOnly = false) {
    Object.assign(globalThis, { IS_REACT_ACT_ENVIRONMENT: true });
    const tracker = createDirtyBlockTracker(), onChange = vi.fn();
    host = document.createElement('div'); document.body.append(host); root = createRoot(host);
    act(() => root!.render(createElement(UnifiedSlideEditorBridge, { model, tracker, onChange, readOnly })));
    return { tracker, onChange, host };
  }
  function model(): PresentationModel { return { aspectRatio: '16:9', activeSlideIndex: 0, slides: [fixture(), { ...fixture(), id: 'slide:2' }], inPlaceLayoutPatched: true }; }

  it('emits edits against the latest model and tracks only the affected element', () => {
    const initial = model(), { tracker, onChange } = mount(initial);
    const slide = canvas.props!.slide;
    act(() => canvas.props!.onChange!({ ...slide, elements: slide.elements.map((e, i) => i ? e : { ...e, text: '변경' }) }));
    act(() => canvas.props!.onChange!({ ...slide, elements: slide.elements.map((e, i) => i ? e : { ...e, text: '변경', x: 96 }) }));
    const next = onChange.mock.calls.at(-1)![0] as PresentationModel;
    expect(next.slides[0].elements[0]).toMatchObject({ text: '변경', x: 10 });
    expect(next.slides[1]).toBe(initial.slides[1]); expect(next.inPlaceLayoutPatched).toBe(false);
    expect(tracker.getDirtyIds()).toEqual(['slide:1:text']);
  });

  it('navigates without dirtying content or resetting package metadata', () => {
    const { host, tracker, onChange } = mount(model());
    const buttons = host.querySelectorAll('button'); expect(buttons[0].disabled).toBe(true);
    act(() => buttons[1].click());
    expect(onChange.mock.calls[0][0]).toMatchObject({ activeSlideIndex: 1, inPlaceLayoutPatched: true });
    expect(tracker.hasChanges()).toBe(false);
  });

  it('offers editable cells for the selected table and persists cell edits', () => {
    const { host, tracker, onChange } = mount(model());
    act(() => canvas.props!.onSelectionChange!('table'));
    const input = host.querySelector('textarea')!;
    expect(input.getAttribute('aria-label')).toBe('표 1행 1열');
    const setter = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!;
    act(() => { setter.call(input, '수정된 셀'); input.dispatchEvent(new Event('input', { bubbles: true })); });
    expect(onChange.mock.calls.at(-1)![0].slides[0].elements[2].tableRows[0][0]).toBe('수정된 셀');
    expect(tracker.getDirtyIds()).toEqual(['slide:1:table']);
  });

  it('blocks edits in read-only mode', () => {
    const { tracker, onChange } = mount(model(), true);
    expect(canvas.props!.readOnly).toBe(true);
    act(() => canvas.props!.onChange!({ ...canvas.props!.slide, elements: [] }));
    expect(onChange).not.toHaveBeenCalled(); expect(tracker.hasChanges()).toBe(false);
  });

  it('handles an empty deck with disabled navigation', () => {
    const { host } = mount({ aspectRatio: '4:3', activeSlideIndex: 5, slides: [] });
    expect(host.textContent).toContain('슬라이드가 없습니다.');
    expect([...host.querySelectorAll('button')].every(button => button.disabled)).toBe(true);
    expect(canvas.props).toBeNull();
  });
});
