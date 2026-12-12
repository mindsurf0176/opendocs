import { act, createElement } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { UnifiedDocCanvasProps, KeyCommandEvent } from '../canvas/UnifiedDocCanvas';
import { UnifiedDocCanvas as ActualCanvas } from '../canvas/UnifiedDocCanvas';
import { EngineHistory, findParagraph, getParagraphText, insertTextAtRange, splitParagraph } from '../core';
import type { EngineParagraphBlock, EngineSelection } from '../types';
import { applyDirtyDocBlocks, engineDocToHtml, richDocToEngineDoc } from '../adapters/docAdapter';
import type { RichDocModel } from '../adapters/docAdapter';
import { createDocBridgeState, executeDocBridgeCommand, getChangedDocBlockIds, getDocBridgeSelectedText, insertDocBridgeText, UnifiedDocEditorBridge } from '../adapters/UnifiedDocEditorBridge';

const canvas = vi.hoisted(() => ({ props: {} as UnifiedDocCanvasProps, renderReal: false }));
vi.mock('../canvas', () => ({ UnifiedDocCanvas: (props: UnifiedDocCanvasProps) => { canvas.props = props; return canvas.renderReal ? createElement(ActualCanvas, props) : null; } }));

function model(html: string): RichDocModel { return { html, originalFormat: 'docx', warnings: [], headerText: '머리글', footerText: '꼬리글' }; }
function doc(html: string) { return richDocToEngineDoc('test', model(html)); }
function p(html: string): EngineParagraphBlock { return doc(html).blocks[0] as EngineParagraphBlock; }
function range(blockId: string, start: number, end = start): EngineSelection { return { anchor: { blockId, offset: start }, focus: { blockId, offset: end } }; }
function command(name: KeyCommandEvent['command'], shiftKey = false): KeyCommandEvent { return { command: name, shiftKey, metaKey: false, ctrlKey: false, altKey: false }; }
function roundTrip(html: string) { return doc(engineDocToHtml(doc(html))); }

describe('rich document adapter', () => {
  it('assigns deterministic IDs and preserves document furniture/page overrides', () => {
    const input = model('<h1>제목</h1><p>한국어</p><table><tr><td>칸</td></tr></table><p>끝</p>');
    const first = richDocToEngineDoc('id', input, { width: 600 });
    expect(first).toEqual(richDocToEngineDoc('id', input, { width: 600 }));
    expect(first.blocks.map(b => b.id)).toEqual(['b:0', 'b:1', 'tbl:0', 'b:2']);
    expect(first).toMatchObject({ id: 'id', headerText: '머리글', footerText: '꼬리글', page: { width: 600, height: 1122.5 } });
  });
  it.each([1, 2, 3, 4])('round trips heading h%i', level => {
    const html = `<h${level}>한글 제목</h${level}>`;
    expect(roundTrip(html)).toEqual(doc(html));
    expect(p(html).headingLevel).toBe(level);
  });
  it('round trips nested marks, CSS sizes, font family, alignment, line breaks and entities', () => {
    const html = '<p style="text-align:right;line-height:1.8"><strong>굵게 <em><u>기울임</u></em></strong><span style="color:#123456;font-size:18pt;font-family:serif">색 &amp; &lt;문자&gt;</span><br>끝😀</p>';
    expect(roundTrip(html)).toEqual(doc(html));
    expect(p(html).runs.find(r => r.text.startsWith('색'))?.style).toMatchObject({ fontSize: 24, fontFamily: 'serif', color: 'rgb(18, 52, 86)' });
  });
  it('honors inline mark overrides and unbolded heading content', () => {
    const html = '<h2><span style="font-weight:normal">보통</span><b style="font-weight:400">보통2</b><i style="font-style:normal">보통3</i></h2>';
    expect(p(html).runs[0].style.bold).toBe(false);
    expect(p(html).runs[1].style.bold).toBe(false);
    expect(p(html).runs[2].style.italic).toBe(false);
    expect(roundTrip(html)).toEqual(doc(html));
  });
  it.each(['', '<p></p>', '일반 텍스트'])('always exposes an editable paragraph for %j', html => {
    expect(doc(html).blocks[0].kind).toBe('paragraph');
    expect(createDocBridgeState(doc(html)).selection.focus.blockId).toBe('b:0');
  });
  it('ignores comments, scripts, styles and template text', () => {
    expect(getParagraphText(p('<p>안녕<script>bad()</script><style>bad</style><template>bad</template><!-- bad -->하세요</p>'))).toBe('안녕하세요');
  });
  it('round trips merged table cells and multi-paragraph cells', () => {
    const html = '<table><tbody><tr><th colspan="2"><p><b>제목</b></p><p>둘</p></th></tr><tr><td>가</td><td><p>나</p></td></tr></tbody></table>';
    const table = doc(html).blocks[0];
    expect(table.kind).toBe('table');
    if (table.kind !== 'table') throw new Error('Expected table');
    expect(table.colWidthsRatio).toEqual([1, 1]);
    expect(table.rows[0][0]).toMatchObject({ id: 'tbl:0:0:0', colSpan: 2, blocks: [{ id: 'tbl:0:0:0:0' }, { id: 'tbl:0:0:0:1' }] });
    expect(roundTrip(html)).toEqual(doc(html));
  });
  it('escapes markup in text and style attributes on serialization', () => {
    const d = doc('<p>safe</p>'), para = d.blocks[0] as EngineParagraphBlock;
    para.runs[0].text = '<img src=x onerror=bad()> & "한글"';
    para.runs[0].style.fontFamily = '"Arial"';
    const html = engineDocToHtml(d);
    expect(html).toContain('&lt;img');
    expect(html).toContain('&quot;Arial&quot;');
    expect(getParagraphText(roundTrip(html), 'b:0')).toBe(para.runs[0].text);
  });
});

describe('selective source patching', () => {
  const source = '<!-- 앞 -->\n<div data-keep="a > b"><P class=original>첫 &amp; 문단</P>\n<p data-x=2>둘</p></div><!-- 뒤 -->';
  it('returns the exact original when no IDs are dirty', () => {
    expect(applyDirtyDocBlocks(source, doc(source), [])).toBe(source);
  });
  it('retains unknown dirty IDs without altering source', () => {
    expect(applyDirtyDocBlocks(source, doc(source), ['missing'])).toBe(source);
  });
  it('replaces only the dirty paragraph, retaining casing, attributes, entities and whitespace elsewhere', () => {
    const d = insertTextAtRange(doc(source), range('b:1', 1), ' 수정');
    const out = applyDirtyDocBlocks(source, d, ['b:1']);
    expect(out.startsWith(source.slice(0, source.indexOf('<p data-x')))).toBe(true);
    expect(out.endsWith('</div><!-- 뒤 -->')).toBe(true);
    expect(getParagraphText(doc(out), 'b:1')).toBe('둘 수정');
  });
  it('does not confuse comments or script contents with actual block tags', () => {
    const source = '<!-- <p>fake</p> --><script>"<p>fake</p>"</script><p>real</p><p x="a>b">keep</p>';
    const d = insertTextAtRange(doc(source), range('b:0', 4), '!');
    const out = applyDirtyDocBlocks(source, d, ['b:0']);
    expect(out).toContain('<script>"<p>fake</p>"</script>');
    expect(out).toContain('<p x="a>b">keep</p>');
    expect(getParagraphText(doc(out), 'b:0')).toBe('real!');
  });
  it('patches one table paragraph without rebuilding the table or siblings', () => {
    const source = '<table data-original="yes"><tr class="row"><td colspan="2" style="border:1px solid red"><p class="a">가</p><p class="b">나</p></td><td><b>보존</b></td></tr></table>';
    const d = insertTextAtRange(doc(source), range('tbl:0:0:0:0', 1), ' 수정');
    const out = applyDirtyDocBlocks(source, d, ['tbl:0:0:0:0']);
    expect(out).toContain('<table data-original="yes"><tr class="row"><td colspan="2" style="border:1px solid red">');
    expect(out).toContain('<p class="b">나</p>');
    expect(out).toContain('<td><b>보존</b></td>');
    expect(getParagraphText(doc(out), 'tbl:0:0:0:0')).toBe('가 수정');
  });
  it('patches direct-text cells while preserving cell attributes', () => {
    const source = '<table><tr><td class="keep">직접</td><td>보존</td></tr></table>';
    const d = insertTextAtRange(doc(source), range('tbl:0:0:0:0', 2), '!');
    const out = applyDirtyDocBlocks(source, d, ['tbl:0:0:0:0']);
    expect(out).toContain('<td class="keep"><p');
    expect(out).toContain('<td>보존</td>');
    expect(getParagraphText(doc(out), 'tbl:0:0:0:0')).toBe('직접!');
  });
  it('replaces a whole table when its own ID is dirty', () => {
    const source = '<p keep="yes">앞</p><table class="old"><tr><td>가</td></tr></table>';
    const d = doc(source), table = d.blocks[1];
    if (table.kind === 'table') table.rows[0][0].colSpan = 2;
    const out = applyDirtyDocBlocks(source, d, ['tbl:0']);
    expect(out).toContain('<p keep="yes">앞</p>');
    expect(out).toContain('colspan="2"');
    expect(out).not.toContain('class="old"');
  });
  it('inserts a split paragraph beside its source and retains subsequent original blocks', () => {
    const source = '<p class="old">가나다</p>\n<p class="keep">뒤</p>';
    const before = doc(source), next = splitParagraph(before, { blockId: 'b:0', offset: 1 });
    const out = applyDirtyDocBlocks(source, next, getChangedDocBlockIds(before, next));
    expect(doc(out).blocks.map(b => b.kind === 'paragraph' ? getParagraphText(b) : '')).toEqual(['가', '나다', '뒤']);
    expect(out).toContain('\n<p class="keep">뒤</p>');
  });
  it('removes deleted paragraphs and preserves unrelated source blocks', () => {
    const source = '<p>첫</p><p>둘</p><p data-keep=1>셋</p>';
    const before = createDocBridgeState(doc(source));
    before.selection = range('b:1', 0);
    const after = executeDocBridgeCommand(before, command('backspace'));
    const out = applyDirtyDocBlocks(source, after.doc, getChangedDocBlockIds(before.doc, after.doc));
    expect(getParagraphText(doc(out), 'b:0')).toBe('첫둘');
    expect(out).toContain('<p data-keep=1>셋</p>');
    expect(doc(out).blocks).toHaveLength(2);
  });
  it('supports paragraph splits inside a table without changing sibling cells', () => {
    const source = '<table x="keep"><tr><td><p>가나</p></td><td>보존</td></tr></table>';
    const before = doc(source), after = splitParagraph(before, { blockId: 'tbl:0:0:0:0', offset: 1 });
    const out = applyDirtyDocBlocks(source, after, getChangedDocBlockIds(before, after));
    expect(out).toContain('<table x="keep">');
    expect(out).toContain('<td>보존</td>');
    const table = doc(out).blocks[0];
    if (table.kind !== 'table') throw new Error('Expected table');
    expect(table.rows[0][0].blocks.map(getParagraphText)).toEqual(['가', '나']);
  });
  it('materializes an initially empty document on the first edit', () => {
    const state = insertDocBridgeText(createDocBridgeState(doc('')), '한글');
    expect(getParagraphText(doc(applyDirtyDocBlocks('', state.doc, ['b:0'])), 'b:0')).toBe('한글');
  });
});

describe('bridge commands and history', () => {
  it('replaces a reverse selection and collapses the caret after Korean input', () => {
    const state = createDocBridgeState(doc('<p>가나다</p>'));
    state.selection = range('b:0', 3, 1);
    const next = insertDocBridgeText(state, '한글');
    expect(getParagraphText(next.doc, 'b:0')).toBe('가한글');
    expect(next.selection).toEqual(range('b:0', 3));
  });
  it('pastes multiline text as separate paragraphs and normalizes CRLF', () => {
    const state = insertDocBridgeText(createDocBridgeState(doc('<p>끝</p>')), '가\r\n나\r다');
    expect(state.doc.blocks.map(b => b.kind === 'paragraph' ? getParagraphText(b) : '')).toEqual(['가', '나', '다끝']);
  });
  it('extends and collapses keyboard selections and extracts native clipboard text', () => {
    const state = createDocBridgeState(doc('<p>가나다</p>'));
    const next = executeDocBridgeCommand(state, command('right', true));
    expect(getDocBridgeSelectedText(next)).toBe('가');
    expect(executeDocBridgeCommand(next, command('left')).selection).toEqual(range('b:0', 0));
  });
  it('selects all paragraphs including table cells', () => {
    const state = executeDocBridgeCommand(createDocBridgeState(doc('<p>가</p><table><tr><td>나</td></tr></table><p>다</p>')), command('select-all'));
    expect(getDocBridgeSelectedText(state)).toBe('가\n나\n다');
  });
  it.each(['bold', 'italic', 'underline'] as const)('toggles %s on selected text', mark => {
    const state = createDocBridgeState(doc('<p>가나다</p>'));
    state.selection = range('b:0', 1, 2);
    const next = executeDocBridgeCommand(state, command(mark));
    expect(findParagraph(next.doc, 'b:0')?.runs.find(r => r.text === '나')?.style[mark]).toBe(true);
    expect(findParagraph(executeDocBridgeCommand(next, command(mark)).doc, 'b:0')?.runs.find(r => r.text === '나')?.style[mark]).toBe(false);
  });
  it('retains collapsed mark toggles for subsequent typing without marking the document dirty', () => {
    const state = createDocBridgeState(doc('<p>가</p>'));
    const bold = executeDocBridgeCommand(state, command('bold'));
    expect(bold.doc).toBe(state.doc);
    expect(getChangedDocBlockIds(state.doc, bold.doc)).toEqual([]);
    const next = insertDocBridgeText(bold, '굵게');
    expect(findParagraph(next.doc, 'b:0')?.runs.find(r => r.text === '굵게')?.style.bold).toBe(true);
  });
  it('deletes a Unicode code point rather than half a surrogate pair', () => {
    const state = createDocBridgeState(doc('<p>😀가</p>'));
    expect(getParagraphText(executeDocBridgeCommand(state, command('delete')).doc, 'b:0')).toBe('가');
    state.selection = range('b:0', 2);
    expect(getParagraphText(executeDocBridgeCommand(state, command('backspace')).doc, 'b:0')).toBe('가');
  });
  it('splits on Enter and joins on backward/forward deletion', () => {
    const before = createDocBridgeState(doc('<p>가나</p>'));
    before.selection = range('b:0', 1);
    const split = executeDocBridgeCommand(before, command('enter'));
    expect(split.doc.blocks).toHaveLength(2);
    expect(executeDocBridgeCommand(split, command('backspace')).doc.blocks).toHaveLength(1);
    const first = { ...split, selection: range('b:0', 1) };
    expect(getParagraphText(executeDocBridgeCommand(first, command('delete')).doc, 'b:0')).toBe('가나');
  });
  it('does not join text across table boundaries', () => {
    const state = createDocBridgeState(doc('<p>가</p><table><tr><td>나</td><td>다</td></tr></table>'));
    state.selection = range('tbl:0:0:1:0', 0);
    expect(executeDocBridgeCommand(state, command('backspace'))).toBe(state);
    state.selection = range('b:0', 1);
    expect(executeDocBridgeCommand(state, command('delete'))).toBe(state);
  });
  it('cuts selected text and leaves a valid caret', () => {
    const state = createDocBridgeState(doc('<p>가나다</p>'));
    state.selection = range('b:0', 0, 2);
    const next = executeDocBridgeCommand(state, command('cut'));
    expect(getParagraphText(next.doc, 'b:0')).toBe('다');
    expect(next.selection).toEqual(range('b:0', 0));
  });
  it('undoes/redoes commands with immutable history snapshots and drops redo after an edit', () => {
    const initial = createDocBridgeState(doc('<p>원본</p>'));
    const history = new EngineHistory(initial);
    const changed = insertDocBridgeText(initial, '한글');
    history.push(changed);
    expect(history.undo()).toEqual(initial);
    expect(history.redo()).toEqual(changed);
    history.undo(); history.push(insertDocBridgeText(initial, '새'));
    expect(history.canRedo).toBe(false);
    const snapshot = history.snapshot!;
    (snapshot.doc.blocks[0] as EngineParagraphBlock).runs[0].text = '외부변조';
    expect(getParagraphText(history.snapshot!.doc, 'b:0')).toBe('새원본');
  });
});

describe('interactive bridge wiring', () => {
  let root: Root | undefined, host: HTMLDivElement | undefined;
  afterEach(() => { if (root) act(() => root!.unmount()); host?.remove(); root = undefined; host = undefined; canvas.renderReal = false; vi.restoreAllMocks(); });
  function mount(input = model('<p class="keep">원본</p>'), readOnly = false) {
    (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement('div'); document.body.append(host); root = createRoot(host);
    const onChange = vi.fn(), onDirtyBlocksChange = vi.fn();
    const render = (next = input, id = 'doc') => act(() => root!.render(createElement(UnifiedDocEditorBridge, { docId: id, model: next, onChange, onDirtyBlocksChange, readOnly, measure: text => text.length * 10 })));
    render();
    return { onChange, onDirtyBlocksChange, render };
  }
  it('emits updated models, keeps original archive metadata and reports dirty IDs', () => {
    const bytes = new Uint8Array([1, 2]), input = { ...model('<p>원본</p>'), originalBytes: bytes };
    const { onChange, onDirtyBlocksChange } = mount(input);
    act(() => canvas.props.onCommitText?.('한글'));
    expect(onChange).toHaveBeenCalledTimes(1);
    const next = onChange.mock.calls[0][0] as RichDocModel;
    expect(next.originalBytes).toBe(bytes);
    expect(getParagraphText(doc(next.html), 'b:0')).toBe('한글원본');
    expect(onDirtyBlocksChange).toHaveBeenLastCalledWith(['b:0']);
    expect(canvas.props.caret?.x).toBe(92);
  });
  it('connects pointer hit testing, drag selection, mark shortcuts, undo and redo', () => {
    const { onChange } = mount();
    act(() => canvas.props.onPointerCaret?.({ pageIndex: 0, x: 72, y: 75, phase: 'down', shiftKey: false }));
    act(() => canvas.props.onPointerCaret?.({ pageIndex: 0, x: 92, y: 75, phase: 'drag', shiftKey: false }));
    expect(canvas.props.selectedText).toBe('원본');
    expect(canvas.props.selectionRects?.length).toBeGreaterThan(0);
    act(() => canvas.props.onKeyCommand?.(command('bold')));
    expect(onChange.mock.lastCall?.[0].html).toContain('<strong>');
    act(() => canvas.props.onKeyCommand?.(command('undo')));
    expect(getParagraphText(doc(onChange.mock.lastCall![0].html), 'b:0')).toBe('원본');
    act(() => canvas.props.onKeyCommand?.(command('redo')));
    expect(onChange.mock.lastCall?.[0].html).toContain('<strong>');
  });
  it('preserves internal IDs and undo history when the parent echoes its emitted model', () => {
    const { onChange, render } = mount();
    act(() => canvas.props.onCommitText?.('가\n나'));
    render(onChange.mock.lastCall![0]);
    act(() => canvas.props.onCommitText?.('다'));
    expect(getParagraphText(doc(onChange.mock.lastCall![0].html), 'b:1')).toBe('나다원본');
    act(() => canvas.props.onKeyCommand?.(command('undo')));
    expect(getParagraphText(doc(onChange.mock.lastCall![0].html), 'b:1')).toBe('나원본');
  });
  it('replaces state and clears dirty IDs/history on an external document switch', () => {
    const { onChange, onDirtyBlocksChange, render } = mount();
    act(() => canvas.props.onCommitText?.('수정'));
    render(model('<p>다른 문서</p>'), 'other');
    expect(onDirtyBlocksChange).toHaveBeenLastCalledWith([]);
    act(() => canvas.props.onKeyCommand?.(command('undo')));
    expect(onChange).toHaveBeenCalledTimes(1);
    act(() => canvas.props.onCommitText?.('새'));
    expect(getParagraphText(doc(onChange.mock.lastCall![0].html), 'b:0')).toBe('새다른 문서');
  });
  it('accepts an external reset to the original HTML after an emitted change', () => {
    const original = model('<p>원본</p>');
    const { onChange, render } = mount(original);
    act(() => canvas.props.onCommitText?.('수정'));
    render(onChange.mock.lastCall![0]);
    render(original);
    act(() => canvas.props.onCommitText?.('새'));
    expect(getParagraphText(doc(onChange.mock.lastCall![0].html), 'b:0')).toBe('새원본');
  });
  it('previews Korean IME through the real Canvas and commits the final text once', () => {
    canvas.renderReal = true;
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null);
    const { onChange } = mount();
    const input = host!.querySelector('textarea')!;
    act(() => { input.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })); });
    act(() => { input.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: 'ㅎ' })); });
    act(() => { input.dispatchEvent(new InputEvent('input', { bubbles: true, data: 'ㅎ', isComposing: true, inputType: 'insertCompositionText' })); });
    expect(onChange).not.toHaveBeenCalled();
    act(() => { input.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '한글' })); });
    act(() => { input.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '한글' })); });
    act(() => { input.dispatchEvent(new InputEvent('input', { bubbles: true, data: '한글', inputType: 'insertText' })); });
    expect(onChange).toHaveBeenCalledTimes(1);
    expect(getParagraphText(doc(onChange.mock.lastCall![0].html), 'b:0')).toBe('한글원본');
  });
  it('guards all edit callbacks when read only', () => {
    const { onChange } = mount(undefined, true);
    expect(canvas.props.readOnly).toBe(true);
    act(() => { canvas.props.onCommitText?.('무시'); canvas.props.onKeyCommand?.(command('delete')); });
    expect(onChange).not.toHaveBeenCalled();
  });
});
