import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import type { CSSProperties, KeyboardEvent as ReactKeyboardEvent } from 'react';
import type { EngineDocument, EngineLayoutResult, EngineRect, EngineTextStyle, LayoutPageBox, TextMeasureFn } from '../types';
import { canvasFont, computeFitScale, paintPage } from './paint';
import type { PaintPageOptions } from './paint';

export interface PageRect extends EngineRect { pageIndex: number }
export type CanvasKeyCommand = 'left' | 'right' | 'up' | 'down' | 'home' | 'end' | 'enter' | 'backspace' | 'delete' | 'undo' | 'redo' | 'bold' | 'italic' | 'underline' | 'select-all' | 'copy' | 'cut' | 'paste';
export interface KeyCommandEvent {
  command: CanvasKeyCommand;
  shiftKey: boolean;
  altKey: boolean;
  metaKey: boolean;
  ctrlKey: boolean;
}
export interface PointerCaretEvent {
  pageIndex: number;
  x: number;
  y: number;
  phase: 'down' | 'drag' | 'up';
  shiftKey: boolean;
}
export type CanvasEditEvent = { type: 'commit-text'; text: string } | { type: 'key-command'; event: KeyCommandEvent } | { type: 'composition'; text: string; active: boolean };

export interface CompositionState { active: boolean; text: string; pendingInput: string | null }
export const initialCompositionState: CompositionState = { active: false, text: '', pendingInput: null };
// A preceding character lets software keyboards issue backspace at a collapsed caret.
const INPUT_SENTINEL = '\u200b';
function resetProxy(input: HTMLTextAreaElement, text = '') {
  input.value = text || INPUT_SENTINEL;
  input.setSelectionRange(text ? 0 : 1, text ? text.length : 1);
}
export function startComposition(): CompositionState { return { active: true, text: '', pendingInput: null }; }
export function updateComposition(state: CompositionState, text: string): CompositionState { return { ...state, active: true, text }; }
export function endComposition(_state: CompositionState, text: string): CompositionState {
  return { active: false, text: '', pendingInput: text || null };
}
/** Some browsers emit a final input after compositionend; never insert it twice. */
export function consumeCompositionInput(state: CompositionState, text: string): { state: CompositionState; commit: string | null } {
  if (state.active) return { state, commit: null };
  return { state: { ...state, pendingInput: null }, commit: state.pendingInput === text ? null : text };
}

export interface UnifiedDocCanvasProps {
  pages?: readonly LayoutPageBox[];
  document?: EngineDocument;
  layout?: (document: EngineDocument, measure?: TextMeasureFn) => EngineLayoutResult;
  measure?: TextMeasureFn;
  caret?: PageRect | null;
  selectionRects?: readonly PageRect[];
  /** Core-provided selected plain text backs native copy/cut. */
  selectedText?: string;
  compositionStyle?: EngineTextStyle;
  paintOptions?: Omit<PaintPageOptions, 'caret' | 'caretVisible' | 'selectionRects' | 'composition'>;
  padding?: number;
  pageGap?: number;
  zoom?: number;
  maxDevicePixelRatio?: number;
  readOnly?: boolean;
  className?: string;
  style?: CSSProperties;
  onCommitText?: (text: string) => void;
  onCompositionChange?: (text: string, active: boolean) => void;
  onKeyCommand?: (event: KeyCommandEvent) => void;
  onPointerCaret?: (event: PointerCaretEvent) => void;
  onPointDown?: (event: PointerCaretEvent) => void;
  onPointDrag?: (event: PointerCaretEvent) => void;
  onEdit?: (event: CanvasEditEvent) => void;
}

function keyboardCommand(event: ReactKeyboardEvent<HTMLTextAreaElement>): CanvasKeyCommand | undefined {
  if (event.metaKey || event.ctrlKey) {
    const key = event.key.toLowerCase();
    if (key === 'z') return event.shiftKey ? 'redo' : 'undo';
    if (key === 'y') return 'redo';
    const shortcut = ({ b: 'bold', i: 'italic', u: 'underline', a: 'select-all', c: 'copy', x: 'cut', v: 'paste' } as const)[key as 'b'];
    if (shortcut) return shortcut;
  }
  return ({ ArrowLeft: 'left', ArrowRight: 'right', ArrowUp: 'up', ArrowDown: 'down', Home: 'home', End: 'end', Enter: 'enter', Backspace: 'backspace', Delete: 'delete' } as const)[event.key as 'Home'];
}

/** The core supplies geometry and owns document mutations; this surface owns only input/paint state. */
export function UnifiedDocCanvas(props: UnifiedDocCanvasProps) {
  const { padding = 16, pageGap = 24, zoom = 1, readOnly = false, selectedText = '' } = props;
  const hostRef = useRef<HTMLDivElement>(null);
  const proxyRef = useRef<HTMLTextAreaElement>(null);
  const canvases = useRef(new Map<number, HTMLCanvasElement>());
  const dragging = useRef<{ pointerId: number; pageIndex: number } | null>(null);
  const compositionRef = useRef<CompositionState>(initialCompositionState);
  const [composition, setComposition] = useState(initialCompositionState);
  const [containerWidth, setContainerWidth] = useState(0);
  const [focused, setFocused] = useState(false);
  const [blink, setBlink] = useState(true);
  const [dpr, setDpr] = useState(1);
  const pages = useMemo(() => props.pages ?? (props.document && props.layout ? props.layout(props.document, props.measure).pages : []), [props.pages, props.document, props.layout, props.measure]);
  const widestPage = Math.max(1, ...pages.map(page => page.width));
  const inset = Number.isFinite(padding) ? Math.max(0, padding) : 0;
  const fit = computeFitScale(widestPage, containerWidth, inset);
  const scale = fit * (Number.isFinite(zoom) ? Math.max(0, Math.min(1, zoom)) : 1);
  const cap = Math.max(1, Math.min(3, props.maxDevicePixelRatio ?? 2));
  const pixelRatio = Math.max(1, Math.min(cap, dpr));
  const pageOffsets = new Map<number, number>();
  let nextTop = inset;
  for (const page of pages) { pageOffsets.set(page.pageIndex, nextTop); nextTop += page.height * scale + pageGap; }
  const activePage = pages.find(page => page.pageIndex === props.caret?.pageIndex);
  const caret = props.caret;
  const proxyLeft = caret && activePage ? (containerWidth - activePage.width * scale) / 2 + caret.x * scale : inset;
  const proxyTop = caret ? (pageOffsets.get(caret.pageIndex) ?? inset) + caret.y * scale : inset;

  useLayoutEffect(() => {
    const host = hostRef.current;
    if (!host) return;
    const resize = () => { setContainerWidth(host.clientWidth); setDpr(window.devicePixelRatio || 1); };
    resize();
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(resize);
    observer?.observe(host);
    window.addEventListener('resize', resize);
    return () => { observer?.disconnect(); window.removeEventListener('resize', resize); };
  }, []);

  useEffect(() => {
    setBlink(true);
    if (!focused || composition.active) return;
    const timer = window.setInterval(() => setBlink(value => !value), 530);
    return () => window.clearInterval(timer);
  }, [focused, composition.active, caret?.pageIndex, caret?.x, caret?.y]);

  useLayoutEffect(() => {
    if (compositionRef.current.active || !proxyRef.current) return;
    resetProxy(proxyRef.current, selectedText);
  }, [selectedText, caret]);

  useLayoutEffect(() => {
    for (const page of pages) {
      const canvas = canvases.current.get(page.pageIndex);
      const ctx = canvas?.getContext('2d');
      if (!canvas || !ctx || scale <= 0) continue;
      canvas.width = Math.ceil(page.width * scale * pixelRatio);
      canvas.height = Math.ceil(page.height * scale * pixelRatio);
      ctx.setTransform(scale * pixelRatio, 0, 0, scale * pixelRatio, 0, 0);
      let preview: PaintPageOptions['composition'];
      if (caret?.pageIndex === page.pageIndex && composition.active && composition.text) {
        const style = props.compositionStyle ?? { fontFamily: 'sans-serif', fontSize: caret.h * 0.75 };
        ctx.font = canvasFont(style);
        const width = props.measure?.(composition.text, style) ?? ctx.measureText(composition.text).width;
        preview = { text: composition.text, style, rect: { ...caret, w: Math.max(caret.w, width) } };
      }
      paintPage(ctx, page, { ...props.paintOptions, selectionRects: props.selectionRects?.filter(rect => rect.pageIndex === page.pageIndex), caret: caret?.pageIndex === page.pageIndex ? caret : null, caretVisible: focused && blink && !readOnly && !composition.active, composition: preview });
    }
  }, [pages, scale, pixelRatio, caret, focused, blink, readOnly, composition, props.paintOptions, props.selectionRects, props.compositionStyle, props.measure]);

  function commit(text: string) {
    if (!text || readOnly) return;
    props.onCommitText?.(text);
    props.onEdit?.({ type: 'commit-text', text });
    setBlink(true);
  }
  function emitCommand(command: CanvasKeyCommand, modifiers: Partial<KeyCommandEvent> = {}) {
    if (readOnly) return;
    const event: KeyCommandEvent = { command, shiftKey: false, altKey: false, metaKey: false, ctrlKey: false, ...modifiers };
    props.onKeyCommand?.(event);
    props.onEdit?.({ type: 'key-command', event });
  }
  function changeComposition(state: CompositionState) {
    compositionRef.current = state;
    setComposition(state);
    props.onCompositionChange?.(state.text, state.active);
    props.onEdit?.({ type: 'composition', text: state.text, active: state.active });
  }
  function point(event: React.PointerEvent<HTMLCanvasElement>, page: LayoutPageBox, phase: PointerCaretEvent['phase']) {
    const hitPage = phase === 'down' ? page : pages.find(candidate => {
      const bounds = canvases.current.get(candidate.pageIndex)?.getBoundingClientRect();
      return bounds && event.clientY >= bounds.top && event.clientY <= bounds.bottom;
    }) ?? page;
    const rect = (canvases.current.get(hitPage.pageIndex) ?? event.currentTarget).getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return;
    const position: PointerCaretEvent = { pageIndex: hitPage.pageIndex, x: Math.max(0, Math.min(hitPage.width, (event.clientX - rect.left) * hitPage.width / rect.width)), y: Math.max(0, Math.min(hitPage.height, (event.clientY - rect.top) * hitPage.height / rect.height)), phase, shiftKey: event.shiftKey };
    props.onPointerCaret?.(position);
    if (phase === 'down') props.onPointDown?.(position);
    if (phase === 'drag') props.onPointDrag?.(position);
  }

  return <div ref={hostRef} className={props.className} style={{ ...props.style, position: 'relative', width: '100%', minWidth: 0, boxSizing: 'border-box', padding: inset, display: 'flex', flexDirection: 'column', alignItems: 'center', gap: pageGap, background: '#e5e7eb' }}>
    {pages.map(page => <canvas key={page.pageIndex} ref={node => { if (node) canvases.current.set(page.pageIndex, node); else canvases.current.delete(page.pageIndex); }}
      role="img" aria-label={`문서 ${page.pageIndex + 1}페이지`}
      style={{ display: 'block', flexShrink: 0, width: page.width * scale, height: page.height * scale, maxWidth: '100%', touchAction: readOnly ? 'auto' : 'pan-y', background: '#fff' }}
      onPointerDown={event => {
        if (readOnly || !event.isPrimary || event.button !== 0) return;
        event.preventDefault();
        dragging.current = { pointerId: event.pointerId, pageIndex: page.pageIndex };
        event.currentTarget.setPointerCapture?.(event.pointerId);
        point(event, page, 'down');
        proxyRef.current?.focus({ preventScroll: true });
      }}
      onPointerMove={event => {
        if (dragging.current?.pointerId !== event.pointerId) return;
        point(event, page, 'drag');
      }}
      onPointerUp={event => { if (dragging.current?.pointerId !== event.pointerId) return; dragging.current = null; point(event, page, 'up'); event.currentTarget.releasePointerCapture?.(event.pointerId); }}
      onPointerCancel={() => { dragging.current = null; }} onLostPointerCapture={() => { dragging.current = null; }}
    />)}
    {!readOnly && <textarea ref={proxyRef} aria-label="문서 편집 입력" autoComplete="off" autoCorrect="off" autoCapitalize="off" spellCheck={false}
      style={{ position: 'absolute', left: proxyLeft, top: proxyTop, width: 1, height: Math.max(1, (caret?.h ?? 20) * scale), padding: 0, border: 0, resize: 'none', opacity: 0.01, color: 'transparent', caretColor: 'transparent', background: 'transparent', fontSize: 16, overflow: 'hidden', pointerEvents: 'none' }}
      onFocus={() => setFocused(true)} onBlur={() => setFocused(false)}
      onKeyDown={event => {
        if (event.nativeEvent.isComposing || compositionRef.current.active || event.keyCode === 229) return;
        compositionRef.current = { ...compositionRef.current, pendingInput: null };
        const command = keyboardCommand(event);
        if (!command || command === 'copy' || command === 'cut' || command === 'paste') return;
        event.preventDefault();
        emitCommand(command, { shiftKey: event.shiftKey, altKey: event.altKey, metaKey: event.metaKey, ctrlKey: event.ctrlKey });
      }}
      onCompositionStart={() => changeComposition(startComposition())}
      onCompositionUpdate={event => changeComposition(updateComposition(compositionRef.current, event.data))}
      onCompositionEnd={event => {
        changeComposition(endComposition(compositionRef.current, event.data));
        commit(event.data);
        resetProxy(event.currentTarget);
      }}
      onInput={event => {
        const native = event.nativeEvent as InputEvent;
        if (compositionRef.current.active || native.isComposing) return;
        const text = native.data ?? event.currentTarget.value.replace(INPUT_SENTINEL, '');
        const result = consumeCompositionInput(compositionRef.current, text);
        compositionRef.current = result.state;
        if (native.inputType === 'deleteContentBackward') emitCommand('backspace');
        else if (native.inputType === 'deleteContentForward') emitCommand('delete');
        else if (native.inputType === 'insertLineBreak' || native.inputType === 'insertParagraph') emitCommand('enter');
        else if (native.inputType === 'historyUndo') emitCommand('undo');
        else if (native.inputType === 'historyRedo') emitCommand('redo');
        else if (result.commit) commit(result.commit);
        resetProxy(event.currentTarget);
      }}
      onCopy={event => { event.preventDefault(); event.clipboardData.setData('text/plain', selectedText); emitCommand('copy'); }}
      onCut={event => { event.preventDefault(); event.clipboardData.setData('text/plain', selectedText); emitCommand('cut'); }}
      onPaste={event => { event.preventDefault(); emitCommand('paste'); commit(event.clipboardData.getData('text/plain')); }}
    />}
  </div>;
}
