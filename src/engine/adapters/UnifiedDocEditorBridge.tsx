import { useEffect, useMemo, useRef, useState } from 'react';
import type { CSSProperties } from 'react';
import { UnifiedDocCanvas } from '../canvas';
import type { KeyCommandEvent } from '../canvas/UnifiedDocCanvas';
import { caretToRect, createDefaultTextMeasure, deleteRange, EngineHistory, findParagraph, getParagraphText, insertTextAtRange, joinWithPreviousParagraph, layoutDocument, moveCaret, pointToCaret, selectionToRects, splitParagraph, toggleMarkInRange } from '../core';
import type { EngineMark, EngineSnapshot } from '../core';
import { createDirtyBlockTracker } from '../index';
import type { EngineCaret, EngineDocument, EngineLayoutResult, EnginePageConfig, EngineParagraphBlock, EngineSelection, EngineTextStyle, TextMeasureFn } from '../types';
import { applyDirtyDocBlocks, richDocToEngineDoc } from './docAdapter';
import type { RichDocModel } from './docAdapter';

export interface DocBridgeState extends EngineSnapshot {
  typingMarks?: Partial<Record<EngineMark, boolean>>;
}

function paragraphs(doc: EngineDocument): EngineParagraphBlock[] {
  return doc.blocks.flatMap(b => b.kind === 'paragraph' ? [b] : b.rows.flatMap(row => row.flatMap(cell => cell.blocks)));
}

function collapsed(selection: EngineSelection): boolean {
  return selection.anchor.blockId === selection.focus.blockId && selection.anchor.offset === selection.focus.offset;
}

function orderedSelection(doc: EngineDocument, selection: EngineSelection): EngineSelection {
  const order = paragraphs(doc).map(p => p.id);
  const a = order.indexOf(selection.anchor.blockId), b = order.indexOf(selection.focus.blockId);
  return a > b || (a === b && selection.anchor.offset > selection.focus.offset) ? { anchor: selection.focus, focus: selection.anchor } : selection;
}

export function createDocBridgeState(doc: EngineDocument): DocBridgeState {
  const first = paragraphs(doc)[0];
  if (!first) throw new RangeError('The document must contain an editable paragraph');
  const caret = { blockId: first.id, offset: 0 };
  return { doc, selection: { anchor: caret, focus: caret } };
}

/** Newline paste and Enter share the same paragraph-splitting command. */
export function insertDocBridgeText(state: DocBridgeState, text: string): DocBridgeState {
  if (!text) return state;
  const selection = orderedSelection(state.doc, state.selection);
  let doc = deleteRange(state.doc, selection), caret = selection.anchor;
  const parts = text.replace(/\r\n?/g, '\n').split('\n');
  parts.forEach((part, index) => {
    if (index) {
      const before = new Set(paragraphs(doc).map(p => p.id));
      doc = splitParagraph(doc, caret);
      caret = { blockId: paragraphs(doc).find(p => !before.has(p.id))!.id, offset: 0 };
    }
    const anchor = caret;
    doc = insertTextAtRange(doc, { anchor, focus: anchor }, part);
    caret = { blockId: anchor.blockId, offset: anchor.offset + part.length };
    if (part) {
      for (const mark of ['bold', 'italic', 'underline'] as const) {
        const desired = state.typingMarks?.[mark];
        if (desired === undefined) continue;
        let offset = 0;
        const run = findParagraph(doc, anchor.blockId)!.runs.find(run => { offset += run.text.length; return offset > anchor.offset; });
        if (Boolean(run?.style[mark]) !== desired) doc = toggleMarkInRange(doc, { anchor, focus: caret }, mark);
      }
    }
  });
  return { ...state, doc, selection: { anchor: caret, focus: caret } };
}

/** Pure command helper used by the interactive bridge and headless unit tests. */
export function executeDocBridgeCommand(state: DocBridgeState, event: KeyCommandEvent, measure?: TextMeasureFn, visualLayout?: EngineLayoutResult): DocBridgeState {
  const { command, shiftKey } = event;
  const { doc, selection } = state;
  const ordered = orderedSelection(doc, selection);
  const collapseAt = (next: EngineDocument, caret: EngineCaret): DocBridgeState => ({ ...state, doc: next, selection: { anchor: caret, focus: caret } });
  if (command === 'select-all') {
    const flow = paragraphs(doc), last = flow.at(-1)!;
    return { ...state, selection: { anchor: { blockId: flow[0].id, offset: 0 }, focus: { blockId: last.id, offset: getParagraphText(last).length } } };
  }
  if (command === 'bold' || command === 'italic' || command === 'underline') {
    if (!collapsed(selection)) return { ...state, doc: toggleMarkInRange(doc, selection, command) };
    const p = findParagraph(doc, selection.focus.blockId)!;
    let at = 0;
    const style = p.runs.find(r => { at += r.text.length; return at >= selection.focus.offset; })?.style;
    return { ...state, typingMarks: { ...state.typingMarks, [command]: !(state.typingMarks?.[command] ?? style?.[command]) } };
  }
  if (command === 'enter') return insertDocBridgeText(state, '\n');
  if (command === 'cut' || command === 'backspace' || command === 'delete') {
    if (!collapsed(selection)) return collapseAt(deleteRange(doc, selection), ordered.anchor);
    if (command === 'cut') return state;
    const caret = selection.focus, text = getParagraphText(doc, caret.blockId);
    if (command === 'backspace' && caret.offset === 0) {
      const next = joinWithPreviousParagraph(doc, caret.blockId);
      if (next === doc || findParagraph(next, caret.blockId)) return state;
      const flow = paragraphs(doc), previous = flow[flow.findIndex(p => p.id === caret.blockId) - 1];
      return collapseAt(next, { blockId: previous.id, offset: getParagraphText(previous).length });
    }
    if (command === 'delete' && caret.offset === text.length) {
      const flow = paragraphs(doc), nextP = flow[flow.findIndex(p => p.id === caret.blockId) + 1];
      if (!nextP) return state;
      const next = joinWithPreviousParagraph(doc, nextP.id);
      return findParagraph(next, nextP.id) ? state : collapseAt(next, caret);
    }
    const next = moveCaret(layoutDocument(doc, measure), caret, command === 'backspace' ? 'left' : 'right', measure);
    return collapseAt(deleteRange(doc, { anchor: caret, focus: next }), command === 'backspace' ? next : caret);
  }
  if (['left', 'right', 'up', 'down', 'home', 'end'].includes(command)) {
    const direction = command as 'left' | 'right' | 'up' | 'down' | 'home' | 'end';
    const caret = !shiftKey && !collapsed(selection) && (direction === 'left' || direction === 'right') ? direction === 'left' ? ordered.anchor : ordered.focus : moveCaret(visualLayout ?? layoutDocument(doc, measure), selection.focus, direction, measure);
    return { ...state, typingMarks: undefined, selection: { anchor: shiftKey ? selection.anchor : caret, focus: caret } };
  }
  return state; // History and native clipboard transfer belong to the bridge/Canvas.
}

export function getChangedDocBlockIds(before: EngineDocument, after: EngineDocument): string[] {
  const previous = new Map(paragraphs(before).map(p => [p.id, p]));
  const current = new Map(paragraphs(after).map(p => [p.id, p]));
  const dirty = new Set<string>();
  for (const id of new Set([...previous.keys(), ...current.keys()])) if (JSON.stringify(previous.get(id)) !== JSON.stringify(current.get(id))) dirty.add(id);
  const tableShape = (doc: EngineDocument) => new Map(doc.blocks.filter(b => b.kind === 'table').map(b => [b.id, JSON.stringify({ ...b, rows: b.rows.map(row => row.map(({ blocks: _blocks, ...cell }) => cell)) })]));
  const a = tableShape(before), b = tableShape(after);
  for (const id of new Set([...a.keys(), ...b.keys()])) if (a.get(id) !== b.get(id)) dirty.add(id);
  return [...dirty];
}

export function getDocBridgeSelectedText(state: DocBridgeState): string {
  const { anchor, focus } = orderedSelection(state.doc, state.selection);
  const flow = paragraphs(state.doc), start = flow.findIndex(p => p.id === anchor.blockId), end = flow.findIndex(p => p.id === focus.blockId);
  return flow.slice(start, end + 1).map(p => getParagraphText(p).slice(p.id === anchor.blockId ? anchor.offset : 0, p.id === focus.blockId ? focus.offset : undefined)).join('\n');
}

export interface UnifiedDocEditorBridgeProps {
  docId: string;
  model: RichDocModel;
  page?: Partial<EnginePageConfig>;
  onChange: (model: RichDocModel) => void;
  onDirtyBlocksChange?: (ids: string[]) => void;
  readOnly?: boolean;
  zoom?: number;
  className?: string;
  style?: CSSProperties;
  measure?: TextMeasureFn;
}

/** Expand whitespace in the shared geometry so paint and hit testing agree. */
function canvasLayout(doc: EngineDocument, measureText: TextMeasureFn) {
  const layout = layoutDocument(doc, measureText);
  const blocks = new Map(paragraphs(doc).map(block => [block.id, block]));
  const spacing = new WeakMap<EngineTextStyle, number>();
  for (const page of layout.pages) for (const line of page.lines) {
    const block = blocks.get(line.blockId);
    const text = layout.paragraphTexts[line.blockId];
    // Final lines and explicit line breaks retain normal word spacing.
    if (block?.align !== 'justify' || line.endOffset >= text.length || text[line.endOffset] === '\n') continue;
    const cell = page.tableBoxes.find(box => line.x >= box.x && line.x < box.x + box.w && line.y >= box.y && line.y < box.y + box.h);
    const right = cell ? cell.x + cell.w - (line.x - cell.x) : doc.page.width - doc.page.marginRight;
    const gapCount = (text.slice(line.startOffset, line.endOffset).trimEnd().match(/[ \t]/g) ?? []).length;
    const lastContent = line.startOffset + text.slice(line.startOffset, line.endOffset).trimEnd().length;
    const trailingWidth = line.runs.reduce((width, run) => width + measureText(run.text.slice(Math.max(0, lastContent - run.startOffset)), run.style), 0);
    const extra = gapCount ? Math.max(0, right - line.x - line.w + trailingWidth) / gapCount : 0;
    if (!extra) continue;
    let x = line.x;
    line.runs = line.runs.flatMap(run => {
      let offset = run.startOffset;
      return (run.text.match(/[^ \t]+|[ \t]/g) ?? []).map(part => {
        const style = { ...run.style };
        const added = offset >= lastContent ? -measureText(part, style) : /^[ \t]$/.test(part) ? extra : 0;
        if (added) spacing.set(style, added);
        const w = measureText(part, style) + added;
        const next = { ...run, style, text: part, x, w, startOffset: offset, endOffset: offset + part.length };
        offset += part.length; x += w;
        return next;
      });
    });
    line.w = x - line.x;
  }
  const measure: TextMeasureFn = (text, style) => measureText(text, style) + (text ? spacing.get(style) ?? 0 : 0);
  return { layout, measure };
}

export function UnifiedDocEditorBridge(props: UnifiedDocEditorBridgeProps) {
  const [state, setState] = useState(() => createDocBridgeState(richDocToEngineDoc(props.docId, props.model, props.page)));
  const current = useRef(state);
  const history = useRef(new EngineHistory(state));
  const tracker = useRef(createDirtyBlockTracker());
  const base = useRef(props.model);
  const identity = useRef(props.docId);
  const emittedHtml = useRef<string | undefined>(undefined);
  const measureText = useMemo(() => props.measure ?? createDefaultTextMeasure(), [props.measure]);
  const { layout, measure } = useMemo(() => canvasLayout(state.doc, measureText), [state.doc, measureText]);
  const pageKey = JSON.stringify(props.page ?? {});
  const previousPage = useRef(pageKey);
  const inputKey = JSON.stringify([props.docId, pageKey, props.model.html, props.model.headerText, props.model.footerText]);
  const previousInput = useRef(inputKey);

  useEffect(() => {
    if (previousInput.current === inputKey) return;
    previousInput.current = inputKey;
    const sameDocument = identity.current === props.docId && previousPage.current === pageKey;
    const sameFurniture = base.current.headerText === props.model.headerText && base.current.footerText === props.model.footerText;
    if (sameDocument && sameFurniture && props.model.html === emittedHtml.current) return;
    const next = createDocBridgeState(richDocToEngineDoc(props.docId, props.model, props.page));
    base.current = props.model; identity.current = props.docId; previousPage.current = pageKey;
    emittedHtml.current = undefined; tracker.current.clear(); history.current.clear(next);
    current.current = next; setState(next);
    props.onDirtyBlocksChange?.([]);
  }, [props.docId, props.model, pageKey, inputKey, props.page, props.onDirtyBlocksChange]);

  function update(next: DocBridgeState, record = true) {
    const before = current.current;
    if (next === before) return;
    current.current = next; setState(next);
    if (next.doc === before.doc) return;
    if (record) history.current.push(next);
    tracker.current.markMany(getChangedDocBlockIds(before.doc, next.doc));
    const ids = tracker.current.getDirtyIds();
    const html = applyDirtyDocBlocks(base.current.html, next.doc, ids);
    emittedHtml.current = html;
    props.onChange({ ...props.model, html, headerText: next.doc.headerText, footerText: next.doc.footerText });
    props.onDirtyBlocksChange?.(ids);
  }

  const caret = caretToRect(layout, state.selection.focus, measure);
  const selection = selectionToRects(layout, state.selection, measure);
  const paragraph = findParagraph(state.doc, state.selection.focus.blockId);
  let offset = 0;
  const compositionStyle = paragraph?.runs.find(run => { offset += run.text.length; return offset >= state.selection.focus.offset; })?.style;

  return <div className={`unified-rich-doc flex flex-col min-w-0 min-h-0 overflow-auto bg-[var(--canvas)] ${props.className ?? ''}`} style={props.style}>
    <style>{`.unified-rich-doc > div { background: var(--canvas, #ececef) !important; }
      .unified-rich-doc canvas { box-shadow: 0 1px 3px #00000014, 0 4px 16px #0000000a; }
      .dark .unified-rich-doc canvas { box-shadow: 0 2px 8px #00000040, 0 8px 24px #00000030; }`}</style>
    <UnifiedDocCanvas pages={layout.pages} measure={measure} caret={caret ? { pageIndex: caret.pageIndex, ...caret.rect } : null}
    selectionRects={selection.map(r => ({ pageIndex: r.pageIndex, ...r.rect }))} selectedText={getDocBridgeSelectedText(state)}
    compositionStyle={compositionStyle ? { ...compositionStyle, ...state.typingMarks } : undefined}
    readOnly={props.readOnly} zoom={props.zoom} padding={12}
    paintOptions={{ borderColor: '#d4d4d8', headerFooterStyle: { fontFamily: 'sans-serif', fontSize: 12, color: '#52525b' } }}
    onCommitText={text => { if (!props.readOnly) update(insertDocBridgeText(current.current, text)); }}
    onKeyCommand={event => {
      if (props.readOnly) return;
      if (event.command === 'undo' || event.command === 'redo') {
        const next = event.command === 'undo' ? history.current.undo() : history.current.redo();
        if (next) update(next, false);
      } else update(executeDocBridgeCommand(current.current, event, measure, layout));
    }}
    onPointerCaret={event => {
      if (props.readOnly) return;
      const caret = pointToCaret(layout, event.pageIndex, event.x, event.y, measure);
      if (!caret) return;
      const anchor = event.phase === 'down' && !event.shiftKey ? caret : current.current.selection.anchor;
      update({ ...current.current, typingMarks: undefined, selection: { anchor, focus: caret } });
    }} />
  </div>;
}

export default UnifiedDocEditorBridge;
