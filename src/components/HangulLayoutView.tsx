import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import type { Editor } from '@tiptap/react';
import { DOMSerializer } from '@tiptap/pm/model';
import { TextSelection } from '@tiptap/pm/state';
import type { PrintTextRun } from '../platform/officeLayout';
import { useElementSize } from '../hooks/useElementSize';
import { usePinchZoom } from '../hooks/usePinchZoom';
import {
  AlertTriangle,
  ChevronLeft,
  ChevronRight,
  Edit3,
  Loader2,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import {
  renderHangulBytesProgressive,
  type HangulRenderedPage,
} from '../platform/rhwpRenderer';

interface HangulLayoutViewProps {
  bytes: Uint8Array;
  format: 'hwp' | 'hwpx';
  isEditedPreview: boolean;
  activeMatchPageIndex: number | null;
  onPagesTextReady?: (pageTexts: string[]) => void;
  onSwitchToEdit: () => void;
  editor?: Editor | null;
  ignoredTexts?: readonly string[];
}

const DEFAULT_PAGE_WIDTH = 793.7;
const MIN_SCALE = 0.4;
const MAX_SCALE = 2.0;

export function HangulLayoutView({
  bytes,
  format,
  isEditedPreview,
  activeMatchPageIndex,
  onPagesTextReady,
  onSwitchToEdit,
  editor,
  ignoredTexts,
}: HangulLayoutViewProps) {
  const scrollerRef = useRef<HTMLDivElement>(null);
  const contentRef = useRef<HTMLDivElement>(null);
  const pageRefs = useRef<Map<number, HTMLDivElement>>(new Map());
  const onPagesTextReadyRef = useRef(onPagesTextReady);
  onPagesTextReadyRef.current = onPagesTextReady;

  const { width: measuredWidth } = useElementSize(scrollerRef, {
    width: typeof window !== 'undefined' ? window.innerWidth : 900,
    height: 0,
  });
  const containerWidth = measuredWidth || (typeof window !== 'undefined' ? window.innerWidth : 900);
  const [zoomMode, setZoomMode] = useState<'fit' | number>('fit');
  const [pages, setPages] = useState<HangulRenderedPage[]>([]);
  const [totalPages, setTotalPages] = useState(0);
  const [engineVersion, setEngineVersion] = useState('');
  const [missingFonts, setMissingFonts] = useState<string[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [currentPage, setCurrentPage] = useState(0);

  useEffect(() => {
    const controller = new AbortController();
    setLoading(true);
    setError(null);
    // Retain painted pages and the live editor while the new layout is computed.
    setMissingFonts([]);

    void renderHangulBytesProgressive(bytes, {
      signal: controller.signal,
      onLikelyMissingFonts: (fonts) => { if (!controller.signal.aborted) setMissingFonts(fonts); },
      onMetadata: (count, ver) => {
        if (controller.signal.aborted) return;
        setTotalPages(count);
        setEngineVersion(ver);
      },
      onPagesChunk: (chunk, count) => {
        if (controller.signal.aborted) return;
        setPages(chunk);
        setTotalPages(count);
        onPagesTextReadyRef.current?.(chunk.map((p) => p.plainText));
      },
    })
      .then((res) => {
        if (controller.signal.aborted) return;
        setPages(res.pages);
        setTotalPages(res.pageCount);
        setEngineVersion(res.version);
        onPagesTextReadyRef.current?.(res.pages.map((p) => p.plainText));
        setLoading(false);
      })
      .catch((err) => {
        if (controller.signal.aborted) return;
        setError((err as Error).message || '한글 원본 양식을 렌더링할 수 없습니다.');
        setLoading(false);
      });

    return () => {
      controller.abort();
    };
  }, [bytes]);

  const computePageScale = useCallback(
    (pageWidth: number): number => {
      if (typeof zoomMode === 'number') {
        return zoomMode;
      }
      const pad = containerWidth < 640 ? 28 : 56;
      const available = Math.max(240, containerWidth - pad);
      return Math.max(0.25, Math.min(1, available / (pageWidth || DEFAULT_PAGE_WIDTH)));
    },
    [containerWidth, zoomMode],
  );

  const primaryScale = useMemo(
    () => computePageScale(pages[0]?.width ?? DEFAULT_PAGE_WIDTH),
    [computePageScale, pages],
  );

  usePinchZoom({
    scrollerRef,
    contentRef,
    currentZoom: primaryScale,
    minZoom: MIN_SCALE,
    maxZoom: MAX_SCALE,
    onCommitZoom: (next) => setZoomMode(next),
  });

  const jumpToPage = useCallback((idx: number) => {
    const clamped = Math.max(0, idx);
    setCurrentPage(clamped);
    pageRefs.current.get(clamped)?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }, []);

  useEffect(() => {
    if (activeMatchPageIndex === null) return;
    setCurrentPage(activeMatchPageIndex);
    pageRefs.current
      .get(activeMatchPageIndex)
      ?.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }, [activeMatchPageIndex]);

  const adjustZoom = (delta: number) => {
    const next = Math.max(MIN_SCALE, Math.min(MAX_SCALE, Math.round((primaryScale + delta) * 100) / 100));
    setZoomMode(next);
  };

  const displayTotal = Math.max(totalPages, pages.length);
  const stillRenderingPages = loading && displayTotal > 0 && pages.length < displayTotal;

  return (
    <div className="flex-1 min-h-0 min-w-0 flex flex-col overflow-hidden bg-[var(--canvas)]">
      {/* Compact Viewer Status & Zoom Bar */}
      <div className="editor-subbar flex items-center justify-between gap-1.5 sm:gap-2 px-2.5 sm:px-3 py-1.5 border-b border-[var(--border)] bg-[var(--surface-muted)] overflow-x-auto shrink-0 text-xs">
        <div className="flex items-center gap-1.5 sm:gap-2 shrink-0">
          <span
            data-testid="hangul-engine-badge"
            className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-medium border ${
              isEditedPreview
                ? 'border-amber-300 dark:border-amber-700 bg-amber-50 dark:bg-amber-950/40 text-amber-800 dark:text-amber-200'
                : 'border-[var(--border)] bg-[var(--surface)] text-[var(--text-secondary)]'
            }`}
          >
            <span>{isEditedPreview ? '편집 미리보기' : '원본 양식'}</span>
            {!isEditedPreview && <span className="hidden sm:inline">({format.toUpperCase()})</span>}
            {engineVersion && <span className="hidden sm:inline">· rhwp {engineVersion}</span>}
          </span>

          {displayTotal > 0 && (
            <div className="flex items-center gap-1 text-[var(--text-secondary)] tabular-nums">
              {displayTotal > 1 && (
                <button
                  type="button"
                  onClick={() => jumpToPage(Math.max(0, currentPage - 1))}
                  disabled={currentPage <= 0}
                  className="toolbar-icon-btn w-6 h-6 disabled:opacity-35"
                  aria-label="이전 쪽"
                  title="이전 쪽"
                >
                  <ChevronLeft className="w-3.5 h-3.5" />
                </button>
              )}
              <span data-testid="hangul-page-indicator" className="px-1 font-medium text-[var(--text-primary)]">
                {Math.min(currentPage + 1, displayTotal)} / {displayTotal}쪽
              </span>
              {displayTotal > 1 && (
                <button
                  type="button"
                  onClick={() => jumpToPage(Math.min(pages.length - 1, currentPage + 1))}
                  disabled={currentPage >= pages.length - 1}
                  className="toolbar-icon-btn w-6 h-6 disabled:opacity-35"
                  aria-label="다음 쪽"
                  title="다음 쪽"
                >
                  <ChevronRight className="w-3.5 h-3.5" />
                </button>
              )}
            </div>
          )}

          {stillRenderingPages && (
            <span className="inline-flex items-center gap-1 text-[11px] text-[var(--text-secondary)]">
              <Loader2 className="w-3 h-3 animate-spin" />
              <span>
                {pages.length}/{displayTotal}쪽
              </span>
            </span>
          )}
        </div>

        <div className="flex items-center gap-1 shrink-0">
          <button
            type="button"
            onClick={() => adjustZoom(-0.15)}
            className="toolbar-icon-btn w-7 h-7"
            title="축소"
            aria-label="축소"
          >
            <ZoomOut className="w-3.5 h-3.5" />
          </button>
          <span className="min-w-[42px] text-center font-mono text-[11px] tabular-nums text-[var(--text-primary)]">
            {Math.round(primaryScale * 100)}%
          </span>
          <button
            type="button"
            onClick={() => adjustZoom(0.15)}
            className="toolbar-icon-btn w-7 h-7"
            title="확대"
            aria-label="확대"
          >
            <ZoomIn className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => setZoomMode('fit')}
            className={`toolbar-btn h-7 px-2 text-[11px] ${zoomMode === 'fit' ? 'active' : ''}`}
            title="화면에 맞추기"
          >
            맞춤
          </button>
        </div>
      </div>

      {missingFonts.length > 0 && !error && (
        <details className="shrink-0 border-b border-[var(--border)] px-3 py-1.5 text-xs text-[var(--text-secondary)]" data-testid="hangul-font-notice">
          <summary className="cursor-pointer">원본 글꼴 {missingFonts.length}개를 찾지 못했습니다</summary>
          <p className="mt-1 break-words">{missingFonts.slice(0, 8).join(', ')}{missingFonts.length > 8 ? ' 외' : ''}</p>
          <p className="mt-1">대체 글꼴 때문에 원본과 다르게 보일 수 있습니다. 원본 글꼴을 설치한 뒤 문서를 다시 열어 보세요.</p>
        </details>
      )}

      {/* Scrollable Rendered Pages */}
      <div
        ref={scrollerRef}
        style={{ touchAction: 'pan-x pan-y' }}
        className="flex-1 min-h-0 overflow-auto px-3 py-4 sm:px-6 sm:py-6"
      >
        <div ref={contentRef} className="flex flex-col items-center gap-5 w-max min-w-full min-h-full">
        {error ? (
          <div
            role="alert"
            data-testid="hangul-layout-error"
            className="max-w-md w-full my-auto rounded-lg border border-rose-300 dark:border-rose-800 bg-[var(--surface)] p-5 shadow-sm text-center space-y-3"
          >
            <AlertTriangle className="w-8 h-8 text-rose-500 mx-auto" />
            <div className="space-y-1">
              <h3 className="text-sm font-semibold text-[var(--text-primary)]">
                원본 양식 렌더링에 실패했습니다
              </h3>
              <p className="text-xs text-[var(--text-secondary)] break-words">{error}</p>
            </div>
            <button
              type="button"
              onClick={onSwitchToEdit}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white hover:opacity-90"
            >
              <Edit3 className="w-3.5 h-3.5" />
              <span>텍스트 편집 모드로 열기</span>
            </button>
          </div>
        ) : loading && pages.length === 0 ? (
          <div
            data-testid="hangul-layout-loading"
            className="my-auto flex flex-col items-center gap-2.5 text-xs text-[var(--text-secondary)] py-12"
          >
            <Loader2 className="w-6 h-6 animate-spin text-[var(--accent)]" />
            <span>한글 원본 양식 렌더링 중…</span>
          </div>
        ) : pages.length === 0 ? (
          <div className="my-auto text-xs text-[var(--text-secondary)] py-12">
            표시할 페이지가 없습니다.
          </div>
        ) : (
          pages.map((page) => {
            const scale = computePageScale(page.width);
            const scaledW = Math.round(page.width * scale);
            const scaledH = Math.round(page.height * scale);
            const isHighlighted = activeMatchPageIndex === page.pageIndex;

            return (
              <div
                key={page.pageIndex}
                ref={(el) => {
                  if (el) pageRefs.current.set(page.pageIndex, el);
                  else pageRefs.current.delete(page.pageIndex);
                }}
                data-testid="hangul-layout-page"
                data-page-index={page.pageIndex}
                onClick={() => setCurrentPage(page.pageIndex)}
                style={{ position: 'relative', width: `${scaledW}px`, height: `${scaledH}px` }}
                className={`hangul-svg-host bg-white text-black shadow-sm border shrink-0 overflow-hidden transition-shadow ${
                  isHighlighted
                    ? 'border-[var(--accent)] ring-2 ring-[var(--accent)]/35'
                    : 'border-[var(--border)]'
                }`}
                aria-label={`${page.pageNumber}페이지`}
              >
                <div className="hangul-svg-inner" dangerouslySetInnerHTML={{ __html: page.svg }} />
                {editor && <HangulLivePage editor={editor} svg={page.svg} width={page.width}
                  scale={scale} ignoredTexts={ignoredTexts} precedingText={pages.slice(0, page.pageIndex).map((p) => p.plainText).join('')} />}
              </div>
            );
          })
        )}
        </div>
      </div>
    </div>
  );
}


export interface LayoutParagraph {
  pos: number;
  text: string;
}
export interface LayoutPaintRun extends PrintTextRun {
  fontSize?: number;
  fontFamily?: string;
  color?: string;
}

export interface MappedLayoutRun extends LayoutPaintRun {
  paragraph: number;
  from: number;
  to: number;
}

/** Match painted runs in document order, retaining offsets in the actual text (including spaces).
 * Whitespace differs between line layout engines, so only matching ignores whitespace.
 * Unmatched page numbers/headers are deliberately not editable body text.
 */
export function mapLayoutTextRuns(
  paragraphs: readonly LayoutParagraph[], runs: readonly LayoutPaintRun[], precedingText = '',
): MappedLayoutRun[] {
  const chars: { paragraph: number; offset: number }[] = [];
  let text = '';
  paragraphs.forEach((paragraph, index) => {
    for (let i = 0; i < paragraph.text.length; i++) {
      if (/\s/u.test(paragraph.text[i])) continue;
      text += paragraph.text[i];
      chars.push({ paragraph: index, offset: i });
    }
  });
  const preceding = precedingText.replace(/\s/gu, '');
  // A page-text extraction can contain headers; only trust an exact body prefix.
  let cursor = preceding && text.startsWith(preceding) ? preceding.length : 0;
  const result: MappedLayoutRun[] = [];
  for (const run of runs) {
    const needle = run.text.replace(/\s/gu, '');
    if (!needle) continue;
    const start = text.indexOf(needle, cursor);
    if (start < 0) continue;
    const first = chars[start];
    const last = chars[start + needle.length - 1];
    if (!first || !last || first.paragraph !== last.paragraph) continue;
    result.push({ ...run, paragraph: first.paragraph, from: first.offset, to: last.offset + 1 });
    cursor = start + needle.length;
  }
  return result;
}

/** Remove declared headers/footers before matching body text. Engines paint them as
 * ordinary runs; otherwise a running title can steal a body's heading address. */
export function bodyLayoutRuns<T extends PrintTextRun>(runs: readonly T[], ignoredTexts: readonly string[] = []): T[] {
  const removed = new Set<number>();
  for (const ignored of ignoredTexts) {
    const needle = ignored.replace(/\s/gu, '');
    if (!needle) continue;
    for (let start = 0; start < runs.length; start++) {
      if (removed.has(start)) continue;
      let text = '';
      let end = start;
      while (end < runs.length && text.length < needle.length) {
        text += runs[end].text.replace(/\s/gu, '');
        end++;
      }
      if (text === needle) {
        for (let i = start; i < end; i++) removed.add(i);
        break;
      }
    }
  }
  return runs.filter((_, index) => !removed.has(index));
}

export function layoutParagraphs(editor: Editor): LayoutParagraph[] {
  const paragraphs: LayoutParagraph[] = [];
  editor.state.doc.descendants((node, pos) => {
    if (node.isTextblock) paragraphs.push({ pos, text: node.textBetween(0, node.content.size, '\n', '\n') });
  });
  return paragraphs;
}

/** Smallest text transaction preserves marks outside the actual edit and uses the shared undo history. */
export function replaceLayoutText(editor: Editor, pos: number, before: string, after: string) {
  let start = 0;
  while (start < before.length && start < after.length && before[start] === after[start]) start++;
  let end = before.length;
  let nextEnd = after.length;
  while (end > start && nextEnd > start && before[end - 1] === after[nextEnd - 1]) { end--; nextEnd--; }
  if (start === end && start === nextEnd) return;
  const tr = editor.state.tr;
  const from = pos + 1 + start;
  const to = pos + 1 + end;
  const inserted = after.slice(start, nextEnd);
  if (inserted.includes('\n')) {
    const marks = tr.doc.resolve(from).marks();
    const nodes = inserted.split('\n').flatMap((part, index) => [
      ...(index ? [editor.schema.nodes.hardBreak.create()] : []),
      ...(part ? [editor.schema.text(part, marks)] : []),
    ]);
    tr.replaceWith(from, to, nodes);
  } else if (nextEnd > start) tr.insertText(inserted, from, to);
  else tr.delete(from, to);
  editor.view.dispatch(tr);
}

export function readLayoutText(node: Node): string {
  if (node.nodeType === Node.TEXT_NODE) return node.textContent ?? '';
  if (node.nodeName === 'BR') return '\n';
  return Array.from(node.childNodes).map(readLayoutText).join('');
}

function selectionOffsets(element: HTMLElement): { anchor: number; head: number } | null {
  const selection = window.getSelection();
  if (!selection?.anchorNode || !selection.focusNode || !element.contains(selection.anchorNode) ||
      !element.contains(selection.focusNode)) return null;
  const offset = (node: Node, end: number) => {
    const range = document.createRange();
    range.selectNodeContents(element);
    range.setEnd(node, end);
    return readLayoutText(range.cloneContents()).length;
  };
  return { anchor: offset(selection.anchorNode, selection.anchorOffset), head: offset(selection.focusNode, selection.focusOffset) };
}

function restoreOffsets(element: HTMLElement, anchor: number, head: number) {
  const point = (offset: number): [Node, number] => {
    const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    let node = walker.nextNode();
    while (node) {
      if (node.nodeType === Node.ELEMENT_NODE) {
        if (node.nodeName === 'BR') {
          const parent = node.parentNode!;
          const index = Array.from(parent.childNodes).indexOf(node as ChildNode);
          if (offset <= 1) return [parent, index + offset];
          offset--;
        }
        node = walker.nextNode();
        continue;
      }
      if (offset <= (node.textContent?.length ?? 0)) return [node, offset];
      offset -= node.textContent?.length ?? 0;
      node = walker.nextNode();
    }
    return [element, element.childNodes.length];
  };
  const [a, ao] = point(anchor);
  const [h, ho] = point(head);
  window.getSelection()?.setBaseAndExtent(a, ao, h, ho);
}

/** Native contenteditable supplies IME, caret, selection and wrapping over the painted paragraph.
 * Every input enters the real TipTap history immediately; only the expensive page rendering is debounced.
 */
export function LiveLayoutLayer({ editor, runs, width, precedingText = '', ignoredTexts }: {
  editor: Editor; runs: readonly LayoutPaintRun[]; width: number; precedingText?: string; ignoredTexts?: readonly string[];
}) {
  const [, refresh] = useState(0);
  const [active, setActive] = useState<number | null>(null);
  const inputRef = useRef<HTMLDivElement>(null);
  const composing = useRef(false);
  const localUpdate = useRef(false);
  const pointerDownRef = useRef(false);
  const caret = useRef<{ anchor: number; head: number } | null>(null);
  useEffect(() => {
    const clearPointer = () => { pointerDownRef.current = false; };
    window.addEventListener('pointerup', clearPointer);
    window.addEventListener('pointercancel', clearPointer);
    return () => {
      window.removeEventListener('pointerup', clearPointer);
      window.removeEventListener('pointercancel', clearPointer);
    };
  }, []);
  const paragraphs = layoutParagraphs(editor);
  let bodyPrefix = precedingText.replace(/\s/gu, '');
  for (const ignored of ignoredTexts ?? []) {
    const text = ignored.replace(/\s/gu, '');
    if (text) bodyPrefix = bodyPrefix.split(text).join('');
  }
  const mapped = mapLayoutTextRuns(paragraphs, bodyLayoutRuns(runs, ignoredTexts), bodyPrefix);
  const regions = new Map<number, { x: number; y: number; right: number; bottom: number; height: number }>();
  mapped.forEach((run) => {
    const prev = regions.get(run.paragraph);
    regions.set(run.paragraph, prev ? { x: Math.min(prev.x, run.x), y: Math.min(prev.y, run.y),
      right: Math.max(prev.right, run.x + run.width), bottom: Math.max(prev.bottom, run.y + run.height),
      height: Math.max(prev.height, run.height) } : { x: run.x, y: run.y, right: run.x + run.width,
      bottom: run.y + run.height, height: run.height });
  });
  const paragraph = paragraphs.find((p) => p.pos === active);
  const paragraphIndex = paragraphs.findIndex((p) => p.pos === active);
  const region = regions.get(paragraphIndex);
  // Keep the active native input mounted even while the engine paints the next revision.
  const lastRegion = useRef(region);
  if (region) lastRegion.current = region;
  const bounds = region ?? lastRegion.current;
  const activeRun = mapped.find((run) => run.paragraph === paragraphIndex);
  const textAlign = paragraph ? editor.state.doc.nodeAt(paragraph.pos)?.attrs.textAlign ?? 'left' : 'left';
  const margin = mapped.length ? Math.min(...mapped.map((run) => run.x)) : 0;
  const editX = bounds && ['center', 'right', 'justify'].includes(textAlign) ? margin : bounds?.x ?? 0;
  let editWidth = bounds ? Math.max(bounds.right - bounds.x, width - editX * 2) : 0;
  if (paragraph && bounds) {
    const resolved = editor.state.doc.resolve(paragraph.pos);
    let inCell = false;
    for (let depth = resolved.depth; depth > 0; depth--) {
      if (['tableCell', 'tableHeader'].includes(resolved.node(depth).type.name)) inCell = true;
    }
    if (inCell) {
      const neighbors = Array.from(regions.values()).filter((box) =>
        box.x > bounds.x && box.y < bounds.bottom && box.bottom > bounds.y);
      editWidth = neighbors.length ? Math.min(...neighbors.map((box) => box.x)) - bounds.x - 4 : bounds.right - bounds.x;
    }
  }

  useEffect(() => {
    const update = () => {
      if (!localUpdate.current && !composing.current) refresh((n) => n + 1);
    };
    const focus = () => {
      requestAnimationFrame(() => {
        const input = inputRef.current;
        if (!input) return;
        const pos = editor.state.selection.$from.before();
        setActive(pos);
        caret.current = { anchor: editor.state.selection.anchor - pos - 1, head: editor.state.selection.head - pos - 1 };
        input.focus();
        restoreOffsets(input, Math.max(0, caret.current.anchor), Math.max(0, caret.current.head));
      });
    };
    editor.on('transaction', update);
    editor.on('focus', focus);
    return () => { editor.off('transaction', update); editor.off('focus', focus); };
  }, [editor]);

  useLayoutEffect(() => {
    const input = inputRef.current;
    if (!input || !paragraph || composing.current) return;
    const node = editor.state.doc.nodeAt(paragraph.pos);
    const holder = document.createElement('div');
    if (node) holder.append(DOMSerializer.fromSchema(editor.schema).serializeFragment(node.content));
    if (input.innerHTML !== holder.innerHTML) {
      input.innerHTML = holder.innerHTML;
      if (document.activeElement === input && caret.current) restoreOffsets(input, caret.current.anchor, caret.current.head);
    }
  });

  const syncSelection = () => {
    const input = inputRef.current;
    if (!input || !paragraph || composing.current) return;
    const offsets = selectionOffsets(input);
    if (!offsets) return;
    caret.current = offsets;
    const max = editor.state.doc.nodeAt(paragraph.pos)?.content.size ?? 0;
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc,
      paragraph.pos + 1 + Math.min(max, offsets.anchor), paragraph.pos + 1 + Math.min(max, offsets.head))));
  };
  const sync = () => {
    const input = inputRef.current;
    if (!input || !paragraph || composing.current) return;
    caret.current = selectionOffsets(input);
    localUpdate.current = true;
    const node = editor.state.doc.nodeAt(paragraph.pos);
    replaceLayoutText(editor, paragraph.pos, node?.textBetween(0, node.content.size, '\n', '\n') ?? '', readLayoutText(input));
    syncSelection();
    localUpdate.current = false;
  };
  const activateParagraph = (index: number, offset: number) => {
    caret.current = { anchor: offset, head: offset };
    flushSync(() => setActive(paragraphs[index].pos));
    if (inputRef.current) {
      inputRef.current.focus();
      restoreOffsets(inputRef.current, offset, offset);
    }
  };

  return <div style={{ position: 'absolute', inset: 0, pointerEvents: 'none', color: 'black' }}>
    {Array.from(regions.entries()).map(([index, box]) => <div key={paragraphs[index].pos}
      role="textbox" aria-label={`문단 ${index + 1} 편집`} tabIndex={0}
      style={{ position: 'absolute', left: box.x, top: box.y, width: Math.max(12, box.right - box.x),
        height: Math.max(14, box.bottom - box.y), pointerEvents: 'auto', cursor: 'text' }}
      onPointerDown={() => { pointerDownRef.current = true; }}
      onFocus={() => {
        if (!pointerDownRef.current && active !== paragraphs[index].pos) {
          activateParagraph(index, paragraphs[index].text.length);
        }
      }}
      onClick={(event) => {
        pointerDownRef.current = false;
        const rect = event.currentTarget.getBoundingClientRect();
        const scale = rect.width / Math.max(1, box.right - box.x);
        const x = box.x + (event.clientX - rect.left) / scale;
        const y = box.y + (event.clientY - rect.top) / scale;
        const painted = mapped.filter((run) => run.paragraph === index).sort((a, b) => {
          const distance = (run: MappedLayoutRun) => Math.abs(y - run.y - run.height / 2) * 1000 +
            Math.max(run.x - x, x - run.x - run.width, 0);
          return distance(a) - distance(b);
        })[0];
        const offset = painted ? painted.from + Math.round(Math.min(1, Math.max(0, (x - painted.x) /
          Math.max(1, painted.width))) * (painted.to - painted.from)) : 0;
        activateParagraph(index, offset);
      }} />)}
    {paragraph && bounds && <div ref={inputRef} contentEditable suppressContentEditableWarning
      role="textbox" aria-label="원본 문단 편집" aria-multiline="true" data-testid="layout-live-editor"
      style={{ position: 'absolute', left: editX, top: bounds.y,
        width: Math.max(12, editWidth),
        minHeight: bounds.bottom - bounds.y, fontSize: activeRun?.fontSize ?? Math.max(8, bounds.height),
        lineHeight: `${bounds.height}px`, whiteSpace: 'pre-wrap', overflowWrap: 'anywhere',
        background: 'white', outline: '1px solid #2563eb', pointerEvents: 'auto', zIndex: 2,
        fontFamily: activeRun?.fontFamily ?? 'inherit', color: activeRun?.color ?? 'black', textAlign }}
      onInput={sync} onMouseUp={syncSelection} onKeyUp={syncSelection}
      onFocus={() => {
        if (inputRef.current && caret.current) restoreOffsets(inputRef.current, caret.current.anchor, caret.current.head);
      }}
      onCompositionStart={() => { composing.current = true; }}
      onCompositionEnd={() => { composing.current = false; sync(); }}
      onBlur={() => { sync(); window.dispatchEvent(new Event('opendocs:flush-layout')); }}
      onPaste={(event) => {
        event.preventDefault();
        document.execCommand('insertText', false, event.clipboardData.getData('text/plain'));
        sync();
      }}
      onKeyDown={(event) => {
        if (composing.current || event.nativeEvent.isComposing) return;
        sync();
        const mod = event.metaKey || event.ctrlKey;
        if (mod && ['z', 'y', 'b', 'i', 'u', 's'].includes(event.key.toLowerCase())) {
          const key = event.key.toLowerCase();
          if (key === 's') { window.dispatchEvent(new Event('opendocs:flush-layout')); return; }
          event.preventDefault();
          if (key === 'z') { if (event.shiftKey) editor.commands.redo(); else editor.commands.undo(); }
          if (key === 'y') editor.commands.redo();
          if (key === 'b') editor.commands.toggleBold();
          if (key === 'i') editor.commands.toggleItalic();
          if (key === 'u') editor.commands.toggleUnderline();
          refresh((n) => n + 1);
        }
        if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key) && editor.state.selection.empty) {
          const backward = event.key === 'ArrowLeft' || event.key === 'ArrowUp';
          const offset = caret.current?.head ?? 0;
          if ((backward && offset === 0) || (!backward && offset === paragraph.text.length)) {
            const next = paragraphs[paragraphIndex + (backward ? -1 : 1)];
            if (next && regions.has(paragraphIndex + (backward ? -1 : 1))) {
              event.preventDefault();
              setActive(next.pos);
              caret.current = { anchor: backward ? next.text.length : 0, head: backward ? next.text.length : 0 };
            }
          }
        }
        if (event.key === 'Enter') {
          event.preventDefault();
          if (event.shiftKey) editor.commands.setHardBreak();
          else editor.commands.splitBlock();
          setActive(editor.state.selection.$from.before());
          caret.current = { anchor: 0, head: 0 };
          window.dispatchEvent(new Event('opendocs:flush-layout'));
        }
        if ((event.key === 'Backspace' && editor.state.selection.empty && caret.current?.head === 0) ||
            (event.key === 'Delete' && editor.state.selection.empty && caret.current?.head === paragraph.text.length)) {
          event.preventDefault();
          if (event.key === 'Backspace') editor.commands.joinBackward();
          else editor.commands.joinForward();
          setActive(editor.state.selection.$from.before());
        }
      }} />}
  </div>;
}

function HangulLivePage({ editor, svg, width, scale, precedingText, ignoredTexts }: {
  editor: Editor; svg: string; width: number; scale: number; precedingText: string; ignoredTexts?: readonly string[];
}) {
  const host = useRef<HTMLDivElement>(null);
  const [runs, setRuns] = useState<LayoutPaintRun[]>([]);
  useLayoutEffect(() => {
    const page = host.current?.parentElement;
    if (!page) return;
    const pageRect = page.getBoundingClientRect();
    setRuns(Array.from(page.querySelectorAll('svg text')).map((text) => {
      const box = text.getBoundingClientRect();
      const computed = getComputedStyle(text);
      const matrix = (text as SVGGraphicsElement).getScreenCTM();
      const fontScale = matrix ? Math.hypot(matrix.a, matrix.b) / scale : 1;
      return { fontFamily: computed.fontFamily, fontSize: parseFloat(computed.fontSize) * fontScale,
        color: computed.fill, text: text.textContent ?? '', x: (box.left - pageRect.left) / scale,
        y: (box.top - pageRect.top) / scale, width: box.width / scale, height: box.height / scale };
    }));
  }, [svg, scale]);
  return <div ref={host} style={{ position: 'absolute', inset: 0, transform: `scale(${scale})`, transformOrigin: 'top left', width }}>
    <LiveLayoutLayer editor={editor} runs={runs} width={width} precedingText={precedingText} ignoredTexts={ignoredTexts} />
  </div>;
}
