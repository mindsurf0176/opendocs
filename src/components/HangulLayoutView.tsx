import { DeferredLayoutPage } from './LayoutViewShell';
import { useDocumentFonts } from '../hooks/useDocumentFonts';
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import { OriginalInputTools } from './OriginalInputTools';
import { letterEdges, measuredPaintEdges, nearestLetterEdge, paintedLineMetrics } from './originalInputMetrics';
import type { Editor } from '@tiptap/react';
import { DOMSerializer } from '@tiptap/pm/model';
import { TextSelection } from '@tiptap/pm/state';
import type { NativeRich } from '../formats/nativeRich';
import { textChange, validOffset } from '../formats/nativeText';
import { sourceKey, type HangulSession, type HangulSource } from '../platform/hangulSession';
import { layoutHit, layoutPoint } from '../platform/layoutHit';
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
  native?: NativeRich;
  formMode?: boolean;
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
  native,
  formMode,
}: HangulLayoutViewProps) {
  const fonts = useDocumentFonts();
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
  const [session, setSession] = useState<HangulSession>();
  const addressed = !!native;
  const [totalPages, setTotalPages] = useState(0);
  const [engineVersion, setEngineVersion] = useState('');
  const [missingFonts, setMissingFonts] = useState<string[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [currentPage, setCurrentPage] = useState(0);

  // Keep SVG and its hit-test session together until the replacement is ready.
  // Mounting just the first chunk again would drop a focused editor on later pages.
  const paintedController = useRef<AbortController | null>(null);
  useEffect(() => () => {
    paintedController.current?.abort();
    paintedController.current = null;
  }, []);

  useEffect(() => {
    const controller = new AbortController();
    const replacing = !!paintedController.current;
    let complete = false;
    let nextSession: HangulSession | undefined;
    const publish = (chunk: HangulRenderedPage[]) => {
      if (paintedController.current !== controller) {
        paintedController.current?.abort();
        paintedController.current = controller;
        setSession(nextSession);
      }
      setPages(chunk);
      onPagesTextReadyRef.current?.(chunk.map((p) => p.plainText));
    };
    setLoading(true);
    setError(null);

    void renderHangulBytesProgressive(bytes, {
      signal: controller.signal,
      onSession: addressed ? (value) => { nextSession = value; } : undefined,
      onLikelyMissingFonts: (fonts) => { if (!controller.signal.aborted) setMissingFonts(fonts); },
      onMetadata: (count, ver) => {
        if (controller.signal.aborted) return;
        setTotalPages(count);
        setEngineVersion(ver);
      },
      onPagesChunk: (chunk, count) => {
        if (controller.signal.aborted) return;
        if (!replacing) publish(chunk);
        setTotalPages(count);
      },
    })
      .then((res) => {
        if (controller.signal.aborted) return;
        complete = true;
        publish(res.pages);
        setTotalPages(res.pageCount);
        setEngineVersion(res.version);
        setLoading(false);
      })
      .catch((err) => {
        if (controller.signal.aborted) return;
        paintedController.current?.abort();
        paintedController.current = null;
        setError((err as Error).message || '한글 원본 양식을 렌더링할 수 없습니다.');
        setLoading(false);
      });

    return () => {
      if (paintedController.current !== controller || !complete) controller.abort();
    };
  }, [bytes, addressed, fonts]);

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
            aria-label="화면에 맞추기"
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
          <p className="mt-1">대체 글꼴 때문에 줄바꿈이 달라질 수 있습니다.</p>
          <button className="toolbar-btn mt-1" type="button" onClick={() => window.dispatchEvent(new Event('opendocs:fonts'))}>
            원본 글꼴 추가
          </button>
        </details>
      )}

      {/* Scrollable Rendered Pages */}
      <div
        ref={scrollerRef}
        data-layout-scroller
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
              <DeferredLayoutPage
                key={page.pageIndex}
                pageRef={(el) => {
                  if (el) pageRefs.current.set(page.pageIndex, el);
                  else pageRefs.current.delete(page.pageIndex);
                }}
                data-testid="hangul-layout-page"
                data-page-index={page.pageIndex}
                onClick={() => setCurrentPage(page.pageIndex)}
                style={{ position: 'relative', width: `${scaledW}px`, height: `${scaledH}px` }}
                className={`hangul-svg-host bg-white text-black shadow-sm shrink-0 overflow-hidden transition-shadow ${
                  isHighlighted
                    ? 'ring-2 ring-[var(--accent)]/35'
                    : 'ring-1 ring-[var(--border)]'
                }`}
                aria-label={`${page.pageNumber}페이지`}
              >
                {() => <><div className="hangul-svg-inner" dangerouslySetInnerHTML={{ __html: page.svg }} />
                {editor && <HangulLivePage editor={editor} svg={page.svg} width={page.width} height={page.height}
                  pageIndex={page.pageIndex} session={session} native={native} formMode={formMode}
                  scale={scale} ignoredTexts={ignoredTexts}
                  precedingText={native ? '' : pages.slice(0, page.pageIndex).map((p) => p.plainText).join('')} />}
                </>}
              </DeferredLayoutPage>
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
  sourceId?: string | null;
}
export interface LayoutPaintRun extends PrintTextRun {
  color?: string;
  source?: HangulSource;
}

export interface MappedLayoutRun extends LayoutPaintRun {
  painted: LayoutPaintRun;
  paragraph: number;
  from: number;
  to: number;
}

/** Resolve painted coordinates to original XML addresses before considering text.
 * Text validates the address and supplies offsets only inside that paragraph. */
export function mapNativeLayoutRuns(
  paragraphs: readonly LayoutParagraph[], runs: readonly LayoutPaintRun[], native: NativeRich, formMode = false,
): MappedLayoutRun[] {
  if (native.unsupported) return [];
  const byPath = new Map<string, number>();
  const byId = new Map<string, number>();
  const projected = new Map<string, number>();
  const add = (map: Map<string, number>, key: string | undefined, index: number) => {
    if (key) map.set(key, map.has(key) ? -1 : index);
  };
  native.paragraphs.forEach((anchor, i) => {
    add(byPath, anchor.layoutKey, i);
    add(byId, anchor.paragraphId?.toLowerCase(), i);
  });
  const hasBindings = paragraphs.some(p => p.sourceId !== undefined);
  if (hasBindings) paragraphs.forEach((p, i) => add(projected, p.sourceId ?? undefined, i));
  const mapped: MappedLayoutRun[] = [];
  const docxGroups = new Map<number, LayoutPaintRun[]>();
  for (const run of runs) {
    const docx = run.docx;
    if (docx && docx.source?.story !== 'body') continue;
    const key = run.source ? sourceKey(run.source) : docx?.source?.path.join('/');
    if (!key) continue;
    const byAddress = byPath.get(key);
    const byParagraphId = docx?.paragraphId ? byId.get(docx.paragraphId.toLowerCase()) : undefined;
    if (byAddress != null && byParagraphId != null && byAddress !== byParagraphId) continue;
    const xmlIndex = byAddress ?? byParagraphId;
    if (xmlIndex == null || xmlIndex < 0) continue;
    const anchor = native.paragraphs[xmlIndex];
    const i = hasBindings ? projected.get(anchor.id) : xmlIndex;
    if (i == null || !paragraphs[i] || anchor.locked || (formMode && !anchor.cell) || anchor.text !== paragraphs[i].text) continue;
    if (run.source) {
      const from = run.source.charOffset;
      const to = from + run.text.length;
      if (validOffset(anchor.text, from) && validOffset(anchor.text, to) && anchor.text.slice(from, to) === run.text) {
        mapped.push({ ...run, painted: run, paragraph: i, from, to });
      }
    } else {
      const group = docxGroups.get(i) ?? [];
      group.push(run);
      docxGroups.set(i, group);
    }
  }
  // One DOCX run can be split into many clusters, fonts and line fragments.
  // A paragraph continuing from a previous page must have one unambiguous span.
  for (const [paragraph, group] of docxGroups) {
    group.sort((a, b) => (a.docx?.sourceRunIndex ?? 0) - (b.docx?.sourceRunIndex ?? 0));
    const text = paragraphs[paragraph].text;
    const painted = group.map((run) => run.text).join('');
    let from = text.indexOf(painted);
    if (from < 0 || from !== text.lastIndexOf(painted)) continue;
    for (const run of group) {
      const to = from + run.text.length;
      mapped.push({ ...run, painted: run, paragraph, from, to });
      from = to;
    }
  }
  return mapped;
}

/** DOCX cluster boundaries are UTF-16 offsets relative to a painted fragment.
 * Select the nearer edge without placing the caret inside a surrogate pair. */
export function paintedOffset(run: MappedLayoutRun, x: number): number {
  const boxes = run.docx?.clusterBoxes;
  const local = x - run.x;
  if (boxes?.length) {
    const edges = new Set(letterEdges(run.text));
    let nearest = Infinity;
    let offset = 0;
    for (const box of boxes) {
      for (const edge of [0, 1]) {
        const pos = (Boolean(edge) !== box.rtl) ? box.end : box.start;
        const distance = Math.abs(local - box.x - edge * box.width);
        if (distance < nearest && edges.has(pos)) { nearest = distance; offset = pos; }
      }
    }
    return run.from + offset;
  }
  const measured = measuredPaintEdges(run);
  if (measured) {
    const nearest = measured.edges.reduce((best, edge) => Math.abs(edge.x - local) < Math.abs(best.x - local) ? edge : best);
    return run.from + nearest.offset;
  }
  const ratio = Math.min(1, Math.max(0, local / Math.max(1, run.width)));
  return run.from + nearestLetterEdge(run.text, ratio * (run.to - run.from));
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
    result.push({ ...run, painted: run, paragraph: first.paragraph, from: first.offset, to: last.offset + 1 });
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
    if (node.isTextblock) paragraphs.push({ pos, text: node.textBetween(0, node.content.size, '\n', '\n'),
      sourceId: node.attrs.sourceId });
  });
  return paragraphs;
}

type Caret = { anchor: number; head: number };

/** A text diff alone cannot distinguish deletion of the first or second identical
 * word. Keep the user's range when it reconstructs the actual browser change. */
function selectedChange(before: string, after: string, caret?: Caret | null, inputType?: string) {
  if (!caret) return;
  let start = Math.min(caret.anchor, caret.head);
  let end = Math.max(caret.anchor, caret.head);
  if (start === end && before.length > after.length) {
    if (inputType?.endsWith('Backward')) start -= before.length - after.length;
    if (inputType?.endsWith('Forward')) end += before.length - after.length;
  }
  const next = after.length - before.length + end;
  if (next < start || !validOffset(before, start) || !validOffset(before, end) ||
      !validOffset(after, start) || !validOffset(after, next)) return;
  const text = after.slice(start, next);
  if (before.slice(0, start) + text + before.slice(end) === after) return { start, end, text };
}

/** Smallest text transaction preserves marks outside the actual edit and uses the shared undo history. */
export function replaceLayoutText(editor: Editor, pos: number, before: string, after: string, caret?: Caret | null, inputType?: string) {
  if (before === after) return;
  const { start, end, text: inserted } = selectedChange(before, after, caret, inputType) ?? textChange(before, after);
  if (start === end && !inserted) return;
  const tr = editor.state.tr;
  const from = pos + 1 + start;
  const to = pos + 1 + end;
  if (inserted.includes('\n')) {
    const marks = tr.doc.resolve(from).marks();
    const nodes = inserted.split('\n').flatMap((part, index) => [
      ...(index ? [editor.schema.nodes.hardBreak.create()] : []),
      ...(part ? [editor.schema.text(part, marks)] : []),
    ]);
    tr.replaceWith(from, to, nodes);
  } else if (inserted) tr.insertText(inserted, from, to);
  else tr.delete(from, to);
  editor.view.dispatch(tr);
}

export function readLayoutText(node: Node): string {
  if (node.nodeType === Node.TEXT_NODE) return node.textContent ?? '';
  if (node.nodeName === 'BR') return '\n';
  if (/^(DIV|P)$/.test(node.nodeName) && node.childNodes.length === 1 && node.firstChild?.nodeName === 'BR') return '';
  // Mobile WebKit uses DIV/P wrappers for insertParagraph. Soft line wrappers
  // are spans, so these breaks describe actual user input only.
  return Array.from(node.childNodes).map((child, index) => {
    const block = /^(DIV|P)$/.test(child.nodeName);
    const previous = node.childNodes[index - 1];
    const separator = index > 0 && (block || /^(DIV|P)$/.test(previous.nodeName)) ? '\n' : '';
    return separator + readLayoutText(child);
  }).join('');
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

/** Clicking the visible trailing space of a zoomed line can put the insertion
 * point outside the viewport. Reveal only that point, not the entire paragraph. */
function revealCaret(input: HTMLElement) {
  const scroller = input.closest<HTMLElement>('[data-layout-scroller]');
  const selection = window.getSelection();
  if (!scroller || !selection?.isCollapsed || !selection.rangeCount || !input.contains(selection.focusNode)) return;
  const caret = selection.getRangeAt(0).getBoundingClientRect();
  const rect = caret.height > 0 ? caret : input.getBoundingClientRect();
  const view = scroller.getBoundingClientRect();
  if (rect.left < view.left) scroller.scrollLeft += rect.left - view.left - 12;
  else if (rect.left > view.right) scroller.scrollLeft += rect.left - view.right + 12;
  if (rect.top < view.top) scroller.scrollTop += rect.top - view.top - 8;
  else if (rect.bottom > view.bottom) scroller.scrollTop += rect.bottom - view.bottom + 8;
}

/** Native contenteditable supplies IME, caret, selection and wrapping over the painted paragraph.
 * Every input enters the real TipTap history immediately; only the expensive page rendering is debounced.
 */
export function LiveLayoutLayer({ editor, runs, width, precedingText = '', ignoredTexts, native, formMode, session, pageIndex = 0 }: {
  editor: Editor; runs: readonly LayoutPaintRun[]; width: number; precedingText?: string; ignoredTexts?: readonly string[];
  native?: NativeRich; formMode?: boolean; session?: HangulSession; pageIndex?: number;
}) {
  const [, refresh] = useState(0);
  // A saved split can acquire a permanent source ID at the very same editor position.
  const [target, setTarget] = useState<{ pos: number; id?: string } | null>(null);
  const [inputFocused, setInputFocused] = useState(false);
  const active = target?.pos ?? null;
  const inputRef = useRef<HTMLDivElement>(null);
  const composing = useRef(false);
  const localUpdate = useRef(false);
  const press = useRef<{ x: number; y: number; inEditor: boolean } | null>(null);
  const afterComposition = useRef<(() => void) | null>(null);
  const caret = useRef<Caret | null>(null);
  const paragraphs = layoutParagraphs(editor);
  let bodyPrefix = precedingText.replace(/\s/gu, '');
  for (const ignored of ignoredTexts ?? []) {
    const text = ignored.replace(/\s/gu, '');
    if (text) bodyPrefix = bodyPrefix.split(text).join('');
  }
  const mapped = native ? mapNativeLayoutRuns(paragraphs, runs, native, formMode)
    : formMode ? [] : mapLayoutTextRuns(paragraphs, bodyLayoutRuns(runs, ignoredTexts), bodyPrefix);
  const regions = new Map<number, { x: number; y: number; right: number; bottom: number; height: number }>();
  mapped.forEach((run) => {
    const prev = regions.get(run.paragraph);
    regions.set(run.paragraph, prev ? { x: Math.min(prev.x, run.x), y: Math.min(prev.y, run.y),
      right: Math.max(prev.right, run.x + run.width), bottom: Math.max(prev.bottom, run.y + run.height),
      height: Math.max(prev.height, run.height) } : { x: run.x, y: run.y, right: run.x + run.width,
      bottom: run.y + run.height, height: run.height });
  });
  const paragraphIndex = paragraphs.findIndex((p) => p.pos === active);
  const sourceId = (i: number) => paragraphs[i]?.sourceId ?? native?.paragraphs[i]?.id;
  const anchor = native?.paragraphs.find(p => p.id === sourceId(paragraphIndex));
  const allowEditing = native ? !native.unsupported && anchor && anchor.id === target?.id && !anchor.locked && (!formMode || anchor.cell) : !formMode;
  const paragraph = allowEditing ? paragraphs[paragraphIndex] : undefined;
  const region = regions.get(paragraphIndex);
  // Keep the active native input mounted even while the engine paints the next revision.
  const lastRegion = useRef<{ pos: number | null; region: typeof region; run?: MappedLayoutRun; runs?: MappedLayoutRun[] }>({ pos: active, region });
  if (region) lastRegion.current = { pos: active, region, run: mapped.find((run) => run.paragraph === paragraphIndex),
    runs: mapped.filter(run => run.paragraph === paragraphIndex) };
  const bounds = lastRegion.current.pos === active ? lastRegion.current.region : undefined;
  const activeRun = lastRegion.current.pos === active ? lastRegion.current.run : undefined;
  const activeRuns = lastRegion.current.pos === active ? lastRegion.current.runs ?? [] : [];
  const lineMetrics = paintedLineMetrics(activeRuns);
  const tracking = activeRun && activeRuns.every(run => run.fontSize === activeRun.fontSize && run.fontFamily === activeRun.fontFamily)
    ? measuredPaintEdges(activeRun)?.tracking : undefined;
  const textAlign = paragraph ? editor.state.doc.nodeAt(paragraph.pos)?.attrs.textAlign ?? 'left' : 'left';
  const margin = mapped.length ? Math.min(...mapped.map((run) => run.x)) : 0;
  const editX = bounds && ['center', 'right', 'justify'].includes(textAlign) ? activeRun?.cell?.x ?? margin : bounds?.x ?? 0;
  let editWidth = bounds ? Math.max(bounds.right - bounds.x, width - editX * 2) : 0;
  if (bounds && lineMetrics.count > 1 && textAlign === 'left') {
    // Preserve existing wrapped lines instead of extending every paragraph to
    // the page edge. A half-pixel allowance avoids rounding a last glyph away.
    editWidth = Math.min(editWidth, lineMetrics.right - editX + 0.5);
  }
  if (paragraph && bounds) {
    const resolved = editor.state.doc.resolve(paragraph.pos);
    let inCell = false;
    for (let depth = resolved.depth; depth > 0; depth--) {
      if (['tableCell', 'tableHeader'].includes(resolved.node(depth).type.name)) inCell = true;
    }
    if (inCell && activeRun?.cell) {
      const { x, width: cellWidth } = activeRun.cell;
      editWidth = x + cellWidth - editX - Math.max(0, editX - x);
      if (editWidth <= 0) editWidth = bounds.right - bounds.x;
    } else if (inCell) {
      const neighbors = Array.from(regions.values()).filter((box) =>
        box.x > bounds.x && box.y < bounds.bottom && box.bottom > bounds.y);
      editWidth = neighbors.length ? Math.min(...neighbors.map((box) => box.x)) - bounds.x - 4 : bounds.right - bounds.x;
    }
  }

  const focusTargets = useRef(new Map<number, string | undefined>());
  focusTargets.current = new Map(Array.from(regions.keys(), (i) => [paragraphs[i].pos, sourceId(i)]));
  useEffect(() => {
    const update = () => {
      if (!localUpdate.current && !composing.current) refresh((n) => n + 1);
    };
    const focus = () => {
      requestAnimationFrame(() => {
        const input = inputRef.current;
        if (!input || !editor.state.selection.$from.depth) return;
        const pos = editor.state.selection.$from.before();
        if (!focusTargets.current.has(pos)) return;
        setTarget({pos, id: focusTargets.current.get(pos)});
        caret.current = { anchor: editor.state.selection.anchor - pos - 1, head: editor.state.selection.head - pos - 1 };
        input.focus({ preventScroll: true });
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
  const sync = (inputType?: string) => {
    const input = inputRef.current;
    if (!input || !paragraph || composing.current) return;
    const previous = caret.current;
    caret.current = selectionOffsets(input);
    localUpdate.current = true;
    const node = editor.state.doc.nodeAt(paragraph.pos);
    const before = node?.textBetween(0, node.content.size, '\n', '\n') ?? '';
    // Chromium and WebKit insert a single filler break after the last character is removed.
    const after = input.innerHTML === '<br>' ? '' : readLayoutText(input);
    if (formMode && /[\r\n]/.test(after)) {
      localUpdate.current = false;
      refresh((n) => n + 1);
      return;
    }
    replaceLayoutText(editor, paragraph.pos, before, after, previous, inputType);
    syncSelection();
    localUpdate.current = false;
  };
  const finishComposition = () => {
    composing.current = false;
    sync();
  };
  const finishRef = useRef(finishComposition);
  finishRef.current = finishComposition;
  useEffect(() => {
    // Saving can flush layout without moving focus. Commit before the renderer
    // or save handler reads the model, including an unfinished mobile IME.
    const finish = () => {
      // Ordinary input is already committed by onInput. A split triggers this
      // event before React has replaced the old paragraph's DOM with the new
      // one, so copying it back would undo the split and misdirect the caret.
      if (composing.current && inputRef.current === document.activeElement) finishRef.current();
    };
    window.addEventListener('opendocs:flush-layout', finish, true);
    return () => window.removeEventListener('opendocs:flush-layout', finish, true);
  }, []);
  const activateParagraph = (index: number, offset: number) => {
    if (!editor.isEditable) return;
    if (composing.current) {
      // Finish the IME transaction on its original node before reusing this DOM.
      afterComposition.current = () => activateParagraph(index, offset);
      inputRef.current?.blur();
      return;
    }
    const current = layoutParagraphs(editor)[index];
    if (!current || current.sourceId !== paragraphs[index].sourceId ||
        current.text !== paragraphs[index].text || !validOffset(current.text, offset)) return;
    caret.current = { anchor: offset, head: offset };
    flushSync(() => setTarget({ pos: current.pos, id: sourceId(index) }));
    if (inputRef.current) {
      inputRef.current.focus({ preventScroll: true });
      restoreOffsets(inputRef.current, offset, offset);
      revealCaret(inputRef.current);
      const pos = current.pos + 1 + offset;
      editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, pos)));
    }
  };

  const hitAt = (x: number, y: number) => {
    const painted = layoutHit(runs, x, y);
    return painted && mapped.find(run => run.painted === painted);
  };

  const activatePoint = (x: number, y: number) => {
    const run = hitAt(x, y);
    if (!run) {
      inputRef.current?.blur();
      return;
    }
    let offset = paintedOffset(run, x);
    if (session && run.source) {
      // rhwp may return an unrelated paragraph in whitespace. Probe the
      // selected line itself, then validate both the source and the page.
      const inset = Math.min(0.5, run.width / 2);
      const probeX = run.text ? Math.min(run.x + run.width - inset, Math.max(run.x + inset, x)) : run.x + inset;
      const hit = session.hitTest(pageIndex, probeX, run.y + run.height / 2);
      if (!hit || sourceKey(hit) !== sourceKey(run.source)) return;
      if (x > run.x && x < run.x + run.width) offset = hit.charOffset;
      if (offset < run.from || offset > run.to || !validOffset(paragraphs[run.paragraph].text, offset)) return;
      const cursor = session.cursorRect({ ...hit, charOffset: offset }, pageIndex);
      if (cursor?.pageIndex !== pageIndex) return;
    }
    activateParagraph(run.paragraph, offset);
  };

  const startPress = (surface: HTMLElement, clientX: number, clientY: number) => {
    const point = layoutPoint(surface.getBoundingClientRect(), width, clientX, clientY);
    const box = inputRef.current?.getBoundingClientRect();
    const inEditor = !!box && clientX >= box.left && clientX < box.right && clientY >= box.top && clientY < box.bottom;
    press.current = { ...point, inEditor };
  };

  return <div data-testid="layout-edit-surface"
    style={{ position: 'absolute', inset: 0, color: 'black', pointerEvents: editor.isEditable ? 'auto' : 'none' }}
    onPointerDownCapture={event => {
      if ((event.target as Element).closest('[data-original-input-tools]')) return;
      if (event.button === 0) startPress(event.currentTarget, event.clientX, event.clientY);
    }}
    onTouchStartCapture={event => {
      if ((event.target as Element).closest('[data-original-input-tools]')) return;
      // Browser click synthesis can snap a touch to a nearby focusable element.
      const touch = event.touches[0];
      if (event.touches.length === 1) startPress(event.currentTarget, touch.clientX, touch.clientY);
      else press.current = null;
    }}
    onPointerCancel={() => { press.current = null; }}
    onMouseDown={event => {
      if (event.button !== 0 || composing.current) return;
      if (press.current && (!press.current.inEditor || !inputRef.current?.contains(event.target as Node))) {
        event.preventDefault();
      }
    }}
    onPointerMove={event => {
      if (event.pointerType !== 'mouse' || event.buttons) return;
      const { x, y } = layoutPoint(event.currentTarget.getBoundingClientRect(), width, event.clientX, event.clientY);
      event.currentTarget.style.cursor = hitAt(x, y) ? 'text' : '';
    }}
    onClick={event => {
      const down = press.current;
      press.current = null;
      if (down?.inEditor !== false && inputRef.current?.contains(event.target as Node)) return;
      const point = down ?? layoutPoint(event.currentTarget.getBoundingClientRect(), width, event.clientX, event.clientY);
      activatePoint(point.x, point.y);
    }}>
    {Array.from(regions.entries()).sort(([a], [b]) => a - b).map(([index, box]) => <div key={paragraphs[index].pos}
      role="textbox" aria-label={`문단 ${index + 1} 편집`} tabIndex={editor.isEditable ? 0 : -1}
      data-source-id={sourceId(index)} data-layout-input-target="true" data-layout-pos={paragraphs[index].pos}
      style={{ position: 'absolute', left: box.x, top: box.y, width: Math.max(1, box.right - box.x),
        height: Math.max(1, box.bottom - box.y), cursor: 'text' }}
      onFocus={() => {
        if (!press.current) activateParagraph(index, paragraphs[index].text.length);
      }} />)}
    {paragraph && bounds && <div ref={inputRef} contentEditable suppressContentEditableWarning
      role="textbox" aria-label="원본 문단 편집" aria-multiline={!formMode} data-testid="layout-live-editor"
      style={{ position: 'absolute', left: editX, top: bounds.y,
        width: Math.max(12, editWidth),
        minHeight: bounds.bottom - bounds.y, fontSize: activeRun?.fontSize || Math.max(8, bounds.height),
        lineHeight: `${lineMetrics.lineHeight || bounds.height}px`, whiteSpace: 'pre-wrap', overflowWrap: 'anywhere',
        letterSpacing: tracking === undefined ? undefined : `${tracking}px`,
        background: 'white', outline: '1px solid #2563eb', pointerEvents: 'auto', zIndex: 2,
        fontFamily: activeRun?.fontFamily || 'inherit', color: activeRun?.color ?? 'black', textAlign }}
      onInput={(event) => sync((event.nativeEvent as InputEvent).inputType)} onMouseUp={syncSelection} onKeyUp={syncSelection}
      onFocus={() => {
        setInputFocused(true);
        if (inputRef.current && caret.current) restoreOffsets(inputRef.current, caret.current.anchor, caret.current.head);
      }}
      onCompositionStart={() => { composing.current = true; }}
      onCompositionEnd={() => {
        finishComposition();
        const next = afterComposition.current;
        afterComposition.current = null;
        next?.();
      }}
      onBlur={() => {
        // iOS can omit compositionend on keyboard dismissal. The final DOM is
        // still available here; never drop it or reuse it for the next field.
        finishComposition();
        setInputFocused(false);
        const next = afterComposition.current;
        afterComposition.current = null;
        if (next) queueMicrotask(next);
        window.dispatchEvent(new Event('opendocs:flush-layout'));
      }}
      onPaste={(event) => {
        event.preventDefault();
        const text = event.clipboardData.getData('text/plain');
        if (formMode && /[\r\n]/.test(text)) return;
        document.execCommand('insertText', false, text);
        sync();
      }}
      onKeyDown={(event) => {
        if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 's') {
          // App's window shortcut must receive the newly committed document.
          flushSync(finishComposition);
        }
        if (composing.current || event.nativeEvent.isComposing) return;
        sync();
        const mod = event.metaKey || event.ctrlKey;
        if (event.key === 'Tab' && anchor?.cell && !mod && !event.altKey) {
          const step = event.shiftKey ? -1 : 1;
          for (let i = paragraphIndex + step; i >= 0 && i < paragraphs.length; i += step) {
            if (!regions.has(i)) continue;
            const next = native?.paragraphs.find(p => p.id === sourceId(i));
            if (!next?.cell) break;
            if (next.layoutKey && anchor.layoutKey &&
                next.layoutKey.slice(0, next.layoutKey.lastIndexOf('/')) ===
                anchor.layoutKey.slice(0, anchor.layoutKey.lastIndexOf('/'))) continue;
            event.preventDefault();
            activateParagraph(i, paragraphs[i].text.length);
            return;
          }
        }
        if (event.key === 'Home' || event.key === 'End') {
          event.preventDefault();
          const end = event.key === 'Home' ? 0 : paragraph.text.length;
          restoreOffsets(event.currentTarget, event.shiftKey ? caret.current?.anchor ?? end : end, end);
          syncSelection();
          return;
        }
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
              activateParagraph(paragraphIndex + (backward ? -1 : 1), backward ? next.text.length : 0);
            }
          }
        }
        if (event.key === 'Enter') {
          event.preventDefault();
          if (formMode) return;
          const before = editor.state.doc;
          if (event.shiftKey) editor.commands.setHardBreak();
          else editor.commands.splitBlock();
          if (editor.state.doc.eq(before)) return;
          const next = editor.state.selection.$from;
          const pos = next.before();
          if (lastRegion.current.region) {
            const box = lastRegion.current.region;
            lastRegion.current = {...lastRegion.current,pos,region:{...box,y:box.bottom,bottom:box.bottom+box.height}};
          }
          setTarget({pos, id: next.parent.attrs.sourceId});
          caret.current = { anchor: next.parentOffset, head: next.parentOffset };
          window.dispatchEvent(new Event('opendocs:flush-layout'));
        }
        if ((event.key === 'Backspace' && editor.state.selection.empty && caret.current?.head === 0) ||
            (event.key === 'Delete' && editor.state.selection.empty && caret.current?.head === paragraph.text.length)) {
          event.preventDefault();
          if (formMode) return;
          if (event.key === 'Backspace') editor.commands.joinBackward();
          else editor.commands.joinForward();
          const next = editor.state.selection.$from;
          setTarget({pos: next.before(), id: next.parent.attrs.sourceId});
          caret.current = {anchor:next.parentOffset,head:next.parentOffset};
        }
      }} />}
    {inputFocused && inputRef.current && paragraph && <OriginalInputTools input={inputRef.current} pos={paragraph.pos}
      finish={() => { finishComposition(); inputRef.current?.blur(); }} />}
  </div>;
}

function HangulLivePage({ editor, svg, width, height, scale, precedingText, ignoredTexts, session, native, formMode, pageIndex }: {
  editor: Editor; svg: string; width: number; height: number; scale: number; precedingText: string; ignoredTexts?: readonly string[];
  session?: HangulSession; native?: NativeRich; formMode?: boolean; pageIndex: number;
}) {
  const host = useRef<HTMLDivElement>(null);
  const [runs, setRuns] = useState<LayoutPaintRun[]>([]);
  const addressed = !!native;
  useLayoutEffect(() => {
    if (addressed) return;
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
  }, [svg, scale, addressed]);
  return <div ref={host} style={{ position: 'absolute', inset: 0, transform: `scale(${scale})`, transformOrigin: 'top left', width, height }}>
    <LiveLayoutLayer editor={editor} runs={native ? session?.pageRuns(pageIndex) ?? [] : runs}
      width={width} precedingText={precedingText} ignoredTexts={ignoredTexts}
      session={session} native={native} formMode={formMode} pageIndex={pageIndex} />
  </div>;
}
