import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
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
}: HangulLayoutViewProps) {
  const scrollerRef = useRef<HTMLDivElement>(null);
  const pageRefs = useRef<Map<number, HTMLDivElement>>(new Map());
  const pinchRef = useRef<{ dist: number; startScale: number } | null>(null);
  const onPagesTextReadyRef = useRef(onPagesTextReady);
  onPagesTextReadyRef.current = onPagesTextReady;

  const [containerWidth, setContainerWidth] = useState<number>(() =>
    typeof window !== 'undefined' ? window.innerWidth : 900,
  );
  const [zoomMode, setZoomMode] = useState<'fit' | number>('fit');
  const [pages, setPages] = useState<HangulRenderedPage[]>([]);
  const [totalPages, setTotalPages] = useState(0);
  const [engineVersion, setEngineVersion] = useState('');
  const [missingFonts, setMissingFonts] = useState<string[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [currentPage, setCurrentPage] = useState(0);

  useEffect(() => {
    const el = scrollerRef.current;
    if (!el) return;

    const updateWidth = () => {
      if (el.clientWidth > 0) {
        setContainerWidth(el.clientWidth);
      }
    };
    updateWidth();

    if (typeof ResizeObserver !== 'undefined') {
      const ro = new ResizeObserver(() => updateWidth());
      ro.observe(el);
      return () => ro.disconnect();
    }
    window.addEventListener('resize', updateWidth);
    return () => window.removeEventListener('resize', updateWidth);
  }, []);

  useEffect(() => {
    const controller = new AbortController();
    setLoading(true);
    setError(null);
    setPages([]);
    setTotalPages(0);
    setCurrentPage(0);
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
    <div className="flex-1 min-h-0 flex flex-col overflow-hidden bg-[var(--canvas)]">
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
        onTouchStart={(e) => {
          if (e.touches.length === 2) {
            pinchRef.current = {
              dist: Math.hypot(
                e.touches[0].clientX - e.touches[1].clientX,
                e.touches[0].clientY - e.touches[1].clientY,
              ),
              startScale: primaryScale,
            };
          }
        }}
        onTouchMove={(e) => {
          if (e.touches.length === 2 && pinchRef.current && pinchRef.current.dist > 0) {
            const dist = Math.hypot(
              e.touches[0].clientX - e.touches[1].clientX,
              e.touches[0].clientY - e.touches[1].clientY,
            );
            const next = Math.max(
              MIN_SCALE,
              Math.min(
                MAX_SCALE,
                Math.round(pinchRef.current.startScale * (dist / pinchRef.current.dist) * 100) /
                  100,
              ),
            );
            setZoomMode(next);
          }
        }}
        onTouchEnd={(e) => {
          if (e.touches.length < 2) pinchRef.current = null;
        }}
        onTouchCancel={() => {
          pinchRef.current = null;
        }}
        className="flex-1 min-h-0 overflow-auto px-3 py-4 sm:px-6 sm:py-6 flex flex-col items-center gap-5"
      >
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
                style={{ width: `${scaledW}px`, height: `${scaledH}px` }}
                className={`hangul-svg-host bg-white text-black shadow-sm border shrink-0 overflow-hidden transition-shadow ${
                  isHighlighted
                    ? 'border-[var(--accent)] ring-2 ring-[var(--accent)]/35'
                    : 'border-[var(--border)]'
                }`}
                aria-label={`${page.pageNumber}페이지`}
                dangerouslySetInnerHTML={{ __html: page.svg }}
              />
            );
          })
        )}
      </div>
    </div>
  );
}
