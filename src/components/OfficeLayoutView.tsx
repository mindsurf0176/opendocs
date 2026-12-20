import { listenJump, highlightTarget } from '../platform/documentJump';
import { loadDocViewState, saveDocViewState } from '../platform/docViewState';
import { layoutZoomPoint } from './layoutZoom';
import { t } from '../i18n';
import { useDocumentFonts } from '../hooks/useDocumentFonts';
import { classifyDocumentFonts, inspectPackageFontNames } from '../platform/fontComparison';
import { useFontPreviewVersion } from '../hooks/useFontPreviewVersion';
import { FontSuggestions } from './DocumentFonts';
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import type { Editor } from '@tiptap/react';
import type { NativeRich } from '../formats/nativeRich';
import { LiveLayoutLayer, bodyLayoutRuns } from './HangulLayoutView';
import type { PrintTextRun } from '../platform/officeLayout';
import { ChevronLeft, ChevronRight, ZoomIn, ZoomOut } from 'lucide-react';
import { loadOfficeLayout, scaleLayoutRun, type OfficeLayout, type OfficeLayoutFormat } from '../platform/officeLayout';
import { createDocxInsertionSession } from '../platform/docxInsertion';
import { usePinchZoom } from '../hooks/usePinchZoom';
import { useElementSize } from '../hooks/useElementSize';
import { LayoutPageNumber, useRendererActive, LayoutViewBanner, LayoutViewError, LayoutViewLoading } from './LayoutViewShell';

interface OfficeLayoutViewProps {
  docId?: string;
  resumeEnabled?: boolean;
  format: OfficeLayoutFormat;
  bytes: Uint8Array;
  dirty: boolean;
  onSwitchToEdit: () => void;
  editor?: Editor | null;
  ignoredTexts?: readonly string[];
  native?: NativeRich;
  formMode?: boolean;
}

export function OfficeLayoutView({ docId, resumeEnabled = true, format, bytes, dirty, onSwitchToEdit, editor, ignoredTexts, native, formMode }: OfficeLayoutViewProps) {
  const fonts = useDocumentFonts();
  const fontPreviewVersion = useFontPreviewVersion();
  const [missingFonts, setMissingFonts] = useState<string[]>([]);
  useEffect(() => {
    if (!bytes.length) { setMissingFonts([]); return; }
    let cancelled = false;
    void inspectPackageFontNames(format, bytes).then((names) => {
      if (cancelled) return;
      const missing = classifyDocumentFonts(names)
        .filter(item => item.status !== 'local')
        .map(item => item.name);
      setMissingFonts(missing);
    }).catch(() => {});
    return () => { cancelled = true; };
  }, [format, bytes, fonts, fontPreviewVersion]);
  const isDocx = format === 'docx';
  const unit = isDocx ? t('쪽', "page") : t('슬라이드', "slide");
  const scrollRef = useRef<HTMLDivElement>(null);
  const savedState = useMemo(() => (docId && resumeEnabled ? loadDocViewState(docId) : undefined), [docId, resumeEnabled]);
  const active = useRendererActive(scrollRef);
  const resumeScroll = useRef<{ left: number; top: number } | null>(
    savedState && savedState.scrollTop !== undefined
      ? { left: savedState.scrollLeft ?? 0, top: savedState.scrollTop }
      : null,
  );
  useLayoutEffect(() => {
    const el = scrollRef.current;
    if (!active && el) resumeScroll.current = { left: el.scrollLeft, top: el.scrollTop };
  }, [active]);
  const stageRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    return () => { if (canvas) canvas.width = canvas.height = 0; };
  }, []);
  const size = useElementSize(stageRef);
  const pageRef = useRef<HTMLDivElement>(null);
  const [zoom, setZoom] = useState(() =>
    typeof savedState?.zoom === 'number' && savedState.zoom >= 1 && savedState.zoom <= 3 ? savedState.zoom : 1,
  );
  const fit = Math.min(size.width, 960);
  const maxZoom = Math.min(3, 1600 / Math.max(1, fit));
  const scale = Math.min(zoom, maxZoom);
  usePinchZoom({
    scrollerRef: scrollRef, contentRef: pageRef, currentZoom: scale, minZoom: 1,
    maxZoom, onCommitZoom: setZoom, enabled: isDocx && !!editor,
  });
  const zoomAnchor = useRef<{ cx: number; cy: number; x: number; y: number } | null>(null);
  useLayoutEffect(() => {
    const anchor = zoomAnchor.current;
    const scroller = scrollRef.current;
    const page = pageRef.current;
    if (!anchor || !scroller || !page) return;
    zoomAnchor.current = null;
    const rect = page.getBoundingClientRect();
    const bounds = scroller.getBoundingClientRect();
    scroller.scrollLeft += rect.left - bounds.left + anchor.x * scale - anchor.cx;
    scroller.scrollTop += rect.top - bounds.top + anchor.y * scale - anchor.cy;
  }, [scale]);
  const changeZoom = (value: number) => {
    const next = Math.max(1, Math.min(maxZoom, value));
    const scroller = scrollRef.current;
    const page = pageRef.current;
    if (!scroller || !page || scale === next) return;
    const bounds = scroller.getBoundingClientRect();
    const rect = page.getBoundingClientRect();
    const { cx, cy } = layoutZoomPoint(scroller, page, bounds, rect);
    // The scroller can move when a status message or the keyboard appears.
    // Pin the point relative to the viewport of the document itself.
    zoomAnchor.current = { cx: cx - bounds.left, cy: cy - bounds.top,
      x: (cx - rect.left) / scale, y: (cy - rect.top) / scale };
    setZoom(next);
  };
  const [source, setSource] = useState<{ bytes: Uint8Array; layout: OfficeLayout | null; fonts: typeof fonts }>();
  const [runs, setRuns] = useState<readonly PrintTextRun[]>([]);
  const [precedingText, setPrecedingText] = useState('');
  // Cache only text, never prior page bitmaps. Serialize the imperative renderer:
  // its textRuns() belongs to the most recently painted page.
  const renderQueue = useRef<Promise<void>>(Promise.resolve());
  const legacyPageText = useRef(new WeakMap<OfficeLayout, { key: string; text: Map<number, string> }>());
  const legacyText = isDocx && !!editor && !native;
  const measureBlanks = active && isDocx && !!editor && !!native && !native.unsupported &&
    native.paragraphs.some(anchor => !anchor.locked && !anchor.text && anchor.layoutKey);
  const blankSession = useRef<ReturnType<typeof createDocxInsertionSession> | null>(null);
  const [blankStatus, setBlankStatus] = useState<{
    layout: OfficeLayout; page: number; width: number; state: 'measuring' | 'ready' | 'limited';
  }>();
  useEffect(() => {
    const session = measureBlanks ? createDocxInsertionSession(bytes) : null;
    blankSession.current = session;
    setBlankStatus(undefined);
    return () => { session?.destroy(); blankSession.current = null; };
  }, [bytes, fonts, measureBlanks]);
  const [index, setIndex] = useState(() =>
    savedState?.page !== undefined && Number.isInteger(savedState.page) && savedState.page >= 0 ? savedState.page : 0,
  );
  useEffect(() => {
    if (!docId || !resumeEnabled) return;
    saveDocViewState(docId, { zoom, page: index });
  }, [docId, resumeEnabled, zoom, index]);
  useEffect(() => {
    if (!docId || !resumeEnabled) return;
    const el = scrollRef.current;
    if (!el) return;
    let timer: number | undefined;
    const onScroll = () => {
      window.clearTimeout(timer);
      timer = window.setTimeout(() => {
        saveDocViewState(docId, { scrollTop: Math.round(el.scrollTop), scrollLeft: Math.round(el.scrollLeft) });
      }, 150);
    };
    el.addEventListener('scroll', onScroll, { passive: true });
    return () => { window.clearTimeout(timer); el.removeEventListener('scroll', onScroll); };
  }, [docId, resumeEnabled]);
  const [frame, setFrame] = useState<{
    layout: OfficeLayout;
    index: number;
    width: number;
    failed: boolean;
  }>();

  useEffect(() => {
    if (!active) {
      setSource(undefined);
      setFrame(undefined);
      setRuns([]);
      setPrecedingText('');
      if (canvasRef.current) canvasRef.current.width = canvasRef.current.height = 0;
      return;
    }
    let cancelled = false;
    let layout: OfficeLayout | undefined;
    void loadOfficeLayout(format, bytes).then((opened) => {
      if (cancelled) {
        opened.destroy();
        return;
      }
      layout = opened;
      setSource({ bytes, layout: opened, fonts });
    }).catch(() => {
      if (cancelled) return;
      setSource({ bytes, layout: null, fonts });
      setRuns([]);
      setPrecedingText('');
      setFrame(undefined);
      if (canvasRef.current) canvasRef.current.width = canvasRef.current.height = 0;
    });
    return () => {
      cancelled = true;
      if (layout) {
        legacyPageText.current.delete(layout);
        const opened = layout;
        void renderQueue.current.finally(() => opened.destroy());
      }
    };
  }, [active, format, bytes, fonts, fontPreviewVersion]);

  const currentSource = active && source?.bytes === bytes && source.fonts === fonts ? source : undefined;
  // Keep the old bitmap visible, but never call a destroyed layout on resize.
  const layout = currentSource?.layout;
  const count = layout?.count ?? 0;
  const pageIndex = !currentSource ? index : Math.min(index, Math.max(0, count - 1));
  const ratio = layout && count ? layout.aspectRatio(pageIndex) : 0;
  const validRatio = Number.isFinite(ratio) && ratio > 0;
  const width = validRatio
    ? Math.floor(isDocx ? fit * scale : Math.min(size.width, size.height * ratio, 1440))
    : frame?.width ?? 0;

  // During rotation and zoom, scale the last committed text and cell coordinates
  // with the bitmap until the new page and its text runs can be committed together.
  const visibleRuns = useMemo(() => !frame?.width || frame.width === width ? runs :
    runs.map(run => scaleLayoutRun(run, width / frame.width)), [frame, width, runs]);

  useEffect(() => {
    if (!layout || !validRatio || width < 1) return;
    let cancelled = false;
    const probe = new AbortController();
    const session = blankSession.current;
    let blankTimeout: ReturnType<typeof setTimeout> | undefined;
    // A detached canvas prevents a slower render from replacing a newer page.
    const renderPage = async () => {
      if (cancelled) return;
      const rendered = document.createElement('canvas');
      try {
        const key = JSON.stringify(ignoredTexts ?? []);
        let entry = legacyPageText.current.get(layout);
        if (!entry || entry.key !== key) {
          entry = { key, text: new Map() };
          legacyPageText.current.set(layout, entry);
        }
        const cached = entry.text;
        // Only unaddressed legacy projections need text from earlier pages.
        let preceding = '';
        if (legacyText) {
          for (let i = 0; i < pageIndex; i++) {
            if (cancelled) return;
            let text = cached.get(i);
            if (text === undefined) {
              const pageRatio = layout.aspectRatio(i);
              await layout.render(rendered, i, width, Math.min(1, Math.sqrt(8_000_000 * pageRatio) / width));
              if (cancelled) return;
              text = bodyLayoutRuns(await layout.textRuns?.(i) ?? [], ignoredTexts).map((run) => run.text).join('');
              cached.set(i, text);
            }
            preceding += text;
          }
        }
        const dpr = Math.min(window.devicePixelRatio || 1, 2, Math.sqrt(8_000_000 * ratio) / width);
        await layout.render(rendered, pageIndex, width, dpr);
        if (cancelled) return;
        const painted = await layout.textRuns?.(pageIndex) ?? [];
        if (cancelled || !canvasRef.current) return;
        const canvas = canvasRef.current;
        const ctx = canvas.getContext('2d');
        if (!ctx) throw new Error('Canvas unavailable');
        canvas.width = rendered.width;
        canvas.height = rendered.height;
        ctx.drawImage(rendered, 0, 0);
        if (legacyText) cached.set(pageIndex, bodyLayoutRuns(painted, ignoredTexts).map((run) => run.text).join(''));
        const factor = width / layout.pageSize(pageIndex).widthPt;
        const visible = painted.map((run) => scaleLayoutRun(run, factor));
        setRuns(visible);
        setPrecedingText(preceding);
        setFrame({ layout, index: pageIndex, width, failed: false });
        if (measureBlanks) {
          setBlankStatus({ layout, page: pageIndex, width, state: 'measuring' });
          blankTimeout = setTimeout(() => {
            probe.abort();
            if (!cancelled) setBlankStatus({ layout, page: pageIndex, width, state: 'limited' });
          }, 15_000);
          // The normal page is already interactive. An optional measurement
          // failure must never replace that page with an error screen.
          rendered.width = rendered.height = 0;
          // The isolated renderer has its own queue. Page navigation and zoom
          // must not wait for ZIP preparation or an obsolete blank measurement.
          void (session && !layout.hasMissingParts?.()
            ? session.lines(layout, pageIndex, width, dpr, canvas, probe.signal)
            : Promise.resolve([])).catch(() => []).then(extra => {
              clearTimeout(blankTimeout);
              if (cancelled || probe.signal.aborted) return;
              if (extra.length) setRuns([...visible, ...extra]);
              setBlankStatus({ layout, page: pageIndex, width, state: extra.length ? 'ready' : 'limited' });
            });
        }
      } catch {
        if (!cancelled) setFrame({ layout, index: pageIndex, width, failed: true });
      } finally {
        rendered.width = rendered.height = 0;
      }
    };
    renderQueue.current = renderQueue.current.then(renderPage, renderPage);
    return () => { cancelled = true; probe.abort(); clearTimeout(blankTimeout); };
  }, [layout, pageIndex, width, ratio, validRatio, legacyText, ignoredTexts, measureBlanks, bytes, count]);

  const currentFrame = frame?.layout === layout && frame?.index === pageIndex &&
    frame?.width === width ? frame : undefined;
  const hasAnyFrame = Boolean(frame && frame.index === pageIndex && !frame.failed);
  const failed = Boolean(currentSource && (!count || !validRatio)) || currentFrame?.failed;
  const ready = Boolean(currentFrame && !failed);
  useLayoutEffect(() => {
    if (ready && resumeScroll.current && scrollRef.current) {
      scrollRef.current.scrollTo(resumeScroll.current);
      resumeScroll.current = null;
    }
  }, [ready]);
  const showCanvas = ready || (hasAnyFrame && !failed);
  const blankState = blankStatus && blankStatus.layout === layout && blankStatus.page === pageIndex && blankStatus.width === width
    ? blankStatus.state : 'measuring';
  const changePage = (next: number) => {
    setIndex(next);
    scrollRef.current?.scrollTo(0, 0);
  };

  useEffect(() => {
    const onGoto = (event: Event) => {
      const targetPage = (event as CustomEvent<{ page?: number }>).detail?.page;
      if (targetPage !== undefined && Number.isInteger(targetPage) && targetPage >= 0 && count) {
        setIndex(Math.min(count - 1, targetPage));
      }
    };
    window.addEventListener('opendocs:office-goto-page', onGoto);
    return () => window.removeEventListener('opendocs:office-goto-page', onGoto);
  }, [count]);

  useEffect(() => listenJump(({ page, sourceId, query }) => {
    if (sourceId) {
      const directEl = document.querySelector<HTMLElement>('[data-source-id="' + CSS.escape(sourceId) + '"]');
      if (directEl) {
        highlightTarget(directEl);
        return;
      }
      const matchText = native?.paragraphs.find((p) => p.id === sourceId)?.text.trim();
      if (matchText && layout && count) {
        void (async () => {
          const needle = matchText.slice(0, 32).replace(/\s+/g, '');
          for (let i = 0; i < count; i++) {
            const pageRuns = await layout.textRuns?.(i) ?? [];
            const combined = pageRuns.map((r) => r.text).join('').replace(/\s+/g, '');
            if (needle && combined.includes(needle)) {
              setIndex(i);
              requestAnimationFrame(() => {
                const el = document.querySelector<HTMLElement>('[data-source-id="' + CSS.escape(sourceId) + '"]');
                if (el) highlightTarget(el);
              });
              return;
            }
          }
        })();
        return;
      }
    }
    if (query && layout && count) {
      const needle = query.trim().toLowerCase().replace(/\s+/g, '');
      if (needle) {
        void (async () => {
          for (let i = 0; i < count; i++) {
            const pageRuns = await layout.textRuns?.(i) ?? [];
            const combined = pageRuns.map((r) => r.text).join('').toLowerCase().replace(/\s+/g, '');
            if (combined.includes(needle)) {
              setIndex(i);
              return;
            }
          }
        })();
        return;
      }
    }
    if (page && Number.isInteger(page) && page > 0 && page <= count) {
      setIndex(page - 1);
      scrollRef.current?.scrollTo(0, 0);
    }
  }), [count, layout, native]);

  const navigation = (
          <div role="group" aria-label={t(`원본 ${unit} 이동`, `Go to original ${unit}`)} className="flex shrink-0 items-center gap-1">
            <button type="button" aria-label={t(`이전 ${unit}`, `Previous ${unit}`)} className="toolbar-icon-btn disabled:opacity-35"
              disabled={pageIndex === 0} onClick={() => changePage(pageIndex - 1)}>
              <ChevronLeft className="w-4 h-4" />
            </button>
            <LayoutPageNumber index={pageIndex} count={count} onJump={changePage} slide={!isDocx}>
            <span className="text-xs tabular-nums text-[var(--text-secondary)]" aria-live="polite">
              {count ? `${pageIndex + 1} / ${count}` : '– / –'}
            </span>
            </LayoutPageNumber>
            <button type="button" aria-label={t(`다음 ${unit}`, `Next ${unit}`)} className="toolbar-icon-btn disabled:opacity-35"
              disabled={pageIndex + 1 >= count} onClick={() => changePage(pageIndex + 1)}>
              <ChevronRight className="w-4 h-4" />
            </button>
          </div>
  );

  return (
    <div className="flex flex-col flex-1 min-h-0 min-w-0 bg-[var(--canvas)]" data-testid={`${format}-layout-view`}>
      {isDocx && editor ? (
        <div className="editor-subbar rich-tools flex shrink-0 items-center gap-1.5 overflow-x-auto px-2.5 py-1.5 border-b border-[var(--border)] text-xs">
          <span className="shrink-0 max-[359px]:sr-only">
            {measureBlanks && showCanvas && blankState === 'measuring'
              ? <span role="status" data-testid="docx-blank-status">{t("빈칸 확인 중", "Looking for blank fields")}<span className="sr-only"> {t("· 표 입력은 상단 양식 작성에서도 가능합니다.", "· You can also enter table values using Fill form.")}</span></span>
              : <>{dirty ? t('편집 양식', "Edited layout") : t('원본 양식', "Original layout")}<span className="hidden sm:inline"> {t("· 직접 편집", "· Edit directly")}</span></>}
          </span>
          {navigation}
          <div role="group" aria-label={t("문서 확대 및 축소", "Document zoom")} onMouseDown={event => event.preventDefault()} className="ml-auto flex items-center gap-1 shrink-0">
            <button type="button" aria-label={t("축소", "Zoom out")} className="toolbar-icon-btn disabled:opacity-35"
              onClick={() => changeZoom(scale - .25)} disabled={scale <= 1}><ZoomOut size={15}/></button>
            <span className="min-w-10 text-center tabular-nums">{Math.round(scale * 100)}%</span>
            <button type="button" aria-label={t("확대", "Zoom in")} className="toolbar-icon-btn disabled:opacity-35"
              onClick={() => changeZoom(scale + .25)} disabled={scale >= maxZoom}><ZoomIn size={15}/></button>
            <button type="button" aria-label={t("화면에 맞추기", "Fit to screen")} className={`toolbar-btn${scale === 1 ? ' active' : ''}`}
              onClick={() => changeZoom(1)}>{t("맞춤", "Fit")}</button>
          </div>
        </div>
      ) : <LayoutViewBanner dirty={dirty} right={navigation} />}
      {measureBlanks && showCanvas && blankState === 'limited' && (
        <p role="status" data-testid="docx-blank-status" className="shrink-0 px-3 py-1 text-xs text-[var(--text-secondary)]">
          {t("이 쪽의 빈칸 위치를 안전하게 확인하지 못했습니다. 표 입력은 상단 ‘양식 작성’에서 칸을 선택해 주세요.", "Could not locate empty cells on this page. Select a cell using Fill form in the toolbar.")}
        </p>
      )}
      {missingFonts.length > 0 && !failed && (
        <details className="shrink-0 max-h-[28%] overflow-y-auto border-b border-[var(--border)] px-3 py-1.5 text-xs text-[var(--text-secondary)]" data-testid="office-font-notice">
          <summary className="cursor-pointer">{t(`문서 글꼴 ${missingFonts.length}개 확인 필요`, `Check document fonts: ${missingFonts.length}`)}</summary>
          <p className="mt-1 break-words">{missingFonts.slice(0, 8).join(', ')}{missingFonts.length > 8 ? t(' 외', ' and others') : ''}</p>
          <FontSuggestions missing={missingFonts} />
          <button className="toolbar-btn mt-1" type="button" onClick={() => window.dispatchEvent(new Event('opendocs:fonts'))}>
            {t('글꼴 비교 · 추가', 'Compare / add fonts')}
          </button>
        </details>
      )}
      <div ref={scrollRef} data-layout-scroller style={{ touchAction: isDocx && editor ? 'pan-x pan-y' : undefined }} className={`flex-1 min-h-0 min-w-0 p-4 sm:p-8 ${isDocx ? 'overflow-auto' : ''}`}>
        <div ref={stageRef}
          className={isDocx ? 'min-h-full w-full grid justify-items-center content-start' : 'h-full w-full grid place-items-center'}
          aria-busy={!failed && !ready}>
          <div data-paper-preview="" ref={pageRef} style={{ position: 'relative', width: width || undefined }}>
          <canvas ref={canvasRef} role="img" aria-label={isDocx ? t(`원본 ${pageIndex + 1}쪽`, `Original page ${pageIndex + 1}`) : t(`원본 슬라이드 ${pageIndex + 1}`, `Original slide ${pageIndex + 1}`)}
            data-testid={`${format}-layout-canvas`} hidden={!showCanvas} className="bg-white shadow-md"
            style={{ width, height: 'auto' }} />
          {isDocx && editor && showCanvas && <LiveLayoutLayer key={pageIndex} editor={editor} runs={visibleRuns}
            width={width} precedingText={precedingText} ignoredTexts={ignoredTexts} native={native} formMode={formMode} />}
          </div>
          {failed ? (
            <LayoutViewError onSwitchToEdit={onSwitchToEdit} />
          ) : !showCanvas && (
            <LayoutViewLoading />
          )}
        </div>
      </div>
    </div>
  );
}
