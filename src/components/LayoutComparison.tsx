import { t } from '../i18n';
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight, Columns2, Layers, Loader2, SlidersHorizontal, X, ZoomIn, ZoomOut } from 'lucide-react';
import type { OpenDocument } from '../types/document';
import type { ApplicationOutput } from '../platform/originalRender';
import type { LayoutDiffDetail, LayoutDiffKind } from '../platform/layoutSignals';
import { useEditRegions } from '../hooks/useEditRegions';
import { openComparison, type ComparedPage } from '../platform/layoutComparison';

interface Props {
  doc: OpenDocument;
  output?: ApplicationOutput;
  beforeOutput?: ApplicationOutput;
  onClose: () => void;
}

type Scan = 'one' | 'next' | 'all';
type Result = 'same' | 'pixels' | 'paper' | 'added' | 'removed';
const resultLabels = (): Record<Result, string> => ({
  same: t('차이 없음', 'No difference'), pixels: t('화면 차이', 'Visual change'), paper: t('용지 크기', 'Paper size'), added: t('추가', 'Added'), removed: t('누락', 'Missing'),
});
function resultOf(page: ComparedPage): Result {
  if (!page.beforeSize) return 'added';
  if (!page.afterSize) return 'removed';
  return page.sizeChanged ? 'paper' : page.changedPixels ? 'pixels' : 'same';
}

type View = 'before' | 'difference' | 'after' | 'side-by-side' | 'slider' | 'overlay';
type ZoomLevel = 'fit' | 0.75 | 1 | 1.5 | 2;
const ZOOM_STEPS: ZoomLevel[] = ['fit', 0.75, 1, 1.5, 2];

function paper(size: ComparedPage['beforeSize']) {
  return size ? `${size.widthPt} × ${size.heightPt} pt` : t('해당 쪽 없음', 'Page unavailable');
}

function detailBadgeLabel(kind: LayoutDiffKind) {
  switch (kind) {
    case 'glyph-shift': return t('글자 위치', 'Glyph');
    case 'line-break': return t('줄바꿈', 'Wrap');
    case 'table-boundary': return t('표 경계', 'Table');
    case 'image-shift': return t('이미지 이동', 'Object');
    case 'font-change': return t('글꼴', 'Font');
  }
}

export function LayoutComparison({ doc, output, beforeOutput, onClose }: Props) {
  const [page, setPage] = useState<ComparedPage>();
  const [counts, setCounts] = useState<[number, number]>([0, 0]);
  const [view, setView] = useState<View>('difference');
  const [zoom, setZoom] = useState<ZoomLevel>('fit');
  const [splitPct, setSplitPct] = useState(50);
  const [splitAxis, setSplitAxis] = useState<'vertical' | 'horizontal'>('vertical');
  const [overlayAlpha, setOverlayAlpha] = useState(50);
  const [overlayDiffMask, setOverlayDiffMask] = useState(true);
  const [activeDetailIndex, setActiveDetailIndex] = useState<number | null>(null);
  const [busy, setBusy] = useState(t('문서를 비교하고 있습니다.', 'Comparing documents…'));
  const [error, setError] = useState('');
  const [message, setMessage] = useState('');
  const canvas = useRef<HTMLCanvasElement>(null);
  const leftCanvasRef = useRef<HTMLCanvasElement>(null);
  const rightCanvasRef = useRef<HTMLCanvasElement>(null);
  const sliderCanvasRef = useRef<HTMLCanvasElement>(null);
  const overlayCanvasRef = useRef<HTMLCanvasElement>(null);
  const leftPaneRef = useRef<HTMLDivElement>(null);
  const rightPaneRef = useRef<HTMLDivElement>(null);
  const compareScrollRef = useRef<HTMLDivElement>(null);
  const [fitSize, setFitSize] = useState<{ w: number; h: number }>();
  const syncingScroll = useRef(false);
  const sliderDragging = useRef(false);
  const [areaIndex, setAreaIndex] = useState(0);
  const [results, setResults] = useState(new Map<number, Result>());
  const [scanning, setScanning] = useState(false);
  const cancel = useRef(false);
  const load = useRef<(index: number, scan?: Scan) => void>(() => {});
  const modal = useRef<HTMLDialogElement>(null);
  const image = view === 'before' ? page?.before : view === 'after' ? page?.after : page?.difference ?? page?.after ?? page?.before;
  const selection = useEditRegions(canvas, page, view === 'difference', image, !!busy || !!error);
  const { reset: resetSelection, reviewed } = selection;

  useEffect(() => {
    const node = modal.current!;
    node.showModal();
    return () => node.close();
  }, []);

  useEffect(() => {
    return () => {
      for (const ref of [canvas, leftCanvasRef, rightCanvasRef, sliderCanvasRef, overlayCanvasRef]) {
        if (ref.current) ref.current.width = ref.current.height = 0;
      }
    };
  }, []);

  const labels = {
    before: beforeOutput ? t('편집 전 출력', 'Previous output') : !output ? t('마지막 저장본', 'Last saved version') : output.origin === 'direct' ? t('원본 앱 출력', 'Original app output') : output.origin === 'bundle' ? t('묶음 PDF', 'Package PDF') : t('참고 PDF', 'Reference PDF'),
    after: beforeOutput ? t('편집 후 출력', 'Updated output') : output ? 'OpenDocs' : t('편집본', 'Edited version'),
    difference: t('차이 표시', 'Differences'),
    'side-by-side': t('좌우 대조', 'Side by side'),
    slider: t('슬라이더', 'Slider'),
    overlay: t('겹쳐 보기', 'Overlay'),
  };

  useEffect(() => {
    const controller = new AbortController();
    cancel.current = false;
    const { signal } = controller;
    let task: Promise<void> | undefined;
    let pair: Awaited<ReturnType<typeof openComparison>> | undefined;
    let running = false;
    const checked = new Map<number, Result>();
    setPage(undefined);
    setAreaIndex(0);
    setActiveDetailIndex(null);
    setResults(new Map());
    resetSelection();
    setScanning(false);
    setCounts([0, 0]);
    setError('');
    setMessage('');
    setBusy(t('문서를 비교하고 있습니다.', 'Comparing documents…'));
    function fail(err: unknown) {
      if (signal.aborted) return;
      setError(err instanceof Error ? err.message : t('이 문서의 양식을 비교할 수 없습니다.', 'Cannot compare layouts for this document.'));
      setBusy('');
    }
    async function display(start: number, scan: Scan) {
      if (!pair || running || signal.aborted) return;
      running = true;
      cancel.current = false;
      setScanning(scan !== 'one');
      setMessage('');
      let index = start;
      try {
        for (; index < pair.count; index++) {
          signal.throwIfAborted();
          if (cancel.current) break;
          if (scan === 'all' && checked.has(index)) continue;
          if (scan === 'next' && checked.get(index) === 'same') continue;
          setBusy(t(`${index + 1} / ${pair.count}쪽 비교 중…`, `Comparing page ${index + 1} of ${pair.count}…`));
          const next = await pair.read(index, scan === 'all');
          signal.throwIfAborted();
          checked.set(index, resultOf(next));
          if (cancel.current) break;
          if (scan === 'one' || (scan === 'next' && checked.get(index) !== 'same')) {
            setAreaIndex(0);
            setActiveDetailIndex(null);
            setPage(next);
            setView((current) =>
              current === 'side-by-side' || current === 'slider' || current === 'overlay'
                ? (next.before && next.after ? current : next.difference ? 'difference' : next.before ? 'before' : 'after')
                : (next.difference ? 'difference' : next.before ? 'before' : 'after'),
            );
            return;
          }
          await new Promise(resolve => setTimeout(resolve, 0));
        }
        if (signal.aborted) return;
        if (cancel.current && checked.size !== pair.count) setMessage(t('검사를 멈췄습니다. 이어서 검사할 수 있습니다.', 'Check paused. You can resume it.'));
        else if (scan === 'next' && !cancel.current) setMessage(t('이후 쪽에서 차이를 찾지 못했습니다.', 'No differences on later pages.'));
      } catch (err) {
        if (signal.aborted) return;
        checked.delete(index);
        if (!checked.size) throw err;
        setMessage(t(`${index + 1}쪽 검사 실패. `, `Could not check page ${index + 1}. `) + (err instanceof Error ? err.message : t('다시 시도하세요.', 'Try again.')));
      } finally {
        running = false;
        if (!signal.aborted) {
          setBusy('');
          setScanning(false);
          setResults(new Map(checked));
        }
      }
    }
    task = openComparison(doc, beforeOutput?.pdf ?? output?.pdf, signal,
      beforeOutput ? output : undefined, output?.source).then(session => {
      pair = session;
      if (signal.aborted) return;
      setCounts([session.beforeCount, session.afterCount]);
      load.current = (index, scan = 'one') => {
        if (!running && !signal.aborted) task = display(index, scan).catch(fail);
      };
      return display(0, 'one');
    }).catch(fail);
    return () => {
      load.current = () => {};
      controller.abort();
      void task?.finally(() => pair?.destroy());
    };
  }, [doc, output, beforeOutput, resetSelection]);

  // Paint side-by-side canvases when active
  useLayoutEffect(() => {
    if (view !== 'side-by-side' || !page) return;
    const paint = (target: HTMLCanvasElement | null, img: ImageData | undefined) => {
      if (!target) return;
      if (!img) { target.width = target.height = 0; return; }
      target.width = img.width;
      target.height = img.height;
      target.getContext('2d')?.putImageData(img, 0, 0);
    };
    paint(leftCanvasRef.current, page.before);
    paint(rightCanvasRef.current, page.after);
  }, [view, page]);

  // Paint curtain slider composite
  useLayoutEffect(() => {
    const target = sliderCanvasRef.current;
    if (view !== 'slider' || !page?.before || !page.after || !target) return;
    const { width, height } = page.before;
    target.width = width;
    target.height = height;
    const ctx = target.getContext('2d');
    if (!ctx) return;
    if (splitAxis === 'vertical') {
      const splitX = Math.max(0, Math.min(width, Math.round((width * splitPct) / 100)));
      if (splitX > 0) ctx.putImageData(page.before, 0, 0, 0, 0, splitX, height);
      if (splitX < width) ctx.putImageData(page.after, 0, 0, splitX, 0, width - splitX, height);
    } else {
      const splitY = Math.max(0, Math.min(height, Math.round((height * splitPct) / 100)));
      if (splitY > 0) ctx.putImageData(page.before, 0, 0, 0, 0, width, splitY);
      if (splitY < height) ctx.putImageData(page.after, 0, 0, 0, splitY, width, height - splitY);
    }
  }, [view, page, splitPct, splitAxis]);

  // Paint onion-skin overlay composite
  useLayoutEffect(() => {
    const target = overlayCanvasRef.current;
    if (view !== 'overlay' || !page?.before || !page.after || !target) return;
    const { width, height, data: a } = page.before;
    const b = page.after.data;
    const diff = page.difference?.data;
    target.width = width;
    target.height = height;
    const ctx = target.getContext('2d');
    if (!ctx) return;
    const blended = new ImageData(width, height);
    const out = blended.data;
    const tAfter = overlayAlpha / 100;
    const tBefore = 1 - tAfter;
    for (let i = 0; i < out.length; i += 4) {
      let r = a[i] * tBefore + b[i] * tAfter;
      let g = a[i + 1] * tBefore + b[i + 1] * tAfter;
      let bl = a[i + 2] * tBefore + b[i + 2] * tAfter;
      if (overlayDiffMask && diff && diff[i] > diff[i + 1] + 40) {
        r = Math.min(255, r * 0.65 + 216 * 0.35);
        g = g * 0.65 + 23 * 0.35;
        bl = bl * 0.65 + 65 * 0.35;
      }
      out[i] = r;
      out[i + 1] = g;
      out[i + 2] = bl;
      out[i + 3] = 255;
    }
    ctx.putImageData(blended, 0, 0);
  }, [view, page, overlayAlpha, overlayDiffMask]);

  const activeDetail: LayoutDiffDetail | undefined =
    activeDetailIndex !== null && page?.details ? page.details[activeDetailIndex] : undefined;

  useLayoutEffect(() => {
    const scroller = canvas.current?.parentElement?.parentElement ?? leftPaneRef.current ?? sliderCanvasRef.current?.parentElement?.parentElement;
    if (!page || !scroller) return;
    if (activeDetail?.rect && zoom !== 'fit') {
      const pxScale = (page.scale || 1) * zoom;
      const cx = (activeDetail.rect.x + activeDetail.rect.width / 2) * pxScale;
      const cy = (activeDetail.rect.y + activeDetail.rect.height / 2) * pxScale;
      scroller.scrollTo(Math.max(0, cx - scroller.clientWidth / 2), Math.max(0, cy - scroller.clientHeight / 2));
      return;
    }
    const area = page.areas[areaIndex];
    if (zoom === 'fit' || !area) { scroller.scrollTo(0, 0); return; }
    const x = Math.min((area.left + area.right) / 2, area.left + scroller.clientWidth * 0.4) * zoom;
    const y = Math.min((area.top + area.bottom) / 2, area.top + scroller.clientHeight * 0.4) * zoom;
    scroller.scrollTo(12 + x - scroller.clientWidth / 2, 12 + y - scroller.clientHeight / 2);
  }, [page, zoom, areaIndex, activeDetail]);

  const syncPaneScroll = useCallback((source: HTMLDivElement | null, target: HTMLDivElement | null) => {
    if (!source || !target || syncingScroll.current) return;
    syncingScroll.current = true;
    target.scrollLeft = source.scrollLeft;
    target.scrollTop = source.scrollTop;
    requestAnimationFrame(() => { syncingScroll.current = false; });
  }, []);

  const updateSliderFromPointer = (clientX: number, clientY: number, element: HTMLElement) => {
    const rect = element.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    const ratio = splitAxis === 'vertical'
      ? (clientX - rect.left) / rect.width
      : (clientY - rect.top) / rect.height;
    setSplitPct(Math.max(0, Math.min(100, ratio * 100)));
  };

  const number = (page?.index ?? 0) + 1;
  const count = Math.max(...counts);
  const nextDisabled = !!busy || number >= count;
  const changed = [...results].filter(([, r]) => r !== 'same').sort(([a], [b]) => a - b);
  const areas = page?.areas.length ?? 0;
  const marked = page && reviewed.get(page.index);
  const outside = changed.filter(([i, kind]) => kind !== 'pixels' || reviewed.get(i)?.outside !== 0);
  const complete = !busy && count > 0 && results.size === count;
  const hasBoth = Boolean(page?.before && page?.after && !page.sizeChanged);

  const zoomIdx = ZOOM_STEPS.indexOf(zoom);
  const canvasStyle = (img?: ImageData): React.CSSProperties | undefined => {
    if (!img) return undefined;
    if (zoom === 'fit') {
      return fitSize ? { maxWidth: fitSize.w, maxHeight: fitSize.h } : undefined;
    }
    return { width: Math.round(img.width * zoom), height: Math.round(img.height * zoom), maxWidth: 'none', maxHeight: 'none' };
  };

  useLayoutEffect(() => {
    const el = compareScrollRef.current;
    if (!el || zoom !== 'fit' || view === 'side-by-side') {
      setFitSize(undefined);
      return;
    }
    const measure = () => {
      const style = getComputedStyle(el);
      const px = (parseFloat(style.paddingLeft) || 0) + (parseFloat(style.paddingRight) || 0);
      const py = (parseFloat(style.paddingTop) || 0) + (parseFloat(style.paddingBottom) || 0);
      const w = Math.max(80, Math.floor(el.clientWidth - px));
      const h = Math.max(80, Math.floor(el.clientHeight - py));
      setFitSize((prev) => (prev && prev.w === w && prev.h === h ? prev : { w, h }));
    };
    measure();
    let ro: ResizeObserver | undefined;
    if (typeof ResizeObserver === 'function') {
      ro = new ResizeObserver(measure);
      ro.observe(el);
    }
    return () => ro?.disconnect();
  }, [zoom, view, page, busy, error, selection.active]);

  const highlightOverlay = activeDetail?.rect && page ? (() => {
    const srcImg = page.before ?? page.after;
    if (!srcImg) return null;
    const scale = page.scale || 1;
    const leftPct = Math.max(0, Math.min(100, (activeDetail.rect.x * scale / srcImg.width) * 100));
    const topPct = Math.max(0, Math.min(100, (activeDetail.rect.y * scale / srcImg.height) * 100));
    const widthPct = Math.max(1.5, Math.min(100 - leftPct, (activeDetail.rect.width * scale / srcImg.width) * 100));
    const heightPct = Math.max(1.2, Math.min(100 - topPct, (activeDetail.rect.height * scale / srcImg.height) * 100));
    return (
      <div
        aria-hidden="true"
        className="pointer-events-none absolute border-2 border-amber-500 bg-amber-400/20 rounded-sm shadow-sm"
        style={{ left: `${leftPct}%`, top: `${topPct}%`, width: `${widthPct}%`, height: `${heightPct}%` }}
      />
    );
  })() : null;

  return (
    <dialog ref={modal} aria-modal="true" aria-label={t('양식 비교', 'Compare layouts')} data-testid="layout-comparison"
      onCancel={e => e.preventDefault()}
      className="m-auto w-[min(68rem,96vw)] max-w-none rounded-xl bg-[var(--surface)] text-[var(--text-primary)] backdrop:bg-black/45"
      onClick={onClose}>
      <div onClick={e => e.stopPropagation()}
        className="flex flex-col w-full h-[90dvh] overflow-hidden bg-[var(--surface)] rounded-xl shadow-2xl text-xs">
        <header className="flex gap-2 items-center border-b border-[var(--border)] px-3 py-2">
          <h2 className="text-sm font-semibold shrink-0">{t('양식 비교', 'Compare layouts')}</h2>
          <span className="truncate text-[var(--text-secondary)]">{doc.name}</span>
          <div className="ml-auto shrink-0">
            {scanning ? <button className="toolbar-btn max-sm:min-h-10" onClick={() => { cancel.current = true; }}>{t('검사 중지', 'Stop')}</button>
              : count > 1 && !complete && <button className="toolbar-btn max-sm:min-h-10 text-[var(--accent)]" disabled={!!busy}
                onClick={() => load.current(0, 'all')}>{t('전체 쪽 검사', 'Check all pages')}</button>}
          </div>
          <button type="button" className="toolbar-icon-btn shrink-0 max-sm:min-h-10" autoFocus aria-label={t('비교 닫기', 'Close comparison')} onClick={onClose}><X size={18} /></button>
        </header>
        {error ? <div role="alert" className="m-auto max-w-sm p-5 leading-relaxed">{error}</div> : <>
          <div className="flex flex-wrap items-center justify-between gap-1.5 p-2 sm:px-4 border-b border-[var(--border)]">
            <div role="group" aria-label={t('비교 화면', 'Comparison view')} className="flex flex-wrap gap-1">
              {(['before', 'difference', 'after'] as const).map(key => (
                <button type="button" key={key} disabled={!page?.[key] || !!busy}
                  aria-pressed={view === key} onClick={() => setView(key)}
                  className={`toolbar-btn !text-xs max-sm:min-h-10 disabled:opacity-50 ${view === key ? 'active' : ''}`}>{labels[key]}</button>
              ))}
              <button type="button" data-testid="compare-mode-slider" disabled={!hasBoth || !!busy}
                aria-pressed={view === 'slider'} onClick={() => setView('slider')}
                className={`toolbar-btn !text-xs gap-1 max-sm:min-h-10 disabled:opacity-50 ${view === 'slider' ? 'active' : ''}`}>
                <SlidersHorizontal size={13} />{labels.slider}
              </button>
              <button type="button" data-testid="compare-mode-side" disabled={!(page?.before && page?.after) || !!busy}
                aria-pressed={view === 'side-by-side'} onClick={() => setView('side-by-side')}
                className={`toolbar-btn !text-xs gap-1 max-sm:min-h-10 disabled:opacity-50 ${view === 'side-by-side' ? 'active' : ''}`}>
                <Columns2 size={13} />{labels['side-by-side']}
              </button>
              <button type="button" data-testid="compare-mode-overlay" disabled={!hasBoth || !!busy}
                aria-pressed={view === 'overlay'} onClick={() => setView('overlay')}
                className={`toolbar-btn !text-xs gap-1 max-sm:min-h-10 disabled:opacity-50 ${view === 'overlay' ? 'active' : ''}`}>
                <Layers size={13} />{labels.overlay}
              </button>
            </div>
            <div role="group" aria-label={t('비교 배율', 'Comparison zoom')} className="flex items-center gap-1 shrink-0">
              <button type="button" aria-label={t('비교 축소', 'Zoom out')} disabled={!page || zoomIdx <= 1}
                onClick={() => setZoom(ZOOM_STEPS[Math.max(1, zoomIdx - 1)])} className="toolbar-icon-btn">
                <ZoomOut size={15} />
              </button>
              <button type="button" aria-label={zoom === 'fit' ? t('비교 확대', 'Zoom in') : t('쪽 맞춤', 'Fit page')} disabled={!page}
                onClick={() => setZoom(zoom === 'fit' ? 1.5 : 'fit')} className={`toolbar-btn !text-xs min-w-12 justify-center ${zoom === 'fit' ? 'active' : ''}`}>
                {zoom === 'fit' ? t('맞춤', 'Fit') : `${Math.round(zoom * 100)}%`}
              </button>
              <button type="button" aria-label={t('한 단계 확대', 'Step zoom in')} disabled={!page || zoom === 2}
                onClick={() => setZoom(zoom === 'fit' ? 1 : ZOOM_STEPS[Math.min(ZOOM_STEPS.length - 1, zoomIdx + 1)])} className="toolbar-icon-btn">
                <ZoomIn size={15} />
              </button>
            </div>
          </div>

          {view === 'slider' && hasBoth && (
            <div className="flex flex-wrap items-center gap-2 px-3 py-1.5 border-b border-[var(--border)] bg-[var(--surface-muted)]">
              <span className="font-medium">{t('분할 위치', 'Split')} {Math.round(splitPct)}%</span>
              <input type="range" min={0} max={100} value={Math.round(splitPct)}
                aria-label={t('비교 슬라이더 비율', 'Comparison split percentage')}
                onChange={(e) => setSplitPct(Number(e.target.value))}
                className="w-36 sm:w-48 accent-[var(--accent)]" />
              <button type="button" className="toolbar-btn !text-xs" onClick={() => setSplitAxis(a => a === 'vertical' ? 'horizontal' : 'vertical')}>
                {splitAxis === 'vertical' ? t('세로 분할 중 (가로로)', 'Vertical split') : t('가로 분할 중 (세로로)', 'Horizontal split')}
              </button>
              <span className="ml-auto text-[var(--text-secondary)]">
                {splitAxis === 'vertical' ? `${labels.before} ◀ | ▶ ${labels.after}` : `${labels.before} ▲ / ▼ ${labels.after}`}
              </span>
            </div>
          )}

          {view === 'overlay' && hasBoth && (
            <div className="flex flex-wrap items-center gap-2 px-3 py-1.5 border-b border-[var(--border)] bg-[var(--surface-muted)]">
              <span>{labels.before}</span>
              <input type="range" min={0} max={100} value={overlayAlpha}
                aria-label={t('원본과 수정본 겹쳐 보기 투명도', 'Before and after overlay opacity')}
                onChange={(e) => setOverlayAlpha(Number(e.target.value))}
                className="w-36 sm:w-52 accent-[var(--accent)]" />
              <span>{labels.after} ({overlayAlpha}%)</span>
              <label className="ml-auto flex items-center gap-1.5 cursor-pointer">
                <input type="checkbox" checked={overlayDiffMask} onChange={(e) => setOverlayDiffMask(e.target.checked)} />
                <span>{t('차이 영역 빨강 강조', 'Highlight differences')}</span>
              </label>
            </div>
          )}

          {count > 1 && <div className="flex flex-wrap gap-2 justify-between items-center border-b border-[var(--border)] px-3 py-1.5 bg-[var(--surface-muted)]">
            <span data-testid="compare-progress" className="tabular-nums">
              {complete ? t(`전체 ${count}쪽 검사 완료`, `Checked all ${count} pages`) : t(`${results.size} / ${count}쪽 확인`, `Checked ${results.size} of ${count} pages`)}
              {complete && (changed.length ? t(` · 차이 ${changed.length}쪽`, ` · Pages with changes: ${changed.length}`) : t(' · 표시 차이 없음', ' · No visible changes'))}
            </span>
            {changed.length > 0 && <select className="max-w-full p-1 max-sm:min-h-9 rounded border border-[var(--border)] bg-[var(--surface)]"
              aria-label={t('차이가 있는 쪽', 'Pages with changes')} value={page && changed.some(([index]) => page.index === index) ? page.index : ''}
              disabled={!!busy} onChange={event => load.current(Number(event.target.value))}>
              <option value="" disabled>{t('차이가 있는 쪽', 'Pages with changes')}</option>
              {changed.map(([index, result]) => <option key={index} value={index}>{index + 1}{t('쪽 ·', ' ·')} {result === 'pixels' && reviewed.get(index)?.outside === 0 ? t('수정 범위 안', 'Inside selection') : resultLabels()[result]}</option>)}
            </select>}
          </div>}

          {!!page?.details?.length && !busy && (
            <div className="flex flex-wrap items-center gap-1.5 px-3 py-1.5 border-b border-[var(--border)] max-h-20 overflow-y-auto" data-testid="layout-diff-details">
              {page.details.map((detail, idx) => (
                <button
                  key={`${detail.kind}-${idx}`}
                  type="button"
                  onClick={() => {
                    setActiveDetailIndex(current => current === idx ? null : idx);
                    if (detail.rect && zoom === 'fit') setZoom(1.5);
                  }}
                  className={`inline-flex items-center gap-1 px-2 py-0.5 rounded border text-[11px] text-left ${
                    activeDetailIndex === idx
                      ? 'border-amber-600 bg-amber-100 text-amber-950 dark:bg-amber-900/50 dark:text-amber-100 font-semibold'
                      : detail.severity === 'warn'
                        ? 'border-rose-300 bg-rose-50 text-rose-900 dark:border-rose-800 dark:bg-rose-950/40 dark:text-rose-200'
                        : 'border-[var(--border)] bg-[var(--surface-muted)] text-[var(--text-primary)]'
                  }`}
                >
                  <span className="font-semibold">{detailBadgeLabel(detail.kind)}</span>
                  <span className="truncate max-w-[260px]">{detail.label}</span>
                </button>
              ))}
            </div>
          )}

          {view === 'difference' && selection.canDraw && <div role="group" aria-label={t('수정 범위 검사', 'Check edit area')}
            className="flex items-center flex-wrap gap-1 px-2 py-1 border-b border-[var(--border)]">
            <button className={`toolbar-btn !text-xs max-sm:min-h-9 ${selection.active ? 'active' : ''}`}
              aria-pressed={selection.active} onClick={selection.toggle}>
              {selection.active ? t('지정 취소', 'Cancel selection') : t('수정 범위 지정', 'Select edit area')}
            </button>
            {selection.active && page && areas > 0 && <button className="toolbar-btn !text-xs max-sm:min-h-9"
              onClick={() => selection.add(page.areas[areaIndex])}>{t('현재 차이 영역 선택', 'Select current difference')}</button>}
            {marked && <button className="toolbar-btn !text-xs max-sm:min-h-9" onClick={selection.undo}>{t('마지막 범위 취소', 'Undo last area')}</button>}
            {selection.active && <span>{t('수정한 부분만 드래그하세요.', 'Drag over the edited area only.')}</span>}
          </div>}

          {view === 'side-by-side' ? (
            <div className="flex-1 min-h-0 grid grid-cols-1 sm:grid-cols-2 gap-2 p-2 bg-[var(--canvas)] overflow-hidden" data-testid="compare-side-by-side">
              <div ref={leftPaneRef} onScroll={() => syncPaneScroll(leftPaneRef.current, rightPaneRef.current)}
                className="flex flex-col min-h-0 overflow-auto rounded border border-[var(--border)] bg-[var(--canvas)] p-2">
                <div className="text-center font-medium text-[var(--text-secondary)] mb-1 shrink-0">{labels.before}</div>
                <div className="relative m-auto shrink-0">
                  <canvas ref={leftCanvasRef} style={canvasStyle(page?.before)}
                    aria-label={`${labels.before} ${number}`}
                    className={`shadow-md bg-white ${zoom === 'fit' ? 'max-w-full max-h-full object-contain' : ''} ${page?.before ? '' : 'hidden'}`} />
                  {highlightOverlay}
                </div>
              </div>
              <div ref={rightPaneRef} onScroll={() => syncPaneScroll(rightPaneRef.current, leftPaneRef.current)}
                className="flex flex-col min-h-0 overflow-auto rounded border border-[var(--border)] bg-[var(--canvas)] p-2">
                <div className="text-center font-medium text-[var(--text-secondary)] mb-1 shrink-0">{labels.after}</div>
                <div className="relative m-auto shrink-0">
                  <canvas ref={rightCanvasRef} style={canvasStyle(page?.after)}
                    aria-label={`${labels.after} ${number}`}
                    className={`shadow-md bg-white ${zoom === 'fit' ? 'max-w-full max-h-full object-contain' : ''} ${page?.after ? '' : 'hidden'}`} />
                  {highlightOverlay}
                </div>
              </div>
            </div>
          ) : view === 'slider' ? (
            <div ref={compareScrollRef} data-testid="compare-scroll" className="flex min-h-0 flex-1 overflow-auto bg-[var(--canvas)] p-3">
              <div className="relative m-auto shrink-0 select-none"
                style={{ touchAction: 'none' }}
                onPointerDown={(e) => {
                  if (e.button !== 0 && e.pointerType === 'mouse') return;
                  sliderDragging.current = true;
                  e.currentTarget.setPointerCapture(e.pointerId);
                  updateSliderFromPointer(e.clientX, e.clientY, e.currentTarget);
                }}
                onPointerMove={(e) => {
                  if (sliderDragging.current) updateSliderFromPointer(e.clientX, e.clientY, e.currentTarget);
                }}
                onPointerUp={(e) => {
                  sliderDragging.current = false;
                  if (e.currentTarget.hasPointerCapture(e.pointerId)) e.currentTarget.releasePointerCapture(e.pointerId);
                }}
                onPointerCancel={() => { sliderDragging.current = false; }}>
                <canvas ref={sliderCanvasRef} style={canvasStyle(page?.before)}
                  aria-label={t(`원본과 수정본 슬라이더 비교 ${number}쪽`, `Slider comparison page ${number}`)}
                  className={`block shadow-md bg-white ${zoom === 'fit' ? (fitSize ? 'object-contain' : 'max-w-full max-h-[60dvh] object-contain') : ''}`} />
                {highlightOverlay}
                <div
                  role="slider"
                  tabIndex={0}
                  data-testid="compare-curtain-handle"
                  aria-label={t('원본·수정본 비교 슬라이더', 'Original vs edited comparison slider')}
                  aria-valuemin={0}
                  aria-valuemax={100}
                  aria-valuenow={Math.round(splitPct)}
                  onKeyDown={(e) => {
                    const step = e.shiftKey ? 10 : 2;
                    if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') { e.preventDefault(); setSplitPct(v => Math.max(0, v - step)); }
                    if (e.key === 'ArrowRight' || e.key === 'ArrowDown') { e.preventDefault(); setSplitPct(v => Math.min(100, v + step)); }
                  }}
                  style={splitAxis === 'vertical'
                    ? { left: `${splitPct}%`, top: 0, bottom: 0, width: 2, transform: 'translateX(-1px)' }
                    : { top: `${splitPct}%`, left: 0, right: 0, height: 2, transform: 'translateY(-1px)' }}
                  className="absolute bg-[var(--accent)] focus:outline-none">
                  <span className="absolute top-1/2 left-1/2 -translate-x-1/2 -translate-y-1/2 min-w-11 min-h-11 rounded-full grid place-items-center">
                    <span className="w-7 h-7 rounded-full bg-[var(--accent)] text-white shadow-md grid place-items-center text-[10px] font-bold">
                      {splitAxis === 'vertical' ? '⇄' : '⇅'}
                    </span>
                  </span>
                </div>
              </div>
            </div>
          ) : view === 'overlay' ? (
            <div ref={compareScrollRef} data-testid="compare-scroll" className="flex min-h-0 flex-1 overflow-auto bg-[var(--canvas)] p-3">
              <div className="relative m-auto shrink-0">
                <canvas ref={overlayCanvasRef} style={canvasStyle(page?.before)}
                  aria-label={t(`원본과 수정본 겹쳐 보기 ${number}쪽`, `Overlay comparison page ${number}`)}
                  className={`shadow-md bg-white ${zoom === 'fit' ? (fitSize ? 'object-contain' : 'max-w-full max-h-[60dvh] object-contain') : ''}`} />
                {highlightOverlay}
              </div>
            </div>
          ) : (
            <div ref={compareScrollRef} data-testid="compare-scroll" className="flex min-h-0 flex-1 overflow-auto bg-[var(--canvas)] p-3">
              <div className="relative m-auto shrink-0">
                <canvas ref={canvas} aria-label={t(`${labels[view]} ${number}쪽`, `${labels[view]} page ${number}`)} {...selection.handlers}
                  style={{
                    ...(selection.active ? { touchAction: 'none', cursor: 'crosshair' } : undefined),
                    ...canvasStyle(image),
                  }}
                  className={`shadow-md bg-white ${zoom === 'fit' ? (fitSize ? 'object-contain' : 'max-w-full max-h-[60dvh] object-contain') : ''} ${page ? '' : 'hidden'}`} />
                {highlightOverlay}
              </div>
            </div>
          )}

          {areas > 1 && !busy && <div className="flex justify-center items-center gap-2 pt-1" role="group" aria-label={t('쪽 안의 차이', 'Differences on page')}>
            <button aria-label={t('이전 차이 영역', 'Previous difference')} className="toolbar-icon-btn max-sm:min-h-10 max-sm:min-w-10"
              onClick={() => { if (zoom === 'fit') setZoom(1.5); setAreaIndex((areaIndex + areas - 1) % areas); }}><ChevronLeft size={16} /></button>
            <button className="toolbar-btn tabular-nums max-sm:min-h-10" onClick={() => { if (zoom === 'fit') setZoom(1.5); }}>
              {t('차이 영역', 'Difference')} {areaIndex + 1} / {areas}
            </button>
            <button aria-label={t('다음 차이 영역', 'Next difference')} className="toolbar-icon-btn max-sm:min-h-10 max-sm:min-w-10"
              onClick={() => { if (zoom === 'fit') setZoom(1.5); setAreaIndex((areaIndex + 1) % areas); }}><ChevronRight size={16} /></button>
          </div>}
          <div className="px-3 pt-1.5 text-center leading-relaxed" role="status">
            {counts[0] !== counts[1] && <p className="font-semibold">{t('쪽 수가 다릅니다.', 'Page counts differ.')} {labels.before} {counts[0]}{t('쪽 ·', ' pages ·')} {labels.after} {counts[1]}{t('쪽', ' pages')}</p>}
            {busy ? <p><Loader2 className="inline animate-spin mr-1" size={14} />{busy}</p> : page && <>
              {page.warnings?.map(warning => <p key={warning} className="font-semibold [overflow-wrap:anywhere]">{warning}</p>)}
              {page.sizeChanged && <p>{labels.before} {paper(page.beforeSize)} · {labels.after} {paper(page.afterSize)}</p>}
              {page.difference && (page.changedPixels
                ? <p>{number}{t('쪽에서', ' —')} {page.changedPixels.toLocaleString('ko-KR')}{t('개 픽셀이 다릅니다.', ' pixels differ.')}{view === 'difference' && (marked ? t(' 범위 안은 파란색, 밖은 빨간색입니다.', ' Blue shows changes inside the selection and red shows changes outside.') : t(' 차이를 빨간색으로 표시합니다.', ' Differences appear in red.'))}</p>
                : <p>{t('이 쪽의 비교 이미지에서 픽셀 차이가 없습니다.', 'No pixel differences on this page.')}</p>)}
              {marked && <p className="font-medium">{number}{t('쪽 수정 범위 밖 차이', ' — changes outside the selection:')} {marked.outside.toLocaleString('ko-KR')}{t('픽셀', ' pixels')}</p>}
              {reviewed.size > 0 && count > 1 && <p>{complete
                ? t(`전체 문서에서 수정 범위 밖 차이 또는 용지 변경 ${outside.length}쪽`, `Pages with changes outside the selection or a different paper size: ${outside.length}`)
                : t('아직 모든 쪽을 확인하지 않았습니다.', 'Some pages remain unchecked.')}</p>}
              {message && <p>{message}</p>}
            </>}
            <p className="text-[var(--text-secondary)]">{output?.origin === 'reference' || beforeOutput?.origin === 'reference' ? t('직접 선택한 참고 PDF입니다. ', 'Manually selected reference PDF. ') : ''}
              {beforeOutput ? t('두 PDF의 인쇄 화면을 같은 배율로 비교합니다. 입력한 글자도 포함합니다.', 'Compares both PDFs at the same scale, including entered text.') :
                output ? t('글꼴이나 그리는 방식에 따라 차이가 날 수 있습니다.', 'Fonts and rendering can affect the results.') : t('이 기기에서 편집한 글자를 포함해 비교합니다.', 'Includes text edited on this device.')}
              {doc.format === 'xlsx' && t(' 보이는 시트 전체가 대상입니다.', ' Includes all visible sheets.')}</p>
          </div>
          <footer className="flex justify-center items-center gap-2 p-2 max-sm:[&_button]:min-h-10 max-sm:[&_button]:min-w-10">
            <button aria-label={t('이전 쪽', 'Previous page')} className="toolbar-icon-btn disabled:opacity-40" disabled={!!busy || number <= 1}
              onClick={() => load.current(number - 2)}><ChevronLeft size={17} /></button>
            <span className="tabular-nums">{count ? `${number} / ${count}` : '…'}</span>
            <button aria-label={t('다음 쪽', 'Next page')} className="toolbar-icon-btn disabled:opacity-40" disabled={nextDisabled}
              onClick={() => load.current(number)}><ChevronRight size={17} /></button>
            {count > 1 && <button className="toolbar-btn disabled:opacity-40" disabled={nextDisabled}
              onClick={() => load.current(number, 'next')}>{t('다음 차이 찾기', 'Find next difference')}</button>}
          </footer>
        </>}
      </div>
    </dialog>
  );
}
