import { useEffect, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight, Loader2 } from 'lucide-react';
import { loadOfficeLayout, type OfficeLayout, type OfficeLayoutFormat } from '../platform/officeLayout';

interface OfficeLayoutViewProps {
  format: OfficeLayoutFormat;
  bytes: Uint8Array;
  dirty: boolean;
  onSwitchToEdit: () => void;
}

export function OfficeLayoutView({ format, bytes, dirty, onSwitchToEdit }: OfficeLayoutViewProps) {
  const isDocx = format === 'docx';
  const unit = isDocx ? '쪽' : '슬라이드';
  const scrollRef = useRef<HTMLDivElement>(null);
  const stageRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [size, setSize] = useState({ width: 0, height: 0 });
  const [source, setSource] = useState<{ bytes: Uint8Array; layout: OfficeLayout | null }>();
  const [index, setIndex] = useState(0);
  const [frame, setFrame] = useState<{
    layout: OfficeLayout;
    index: number;
    width: number;
    failed: boolean;
  }>();

  useEffect(() => {
    const stage = stageRef.current;
    if (!stage) return;
    const observer = new ResizeObserver(([entry]) => {
      setSize({ width: entry.contentRect.width, height: entry.contentRect.height });
    });
    observer.observe(stage);
    return () => observer.disconnect();
  }, []);

  useEffect(() => {
    let cancelled = false;
    let layout: OfficeLayout | undefined;
    void loadOfficeLayout(format, bytes).then((opened) => {
      if (cancelled) {
        opened.destroy();
        return;
      }
      layout = opened;
      setSource({ bytes, layout: opened });
    }).catch(() => {
      if (!cancelled) setSource({ bytes, layout: null });
    });
    return () => {
      cancelled = true;
      layout?.destroy();
    };
  }, [format, bytes]);

  const currentSource = source?.bytes === bytes ? source : undefined;
  const layout = currentSource?.layout;
  const count = layout?.count ?? 0;
  const pageIndex = Math.min(index, Math.max(0, count - 1));
  const ratio = layout && count ? layout.aspectRatio(pageIndex) : 0;
  const validRatio = Number.isFinite(ratio) && ratio > 0;
  const width = validRatio
    ? Math.floor(isDocx ? Math.min(size.width, 960) : Math.min(size.width, size.height * ratio, 1440))
    : 0;

  useEffect(() => {
    if (!layout || width < 1) return;
    let cancelled = false;
    // A detached canvas prevents a slower render from replacing a newer page.
    const rendered = document.createElement('canvas');
    void (async () => {
      try {
        await layout.render(rendered, pageIndex, width, Math.min(window.devicePixelRatio || 1, 2));
        if (cancelled || !canvasRef.current) return;
        const canvas = canvasRef.current;
        const ctx = canvas.getContext('2d');
        if (!ctx) throw new Error('Canvas unavailable');
        canvas.width = rendered.width;
        canvas.height = rendered.height;
        ctx.drawImage(rendered, 0, 0);
        setFrame({ layout, index: pageIndex, width, failed: false });
      } catch {
        if (!cancelled) setFrame({ layout, index: pageIndex, width, failed: true });
      } finally {
        rendered.width = rendered.height = 0;
      }
    })();
    return () => { cancelled = true; };
  }, [layout, pageIndex, width]);

  const currentFrame = frame?.layout === layout && frame?.index === pageIndex &&
    frame?.width === width ? frame : undefined;
  const failed = Boolean(currentSource && (!count || !validRatio)) || currentFrame?.failed;
  const ready = Boolean(currentFrame && !failed);
  const changePage = (next: number) => {
    setIndex(next);
    scrollRef.current?.scrollTo(0, 0);
  };

  return (
    <div className="flex flex-col flex-1 min-h-0 bg-[var(--canvas)]" data-testid={`${format}-layout-view`}>
      <div className="shrink-0 flex flex-wrap items-center justify-between gap-x-3 gap-y-1 border-b border-[var(--border)] px-3 py-1.5 bg-[var(--surface)]">
        <span className="text-xs text-[var(--text-secondary)]">
          {dirty ? '마지막 저장본 · 저장하지 않은 편집은 표시되지 않습니다.' : '읽기 전용'}
        </span>
        <div role="group" aria-label={`원본 ${unit} 이동`} className="flex shrink-0 items-center gap-1">
          <button type="button" aria-label={`이전 ${unit}`} className="toolbar-icon-btn disabled:opacity-35"
            disabled={pageIndex === 0} onClick={() => changePage(pageIndex - 1)}>
            <ChevronLeft className="w-4 h-4" />
          </button>
          <span className="text-xs tabular-nums text-[var(--text-secondary)]" aria-live="polite">
            {count ? `${pageIndex + 1} / ${count}` : '– / –'}
          </span>
          <button type="button" aria-label={`다음 ${unit}`} className="toolbar-icon-btn disabled:opacity-35"
            disabled={pageIndex + 1 >= count} onClick={() => changePage(pageIndex + 1)}>
            <ChevronRight className="w-4 h-4" />
          </button>
        </div>
      </div>
      <div ref={scrollRef} className={`flex-1 min-h-0 min-w-0 p-4 sm:p-8 ${isDocx ? 'overflow-auto' : ''}`}>
        <div ref={stageRef}
          className={isDocx ? 'min-h-full w-full grid justify-items-center content-start' : 'h-full w-full grid place-items-center'}
          aria-busy={!failed && !ready}>
          <canvas ref={canvasRef} role="img" aria-label={isDocx ? `원본 ${pageIndex + 1}쪽` : `원본 슬라이드 ${pageIndex + 1}`}
            data-testid={`${format}-layout-canvas`} hidden={!ready} className="bg-white shadow-md"
            style={{ width, height: 'auto' }} />
          {failed ? (
            <div className="flex flex-col items-center gap-2 px-3 py-4 text-center text-xs text-[var(--text-secondary)]" role="status">
              <span>원본 양식을 표시할 수 없습니다.</span>
              <button type="button" className="toolbar-btn" onClick={onSwitchToEdit}>편집으로 돌아가기</button>
            </div>
          ) : !ready && (
            <div className="flex items-center gap-2 py-4 text-xs text-[var(--text-secondary)]" role="status">
              <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" /> 원본 양식 불러오는 중…
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
