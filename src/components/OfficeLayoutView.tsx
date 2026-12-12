import { useEffect, useRef, useState } from 'react';
import type { Editor } from '@tiptap/react';
import { LiveLayoutLayer, bodyLayoutRuns } from './HangulLayoutView';
import type { PrintTextRun } from '../platform/officeLayout';
import { ChevronLeft, ChevronRight } from 'lucide-react';
import { loadOfficeLayout, type OfficeLayout, type OfficeLayoutFormat } from '../platform/officeLayout';
import { useElementSize } from '../hooks/useElementSize';
import { LayoutViewBanner, LayoutViewError, LayoutViewLoading } from './LayoutViewShell';

interface OfficeLayoutViewProps {
  format: OfficeLayoutFormat;
  bytes: Uint8Array;
  dirty: boolean;
  onSwitchToEdit: () => void;
  editor?: Editor | null;
  ignoredTexts?: readonly string[];
}

export function OfficeLayoutView({ format, bytes, dirty, onSwitchToEdit, editor, ignoredTexts }: OfficeLayoutViewProps) {
  const isDocx = format === 'docx';
  const unit = isDocx ? '쪽' : '슬라이드';
  const scrollRef = useRef<HTMLDivElement>(null);
  const stageRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const size = useElementSize(stageRef);
  const [source, setSource] = useState<{ bytes: Uint8Array; layout: OfficeLayout | null }>();
  const [runs, setRuns] = useState<readonly PrintTextRun[]>([]);
  const [precedingText, setPrecedingText] = useState('');
  const [index, setIndex] = useState(0);
  const [frame, setFrame] = useState<{
    layout: OfficeLayout;
    index: number;
    width: number;
    failed: boolean;
  }>();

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
  const activeSource = currentSource ?? source;
  const layout = activeSource?.layout;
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
        // Resolve the preceding body text even when opening a later page directly. This
        // disambiguates repeated paragraphs and table labels across page boundaries.
        let preceding = '';
        if (isDocx && editor) {
          for (let i = 0; i < pageIndex; i++) {
            if (cancelled) return;
            await layout.render(rendered, i, width, 1);
            preceding += bodyLayoutRuns(await layout.textRuns?.(i) ?? [], ignoredTexts).map((run) => run.text).join('');
          }
        }
        await layout.render(rendered, pageIndex, width, Math.min(window.devicePixelRatio || 1, 2));
        if (cancelled || !canvasRef.current) return;
        const canvas = canvasRef.current;
        const ctx = canvas.getContext('2d');
        if (!ctx) throw new Error('Canvas unavailable');
        canvas.width = rendered.width;
        canvas.height = rendered.height;
        ctx.drawImage(rendered, 0, 0);
        const painted = await layout.textRuns?.(pageIndex) ?? [];
        if (cancelled) return;
        const factor = width / layout.pageSize(pageIndex).widthPt;
        setRuns(painted.map((run) => ({ ...run, x: run.x * factor, y: run.y * factor,
          width: run.width * factor, height: run.height * factor })));
        setPrecedingText(preceding);
        setFrame({ layout, index: pageIndex, width, failed: false });
      } catch {
        if (!cancelled) setFrame({ layout, index: pageIndex, width, failed: true });
      } finally {
        rendered.width = rendered.height = 0;
      }
    })();
    return () => { cancelled = true; };
  }, [layout, pageIndex, width, isDocx, editor, ignoredTexts]);

  const currentFrame = frame?.layout === layout && frame?.index === pageIndex &&
    frame?.width === width ? frame : undefined;
  const hasAnyFrame = Boolean(frame && frame.index === pageIndex && !frame.failed);
  const failed = Boolean(currentSource && (!count || !validRatio)) || currentFrame?.failed;
  const ready = Boolean(currentFrame && !failed);
  const showCanvas = ready || (hasAnyFrame && !failed);
  const changePage = (next: number) => {
    setIndex(next);
    scrollRef.current?.scrollTo(0, 0);
  };

  const navigation = (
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
  );

  return (
    <div className="flex flex-col flex-1 min-h-0 min-w-0 bg-[var(--canvas)]" data-testid={`${format}-layout-view`}>
      {isDocx && editor ? (
        <div className="editor-subbar flex items-center justify-between gap-2 px-3 py-1.5 border-b border-[var(--border)] text-xs">
          <span>{dirty ? '편집 양식 · 직접 편집' : '원본 양식 · 직접 편집'}</span>
          {navigation}
        </div>
      ) : <LayoutViewBanner dirty={dirty} right={navigation} />}
      <div ref={scrollRef} className={`flex-1 min-h-0 min-w-0 p-4 sm:p-8 ${isDocx ? 'overflow-auto' : ''}`}>
        <div ref={stageRef}
          className={isDocx ? 'min-h-full w-full grid justify-items-center content-start' : 'h-full w-full grid place-items-center'}
          aria-busy={!failed && !ready}>
          <div style={{ position: 'relative', width: width || undefined }}>
          <canvas ref={canvasRef} role="img" aria-label={isDocx ? `원본 ${pageIndex + 1}쪽` : `원본 슬라이드 ${pageIndex + 1}`}
            data-testid={`${format}-layout-canvas`} hidden={!showCanvas} className="bg-white shadow-md"
            style={{ width, height: 'auto' }} />
          {isDocx && editor && <LiveLayoutLayer editor={editor} runs={runs} width={width} precedingText={precedingText} ignoredTexts={ignoredTexts} />}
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
