import { t } from '../i18n';
import { useEffect, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight, Columns2, Minimize2, RefreshCw, X, ZoomIn, ZoomOut } from 'lucide-react';
import type { useOutputPin } from '../hooks/useOutputPin';
import { engineName } from '../platform/originalRender';
import type { OfficeLayout } from '../platform/officeLayout';

interface Props {
  control: ReturnType<typeof useOutputPin>;
  onChoose: () => void;
  onEdit?: (page: number) => void;
  onCompare: () => void;
}

// Retain the original vector PDF. This canvas is a view only and can never
// become the input to PDF export or replace the editable document.
export function OutputPane({ control, onChoose, onCompare, onEdit }: Props) {
  const { pin, current, stale, progress, failure } = control;
  const { output, before, live } = pin!;
  const canvas = useRef<HTMLCanvasElement>(null);
  const scroll = useRef<HTMLDivElement>(null);
  const [loaded, setLoaded] = useState<{ pdf: Uint8Array; layout: OfficeLayout }>();
  const layout = loaded?.pdf === output.pdf ? loaded.layout : undefined;
  const [width, setWidth] = useState(0);
  const [page, setPage] = useState(0);
  const [zoom, setZoom] = useState(1);
  const [error, setError] = useState('');
  const [ready, setReady] = useState(false);
  const [painted, setPainted] = useState<Uint8Array>();
  const busy = Boolean(progress);
  const direct = output.origin === 'direct';
  const reference = output.origin === 'reference';
  const title = output.source ? engineName(output.source.format, output.engine) : t('참고 PDF', 'Reference PDF');

  useEffect(() => {
    const node = scroll.current!;
    const canvasNode = canvas.current;
    const observer = new ResizeObserver(() => setWidth(node.clientWidth));
    observer.observe(node);
    return () => {
      observer.disconnect();
      if (canvasNode) {
        canvasNode.width = 0;
        canvasNode.height = 0;
      }
    };
  }, []);
  useEffect(() => {
    const controller = new AbortController();
    const signal = controller.signal;
    setLoaded(undefined);
    setError('');
    setPainted(undefined);
    const job = import('../platform/pdfBrowser').then(mod => mod.loadPdfPrintLayout(output.pdf, signal));
    void job.then(pdf => {
      if (signal.aborted) return;
      setPage(p => Math.min(p, pdf.count - 1));
      setLoaded({ pdf: output.pdf, layout: pdf });
    }, () => { if (!signal.aborted) setError(t('출력 PDF를 열 수 없습니다.', 'Cannot open the output PDF.')); });
    return () => { controller.abort(); void job.then(pdf => pdf.destroy(), () => {}); };
  }, [output.pdf]);
  useEffect(() => {
    setReady(false);
    if (!layout || !width) return;
    const buffer = document.createElement('canvas');
    let done = false;
    const ratio = layout.aspectRatio(page);
    const pixels = Math.max(1, Math.floor(Math.min(3500, 3500 * ratio, Math.sqrt(6000000 * ratio),
      Math.max(1, width - 32) * zoom * (window.devicePixelRatio || 1))));
    void layout.render(buffer, page, pixels, 1).then(() => {
      if (done || !canvas.current) return;
      const target = canvas.current;
      target.width = buffer.width;
      target.height = buffer.height;
      const ctx = target.getContext('2d');
      if (!ctx || !buffer.width || !buffer.height) throw Error();
      ctx.drawImage(buffer, 0, 0);
      setError('');
      setReady(true);
      setPainted(output.pdf);
    }).catch(() => { if (!done) setError(t('이 쪽을 표시할 수 없습니다.', 'Cannot display this page.')); })
      .finally(() => { buffer.width = buffer.height = 0; });
    return () => { done = true; };
  }, [layout, width, page, zoom, output.pdf]);

  const stamped = ready && painted === output.pdf && !error;
  const step = (by: number) => { setPage(p => p + by); scroll.current?.scrollTo(0, 0); };
  const btn = 'toolbar-icon-btn max-sm:min-w-10 max-sm:min-h-10 disabled:opacity-40';
  return (
    <aside aria-label={t('고정한 출력', 'Pinned output')} data-testid="output-pane"
      className="flex flex-col min-h-0 min-w-0 border-l border-[var(--border)] bg-[var(--surface)] text-xs lg:w-[45%] lg:shrink-0 max-lg:absolute max-lg:inset-0 max-lg:z-30">
      <header className="flex items-center gap-1 px-2 py-1 border-b border-[var(--border)]">
        <strong className="truncate mr-auto">{title} {reference ? '' : t('출력', 'Output')}</strong>
        {direct && <label className="inline-flex items-center gap-1 min-h-8 whitespace-nowrap">
          <input type="checkbox" checked={live} onChange={control.toggleLive} />{t('자동 갱신', 'Auto-refresh')}</label>}
        {current && before?.source && before !== current && <button className={btn} aria-label={t('출력 전후 비교', 'Compare output before and after')} onClick={onCompare}><Columns2 size={16}/></button>}
        <button className={btn} aria-label={t('출력 창 접기', 'Collapse output')} onClick={control.toggle}><Minimize2 size={15}/></button>
        <button className={btn} aria-label={t('출력 고정 해제', 'Unpin output')} onClick={control.close}><X size={16}/></button>
      </header>
      <div className="flex items-center flex-wrap gap-1.5 px-3 py-1.5 leading-relaxed border-b border-[var(--border)]">
        <span role="status" className="mr-auto">{progress || (reference ? t('직접 선택한 참고 자료 · 문서 일치 미확인', 'Selected reference · document match unverified')
          : stale ? t('이전 출력 · 현재 편집이 반영되지 않았습니다.', 'Previous output · edits not included')
          : output.origin === 'bundle' ? t('현재 문서와 묶음의 해시 일치', 'Document and package hashes match') : t('현재 문서를 출력한 PDF', 'PDF of the current document'))}</span>
        {direct && stale && <button className="toolbar-btn gap-1" disabled={busy} onClick={control.refresh}>
          <RefreshCw size={13}/>{t('다시 출력', 'Refresh output')}</button>}
        {current && onEdit && <button className="toolbar-btn" disabled={busy || !stamped}
          onClick={() => onEdit(page)}>{t('출력 위 편집', 'Edit on output')}</button>}
        <button className="toolbar-btn" disabled={busy} onClick={onChoose}>{stale || reference ? t('출력 선택', 'Select output') : t('인쇄 / PDF', 'Print / PDF')}</button>
        {direct && live && <p className="w-full text-[var(--text-secondary)]">{t('편집을 멈추면 이 Mac의', 'When editing pauses,')} {title}{t('에서 사본을 엽니다.', ' opens a copy on this Mac.')}</p>}
      </div>
      {(failure || error) && <p role="alert" className="p-2 text-rose-600 dark:text-rose-400">{failure || error}</p>}
      <div ref={scroll} className="min-h-0 flex-1 overflow-auto p-4 bg-[var(--canvas)]">
        <canvas ref={canvas} aria-label={title + ' ' + (page + 1) + t('쪽', ' (page)')} className="mx-auto max-w-none shadow-sm"
          style={{ width: zoom * 100 + '%', visibility: stamped ? 'visible' : 'hidden' }} />
      </div>
      <footer className="flex items-center justify-center border-t border-[var(--border)] gap-1 py-1">
        <button className={btn} aria-label={t('출력 이전 쪽', 'Previous output page')} disabled={!layout || page < 1} onClick={() => step(-1)}><ChevronLeft size={16}/></button>
        <span className="tabular-nums">{layout ? (page + 1) + ' / ' + layout.count : '…'}</span>
        <button className={btn} aria-label={t('출력 다음 쪽', 'Next output page')} disabled={!layout || page + 1 >= layout.count} onClick={() => step(1)}><ChevronRight size={16}/></button>
        <button className={btn + ' ml-2'} aria-label={t('출력 축소', 'Zoom out')} disabled={zoom <= 1} onClick={() => setZoom(z => z - .5)}><ZoomOut size={15}/></button>
        <button className="toolbar-btn" aria-label={t('출력 너비 맞춤', 'Fit width')} onClick={() => setZoom(1)}>{Math.round(zoom * 100)}%</button>
        <button className={btn} aria-label={t('출력 확대', 'Zoom in')} disabled={zoom >= 4} onClick={() => setZoom(z => z + .5)}><ZoomIn size={15}/></button>
      </footer>
    </aside>
  );
}
