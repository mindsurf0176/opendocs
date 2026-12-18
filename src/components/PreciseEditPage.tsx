import { t } from '../i18n';
import { useLayoutEffect, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight, Scan, ZoomIn, ZoomOut } from 'lucide-react';
import { point, region } from '../hooks/useEditRegions';
import { useElementSize } from '../hooks/useElementSize';
import type { EditPage, PageHit } from '../platform/preciseEdit';
import type { EditRegion } from '../platform/layoutComparison';

interface Props {
  page: EditPage;
  box?: EditRegion;
  blocked: boolean;
  onPage: (index: number) => void;
  onSelect: (hit: PageHit) => void;
  onDraw: (rect: EditRegion) => void;
}

function contains(box: EditRegion, x: number, y: number) {
  return box.left <= x && box.top <= y && box.right >= x && box.bottom >= y;
}

function outline(box: EditRegion, image: ImageData) {
  return {
    left: (box.left / image.width * 100) + '%', top: (box.top / image.height * 100) + '%',
    width: ((box.right - box.left + 1) / image.width * 100) + '%',
    height: ((box.bottom - box.top + 1) / image.height * 100) + '%',
  };
}

export function PreciseEditPage({ page, box, blocked, onPage, onSelect, onDraw }: Props) {
  const canvas = useRef<HTMLCanvasElement>(null);
  const scroller = useRef<HTMLDivElement>(null);
  const size = useElementSize(scroller);
  const { image, index, count, hits } = page;
  const [zoom, setZoom] = useState(1);
  const [drawing, setDrawing] = useState(false);
  const start = useRef<{ id: number; at: ReturnType<typeof point> } | undefined>(undefined);
  const [draft, setDraft] = useState<EditRegion>();
  const [hover, setHover] = useState<EditRegion>();
  const cancel = () => { start.current = undefined; setDraft(undefined); setHover(undefined); };
  useLayoutEffect(() => {
    cancel();
    setDrawing(false);
    canvas.current?.getContext('2d')?.putImageData(image, 0, 0);
  }, [image]);
  useLayoutEffect(() => { scroller.current?.scrollTo(0, 0); }, [index]);

  const hit = (x: number, y: number) => {
    const items = hits.filter(h => contains(h.box, x, y));
    // Nested or overlapping regions require the user to pick an address.
    return items.length === 1 ? items[0] : undefined;
  };
  const width = Math.max(1, Math.min(size.width - 24, image.width)) * zoom;
  const selected = draft ?? box;
  const btn = 'toolbar-icon-btn max-sm:min-h-10 max-sm:min-w-9 disabled:opacity-40';
  return (
    <section className="min-h-0 min-w-0 flex-1 flex flex-col">
      <div className="flex items-center gap-1 px-2 py-1 text-xs border-b border-[var(--border)]">
        <button className={btn} aria-label={t('이전 쪽', 'Previous page')} disabled={blocked || !index} onClick={() => onPage(index - 1)}><ChevronLeft size={16}/></button>
        <span className="tabular-nums">{index + 1} / {count}</span>
        <button className={btn} aria-label={t('다음 쪽', 'Next page')} disabled={blocked || index + 1 === count} onClick={() => onPage(index + 1)}><ChevronRight size={16}/></button>
        <button className={btn + ' ml-auto'} aria-label={t('축소', 'Zoom out')} disabled={zoom <= 1} onClick={() => setZoom(zoom - .5)}><ZoomOut size={15}/></button>
        <button className="toolbar-btn tabular-nums" aria-label={t('너비 맞춤', 'Fit width')} onClick={() => setZoom(1)}>{zoom * 100}%</button>
        <button className={btn} aria-label={t('확대', 'Zoom in')} disabled={zoom >= 4} onClick={() => setZoom(zoom + .5)}><ZoomIn size={15}/></button>
        <button className={'toolbar-btn gap-1 max-sm:min-h-10 ' + (drawing ? 'active' : '')}
          aria-pressed={drawing} disabled={blocked} onClick={() => { cancel(); setDrawing(!drawing); }}>
          <Scan size={15}/>{drawing ? t('지정 취소', 'Cancel selection') : t('범위 지정', 'Select area')}
        </button>
      </div>
      <div ref={scroller} className="min-h-0 flex-1 overflow-auto bg-[var(--canvas)]">
        <div className="p-3 min-w-full min-h-full w-max flex">
          <div className="relative m-auto shadow-md bg-white shrink-0" style={{ width }}>
            <canvas ref={canvas} width={image.width} height={image.height} data-testid="precise-page"
              className="block w-full select-none" style={{
                cursor: drawing ? 'crosshair' : hover ? 'text' : 'default',
                touchAction: drawing ? 'none' : 'pan-x pan-y',
              }} aria-label={index + 1 + t('쪽 인쇄 화면', ' (print view)')}
              onPointerDown={event => {
                if (blocked || event.button || !event.isPrimary) return;
                event.currentTarget.setPointerCapture(event.pointerId);
                start.current = { id: event.pointerId, at: point(event) };
              }}
              onPointerMove={event => {
                if (blocked) return;
                const at = point(event);
                if (drawing && start.current?.id === event.pointerId) setDraft(region(start.current.at, at));
                else if (!drawing && event.pointerType === 'mouse') setHover(hit(at.x, at.y)?.box);
              }}
              onLostPointerCapture={cancel} onPointerCancel={cancel} onPointerLeave={() => setHover(undefined)}
              onPointerUp={event => {
                if (blocked || start.current?.id !== event.pointerId) return;
                const at = point(event);
                const rect = region(start.current.at, at);
                cancel();
                if (drawing) {
                  if (rect.right - rect.left < 3 || rect.bottom - rect.top < 3) return;
                  onDraw(rect);
                  setDrawing(false);
                } else {
                  const target = hit(at.x, at.y);
                  if (target) onSelect(target);
                }
              }}/>
            {hover && !blocked && !drawing && <div aria-hidden className="pointer-events-none absolute bg-blue-500/10 ring-1 ring-blue-500/60" style={outline(hover, image)}/>}
            {selected && <div aria-hidden data-testid="precise-region" className="pointer-events-none absolute ring-2 ring-[var(--accent)]"
              style={outline(selected, image)}/>}
          </div>
        </div>
      </div>
      {drawing && <p className="p-2 text-center text-xs" role="status">{t('입력할 칸 안쪽을 드래그하세요. 글자와 테두리 사이에 여백을 남겨 주세요.', 'Drag inside the field. Leave space between the text and borders.')}</p>}
    </section>
  );
}
