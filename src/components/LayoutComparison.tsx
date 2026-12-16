import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight, Loader2, X, ZoomIn, ZoomOut } from 'lucide-react';
import type { OpenDocument } from '../types/document';
import type { ApplicationOutput } from '../platform/originalRender';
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
const resultLabel: Record<Result, string> = {
  same: '차이 없음', pixels: '화면 차이', paper: '용지 크기', added: '추가', removed: '누락',
};
function resultOf(page: ComparedPage): Result {
  if (!page.beforeSize) return 'added';
  if (!page.afterSize) return 'removed';
  return page.sizeChanged ? 'paper' : page.changedPixels ? 'pixels' : 'same';
}

type View = 'before' | 'difference' | 'after';
function paper(size: ComparedPage['beforeSize']) {
  return size ? `${size.widthPt} × ${size.heightPt} pt` : '해당 쪽 없음';
}

export function LayoutComparison({ doc, output, beforeOutput, onClose }: Props) {
  const [page, setPage] = useState<ComparedPage>();
  const [counts, setCounts] = useState<[number, number]>([0, 0]);
  const [view, setView] = useState<View>('difference');
  const [zoom, setZoom] = useState(false);
  const [busy, setBusy] = useState('문서를 비교하고 있습니다.');
  const [error, setError] = useState('');
  const [message, setMessage] = useState('');
  const canvas = useRef<HTMLCanvasElement>(null);
  const [areaIndex, setAreaIndex] = useState(0);
  const [results, setResults] = useState(new Map<number, Result>());
  const [scanning, setScanning] = useState(false);
  const cancel = useRef(false);
  const load = useRef<(index: number, scan?: Scan) => void>(() => {});
  const modal = useRef<HTMLDialogElement>(null);
  const image = page?.[view] ?? page?.after ?? page?.before;
  const selection = useEditRegions(canvas, page, view === 'difference', image, !!busy || !!error);
  const { reset: resetSelection, reviewed } = selection;
  useEffect(() => {
    const node = modal.current!;
    node.showModal();
    return () => node.close();
  }, []);
  const labels = {
    before: beforeOutput ? '편집 전 출력' : !output ? '마지막 저장본' : output.origin === 'direct' ? '원본 앱 출력' : output.origin === 'bundle' ? '묶음 PDF' : '참고 PDF',
    after: beforeOutput ? '편집 후 출력' : output ? 'OpenDocs' : '편집본',
    difference: '차이 표시',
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
    setResults(new Map());
    resetSelection();
    setScanning(false);
    setCounts([0, 0]);
    setError('');
    setMessage('');
    setBusy('문서를 비교하고 있습니다.');
    function fail(err: unknown) {
      if (signal.aborted) return;
      setError(err instanceof Error ? err.message : '이 문서의 양식을 비교할 수 없습니다.');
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
          setBusy(`${index + 1} / ${pair.count}쪽 비교 중…`);
          const next = await pair.read(index, scan === 'all');
          signal.throwIfAborted();
          checked.set(index, resultOf(next));
          if (cancel.current) break;
          if (scan === 'one' || (scan === 'next' && checked.get(index) !== 'same')) {
            setAreaIndex(0);
            setPage(next);
            setView(next.difference ? 'difference' : next.before ? 'before' : 'after');
            return;
          }
          // Yield between pages so even cached renderers can be stopped.
          await new Promise(resolve => setTimeout(resolve, 0));
        }
        if (signal.aborted) return;
        if (cancel.current && checked.size !== pair.count) setMessage('검사를 멈췄습니다. 이어서 검사할 수 있습니다.');
        else if (scan === 'next' && !cancel.current) setMessage('이후 쪽에서 차이를 찾지 못했습니다.');
      } catch (err) {
        if (signal.aborted) return;
        checked.delete(index);
        if (!checked.size) throw err;
        setMessage(`${index + 1}쪽 검사 실패. ${err instanceof Error ? err.message : '다시 시도하세요.'}`);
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
      // Some native canvas calls cannot be interrupted. Free their handles after they settle.
      void task?.finally(() => pair?.destroy());
    };
  }, [doc, output, beforeOutput, resetSelection]);

  // Switching between versions keeps the user's scroll position.
  useLayoutEffect(() => {
    const scroller = canvas.current?.parentElement;
    if (!page || !scroller) return;
    const area = page.areas[areaIndex];
    if (!zoom || !area) { scroller.scrollTo(0, 0); return; }
    const x = Math.min((area.left + area.right) / 2, area.left + scroller.clientWidth * 0.4);
    const y = Math.min((area.top + area.bottom) / 2, area.top + scroller.clientHeight * 0.4);
    scroller.scrollTo(12 + x - scroller.clientWidth / 2, 12 + y - scroller.clientHeight / 2);
  }, [page, zoom, areaIndex]);

  const number = (page?.index ?? 0) + 1;
  const count = Math.max(...counts);
  const nextDisabled = !!busy || number >= count;
  const changed = [...results].filter(([, r]) => r !== 'same').sort(([a], [b]) => a - b);
  const areas = page?.areas.length ?? 0;
  const marked = page && reviewed.get(page.index);
  const outside = changed.filter(([i, kind]) => kind !== 'pixels' || reviewed.get(i)?.outside !== 0);
  const complete = !busy && count > 0 && results.size === count;
  return (
    <dialog ref={modal} aria-modal="true" aria-label="양식 비교" data-testid="layout-comparison"
      onCancel={e => e.preventDefault()}
      className="m-auto w-[min(64rem,96vw)] max-w-none rounded-xl bg-[var(--surface)] text-[var(--text-primary)] backdrop:bg-black/45"
      onClick={onClose}>
      <div onClick={e => e.stopPropagation()}
        className="flex flex-col w-full max-w-5xl h-[90dvh] overflow-hidden bg-[var(--surface)] rounded-xl shadow-2xl text-xs">
        <header className="flex gap-2 items-center border-b border-[var(--border)] px-3 py-2">
          <h2 className="text-sm font-semibold shrink-0">양식 비교</h2>
          <span className="truncate text-[var(--text-secondary)]">{doc.name}</span>
          <div className="ml-auto shrink-0">
            {scanning ? <button className="toolbar-btn max-sm:min-h-10" onClick={() => { cancel.current = true; }}>검사 중지</button>
              : count > 1 && !complete && <button className="toolbar-btn max-sm:min-h-10 text-[var(--accent)]" disabled={!!busy}
                onClick={() => load.current(0, 'all')}>전체 쪽 검사</button>}
          </div>
          <button type="button" className="toolbar-icon-btn shrink-0 max-sm:min-h-10" autoFocus aria-label="비교 닫기" onClick={onClose}><X size={18} /></button>
        </header>
        {error ? <div role="alert" className="m-auto max-w-sm p-5 leading-relaxed">{error}</div> : <>
          <div className="flex items-center justify-between gap-1 p-2 sm:px-4">
            <div role="group" aria-label="비교 화면" className="flex gap-1">
              {(['before', 'difference', 'after'] as const).map(key => (
                <button type="button" key={key} disabled={!page?.[key] || !!busy}
                  aria-pressed={view === key} onClick={() => setView(key)}
                  className={`toolbar-btn !text-xs max-sm:min-h-10 disabled:opacity-50 ${view === key ? 'active' : ''}`}>{labels[key]}</button>
              ))}
            </div>
            <button type="button" aria-label={zoom ? '쪽 맞춤' : '비교 확대'} disabled={!page} onClick={() => setZoom(v => !v)} className="toolbar-icon-btn shrink-0">
              {zoom ? <ZoomOut size={16} /> : <ZoomIn size={16} />}
            </button>
          </div>
          {count > 1 && <div className="flex flex-wrap gap-2 justify-between items-center border-t border-[var(--border)] px-3 py-1.5 bg-[var(--surface-muted)]">
            <span data-testid="compare-progress" className="tabular-nums">
              {complete ? `전체 ${count}쪽 검사 완료` : `${results.size} / ${count}쪽 확인`}
              {complete && (changed.length ? ` · 차이 ${changed.length}쪽` : ' · 표시 차이 없음')}
            </span>
            {changed.length > 0 && <select className="max-w-full p-1 max-sm:min-h-9 rounded border border-[var(--border)] bg-[var(--surface)]"
              aria-label="차이가 있는 쪽" value={page && changed.some(([index]) => page.index === index) ? page.index : ''}
              disabled={!!busy} onChange={event => load.current(Number(event.target.value))}>
              <option value="" disabled>차이가 있는 쪽</option>
              {changed.map(([index, result]) => <option key={index} value={index}>{index + 1}쪽 · {result === 'pixels' && reviewed.get(index)?.outside === 0 ? '수정 범위 안' : resultLabel[result]}</option>)}
            </select>}
          </div>}
          {selection.canDraw && <div role="group" aria-label="수정 범위 검사"
            className="flex items-center flex-wrap gap-1 px-2 py-1 border-t border-[var(--border)]">
            <button className={`toolbar-btn !text-xs max-sm:min-h-9 ${selection.active ? 'active' : ''}`}
              aria-pressed={selection.active} onClick={selection.toggle}>
              {selection.active ? '지정 취소' : '수정 범위 지정'}
            </button>
            {selection.active && page && areas > 0 && <button className="toolbar-btn !text-xs max-sm:min-h-9"
              onClick={() => selection.add(page.areas[areaIndex])}>현재 차이 영역 선택</button>}
            {marked && <button className="toolbar-btn !text-xs max-sm:min-h-9" onClick={selection.undo}>마지막 범위 취소</button>}
            {selection.active && <span>수정한 부분만 드래그하세요.</span>}
          </div>}
          <div data-testid="compare-scroll" className="flex min-h-0 flex-1 overflow-auto bg-[var(--canvas)] p-3">
            <canvas ref={canvas} aria-label={`${labels[view]} ${number}쪽`} {...selection.handlers}
              style={selection.active ? { touchAction: 'none', cursor: 'crosshair' } : undefined}
              className={`m-auto shrink-0 shadow-md bg-white ${zoom ? 'max-w-none' : 'max-w-full max-h-full object-contain'} ${page ? '' : 'hidden'}`} />
          </div>
          {areas > 1 && !busy && <div className="flex justify-center items-center gap-2 pt-1" role="group" aria-label="쪽 안의 차이">
            <button aria-label="이전 차이 영역" className="toolbar-icon-btn max-sm:min-h-10 max-sm:min-w-10"
              onClick={() => { setZoom(true); setAreaIndex((areaIndex + areas - 1) % areas); }}><ChevronLeft size={16} /></button>
            <button className="toolbar-btn tabular-nums max-sm:min-h-10" onClick={() => setZoom(true)}>
              차이 영역 {areaIndex + 1} / {areas}
            </button>
            <button aria-label="다음 차이 영역" className="toolbar-icon-btn max-sm:min-h-10 max-sm:min-w-10"
              onClick={() => { setZoom(true); setAreaIndex((areaIndex + 1) % areas); }}><ChevronRight size={16} /></button>
          </div>}
          <div className="px-3 pt-1.5 text-center leading-relaxed" role="status">
            {counts[0] !== counts[1] && <p className="font-semibold">쪽 수가 다릅니다. {labels.before} {counts[0]}쪽 · {labels.after} {counts[1]}쪽</p>}
            {busy ? <p><Loader2 className="inline animate-spin mr-1" size={14} />{busy}</p> : page && <>
              {page.sizeChanged && <p>{labels.before} {paper(page.beforeSize)} · {labels.after} {paper(page.afterSize)}</p>}
              {page.difference && (page.changedPixels
                ? <p>{number}쪽에서 {page.changedPixels.toLocaleString('ko-KR')}개 픽셀이 다릅니다.{view === 'difference' && (marked ? ' 범위 안은 파란색, 밖은 빨간색입니다.' : ' 차이를 빨간색으로 표시합니다.')}</p>
                : <p>이 쪽의 비교 이미지에서 픽셀 차이가 없습니다.</p>)}
              {marked && <p className="font-medium">{number}쪽 수정 범위 밖 차이 {marked.outside.toLocaleString('ko-KR')}픽셀</p>}
              {reviewed.size > 0 && count > 1 && <p>{complete
                ? `전체 문서에서 수정 범위 밖 차이 또는 용지 변경 ${outside.length}쪽`
                : '아직 모든 쪽을 확인하지 않았습니다.'}</p>}
              {message && <p>{message}</p>}
            </>}
            <p className="text-[var(--text-secondary)]">{output?.origin === 'reference' || beforeOutput?.origin === 'reference' ? '직접 선택한 참고 PDF입니다. ' : ''}
              {beforeOutput ? '두 PDF의 인쇄 화면을 같은 배율로 비교합니다. 입력한 글자도 포함합니다.' :
                output ? '글꼴이나 그리는 방식에 따라 차이가 날 수 있습니다.' : '이 기기에서 편집한 글자를 포함해 비교합니다.'}
              {doc.format === 'xlsx' && ' 보이는 시트 전체가 대상입니다.'}</p>
          </div>
          <footer className="flex justify-center items-center gap-2 p-2 max-sm:[&_button]:min-h-10 max-sm:[&_button]:min-w-10">
            <button aria-label="이전 쪽" className="toolbar-icon-btn disabled:opacity-40" disabled={!!busy || number <= 1}
              onClick={() => load.current(number - 2)}><ChevronLeft size={17} /></button>
            <span className="tabular-nums">{count ? `${number} / ${count}` : '…'}</span>
            <button aria-label="다음 쪽" className="toolbar-icon-btn disabled:opacity-40" disabled={nextDisabled}
              onClick={() => load.current(number)}><ChevronRight size={17} /></button>
            {count > 1 && <button className="toolbar-btn disabled:opacity-40" disabled={nextDisabled}
              onClick={() => load.current(number, 'next')}>다음 차이 찾기</button>}
          </footer>
        </>}
      </div>
    </dialog>
  );
}
