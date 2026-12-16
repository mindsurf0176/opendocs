import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { ArrowLeft, Check, Download, Loader2, Redo2, ScanText, Undo2, X } from 'lucide-react';
import type { OpenDocument } from '../types/document';
import { saveBytesToDisk } from '../platform/fileSystem';
import { engineName, renderOriginalPdf, type ApplicationOutput } from '../platform/originalRender';
import {
  patchField, readEditPage, sheetField, startEdit, verifyEdit,
  type CheckedEdit, type EditPage, type EditSnapshot, type PageHit, type PrintField,
} from '../platform/preciseEdit';
import type { EditRegion } from '../platform/layoutComparison';
import { LOCAL_CHECK_LIMITATION } from '../platform/preciseLocalCheck';
import { PreciseEditPage } from './PreciseEditPage';
import { OriginalAppOutput } from './OriginalAppOutput';

interface Props {
  doc: OpenDocument;
  output?: ApplicationOutput;
  initialPage: number;
  onClose: () => void;
  onOpen: (snapshot: EditSnapshot) => void;
}

interface Revision extends EditSnapshot {
  checked?: CheckedEdit;
}

function describe(error: unknown) {
  return error instanceof Error ? error.message : typeof error === 'string' ? error : '원본 배치를 확인할 수 없습니다.';
}

function revisions(list: Revision[], index: number, next: Revision) {
  const updated = [...list.slice(0, index + 1), next];
  let size = 0;
  for (let i = updated.length - 1; i >= 0; i--) {
    size += updated[i].source.bytes.length + (updated[i].output?.pdf.length ?? 0);
    if (i < updated.length - 1 && (size > 64 * 1024 * 1024 || updated.length - i > 12))
      return updated.slice(i + 1);
  }
  return updated;
}

const btn = 'toolbar-icon-btn shrink-0 max-sm:min-h-10 max-sm:min-w-9 disabled:opacity-35';
const input = 'w-full min-w-0 p-2 rounded-md border border-[var(--border)] bg-[var(--surface)] text-sm max-sm:text-base';

export function PreciseEditor({ doc, output, initialPage, onClose, onOpen }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [date] = useState(Date.now);
  const [history, setHistory] = useState<Revision[]>([]);
  const [index, setIndex] = useState(0);
  const current = history[index];
  const [saved, setSaved] = useState<Revision>();
  const [number, setNumber] = useState(initialPage);
  const [page, setPage] = useState<EditPage>();
  // Keep only the most recent selected page for a visual before/after check.
  const [previous, setPrevious] = useState<{ image: ImageData; region: EditRegion }>();
  const [showBefore, setShowBefore] = useState(false);
  const [box, setBox] = useState<EditRegion>();
  const [field, setField] = useState<PrintField>();
  const [text, setText] = useState('');
  const [search, setSearch] = useState('');
  const [sheet, setSheet] = useState('');
  const [pending, setPending] = useState<EditSnapshot>();
  const [busy, setBusy] = useState('원본을 열고 있습니다…');
  const [error, setError] = useState('');
  const [message, setMessage] = useState('');
  const [discard, setDiscard] = useState(false);
  const job = useRef<AbortController | undefined>(undefined);
  const textInput = useRef<HTMLTextAreaElement>(null);
  const panel = useRef<HTMLElement>(null);
  const changed = !!field && text !== field.value;
  const unsaved = changed || (!!current?.checked && saved !== current);
  const sourceName = output?.source ? engineName(output.source.format, output.engine) : 'OpenDocs';
  const name = doc.name.replace(/\.[^./]+$/, '') + '-정밀편집.' + doc.format;

  useLayoutEffect(() => {
    const modal = dialog.current!;
    modal.showModal();
    return () => { job.current?.abort(); modal.close(); };
  }, []);
  useEffect(() => {
    const controller = new AbortController();
    void startEdit(doc, output).then(snapshot => {
      if (!controller.signal.aborted) setHistory([snapshot]);
    }, reason => {
      if (!controller.signal.aborted) { setError(describe(reason)); setBusy(''); }
    });
    return () => controller.abort();
  }, [doc, output]);

  useLayoutEffect(() => {
    if (!current) return;
    const controller = new AbortController();
    setBusy('인쇄 화면을 준비하고 있습니다…');
    setField(undefined);
    setBox(undefined);
    setSearch('');
    setText('');
    setPending(undefined);
    setMessage('');
    setError('');
    void readEditPage(current, number, date, controller.signal).then(next => {
      if (controller.signal.aborted) return;
      setPage(next);
      setSheet(next.sheet ?? (current.doc.payload.kind === 'spreadsheet' ?
        current.doc.payload.data.sheets[0]?.name ?? '' : ''));
      setBusy('');
    }, reason => {
      if (controller.signal.aborted) return;
      setPage(undefined);
      setError(describe(reason));
      setBusy('');
    });
    return () => controller.abort();
  }, [current, number, date]);

  useLayoutEffect(() => {
    panel.current?.scrollTo(0, 0);
  }, [current, number, field, pending, error, discard, busy !== '']);

  const close = () => {
    if (unsaved) { setDiscard(true); return; }
    onClose();
  };
  const run = async (label: string, task: (signal: AbortSignal) => Promise<void>) => {
    if (job.current || busy) return;
    const controller = new AbortController();
    job.current = controller;
    setBusy(label);
    setError('');
    setMessage('');
    try {
      await task(controller.signal);
    } catch (err) {
      if (!controller.signal.aborted && !(err instanceof DOMException && err.name === 'AbortError'))
        setError(describe(err));
    } finally {
      if (!controller.signal.aborted) setBusy('');
      job.current = undefined;
    }
  };

  const check = async (next: EditSnapshot, signal: AbortSignal) => {
    if (!page || !box || !current) return;
    const checked = await verifyEdit(current, next, page, box, date, signal,
      label => { if (!signal.aborted) setBusy(label); }, text);
    signal.throwIfAborted();
    const entries = revisions(history, index, { ...next, checked });
    setPrevious({ image: page.image, region: box });
    setHistory(entries);
    setIndex(entries.length - 1);
  };
  const apply = () => run('수정한 원본 파일을 확인하고 있습니다…', async signal => {
    if (!field || !current || !box || !changed) return;
    const next = await patchField(current, field, text, signal);
    signal.throwIfAborted();
    if (current.output?.origin === 'bundle') {
      // An offline device cannot claim the external app would agree. Only
      // a PDF linked to the exact candidate can complete this step.
      setPending({ ...next, doc: { ...next.doc, name: name.replace('-정밀편집.', '-검사용.'),
        nativeHandle: doc.nativeHandle, nativePath: doc.nativePath } });
      return;
    }
    if (current.output) {
      setBusy(sourceName + '에서 편집본 출력 중…');
      const pdf = await renderOriginalPdf(next.source, signal, current.output.engine);
      await check({ ...next, output: pdf }, signal);
    } else await check(next, signal);
  });

  const save = () => run('검사한 파일을 저장하고 있습니다…', async signal => {
    if (!current?.checked || changed || pending) return;
    const result = await saveBytesToDisk(name, current.source.bytes, {
      forceSaveAs: true, protectedPath: doc.nativePath, protectedHandle: doc.nativeHandle,
    });
    signal.throwIfAborted();
    setSaved(current);
    setMessage(result.savedName + ' 저장 완료');
  });

  const choose = (next?: PrintField) => {
    setField(next);
    setText(next?.value ?? '');
    setSearch('');
    setMessage('');
    setError('');
    if (!next) return;
    const target = page?.hits.find(hit => hit.field === next);
    if (target && !box) setBox(target.box);
    requestAnimationFrame(() => { textInput.current?.focus(); textInput.current?.select(); });
  };
  const selectHit = (hit: PageHit) => {
    if (changed) return;
    setBox(hit.box);
    choose(hit.field);
    if (hit.hint) setSearch(hit.hint.trim());
  };
  const items = page?.fields ?? [];
  const query = search.trim().toLowerCase();
  let options = query
    ? items.filter(item => (item.label + ' ' + item.value).toLowerCase().includes(query)).slice(0, 150)
    : items.slice(0, 150);
  if (current?.doc.payload.kind === 'spreadsheet' && query) {
    const cell = sheetField(current.doc, sheet, query);
    if (cell) {
      const mapped = items.find(f => f.label === cell.label);
      options = [mapped ?? cell, ...options.filter(f => f.label !== cell.label)];
    }
  }
  const blocked = !!busy || !!pending || discard || showBefore;
  const cannotSave = blocked || !current?.checked || changed || !page;
  const checked = current?.checked;
  const go = (position: number) => {
    const entry = history[position];
    if (!entry || blocked || changed) return;
    setPrevious(undefined);
    setNumber(entry.checked?.page ?? history[index]?.checked?.page ?? 0);
    setIndex(position);
  };
  return (
    <dialog ref={dialog} aria-label="정밀 편집" data-testid="precise-editor" onCancel={event => { event.preventDefault(); close(); }}
      className="m-auto w-[min(1220px,97vw)] h-[min(940px,95dvh)] max-w-none max-h-none rounded-xl max-sm:rounded-none max-sm:w-full max-sm:h-[100dvh] bg-[var(--surface)] text-[var(--text-primary)] backdrop:bg-black/45"
      onKeyDown={event => {
        if (!(event.ctrlKey || event.metaKey)) return;
        const key = event.key.toLowerCase();
        if (key === 's') { event.preventDefault(); if (!cannotSave) void save(); }
        if (key === 'z' && !changed && event.target !== textInput.current) {
          event.preventDefault();
          go(index + (event.shiftKey ? 1 : -1));
        }
      }}>
      <div className="flex flex-col h-full text-xs safe-top safe-bottom safe-x">
        <header className="flex gap-1 sm:gap-2 items-center px-2 py-2 border-b border-[var(--border)] shrink-0">
          <ScanText size={18} className="text-[var(--accent)] max-sm:hidden"/>
          <h2 className="shrink-0 font-semibold text-sm">정밀 편집</h2>
          <span className="hidden sm:inline text-[var(--text-secondary)] truncate">{doc.name}</span>
          <button className={btn + ' ml-auto'} disabled={blocked || changed || index === 0}
            aria-label="수정 취소" title="수정 취소" onClick={() => go(index - 1)}><Undo2 size={16}/></button>
          <button className={btn} disabled={blocked || changed || index + 1 >= history.length}
            aria-label="다시 실행" title="다시 실행" onClick={() => go(index + 1)}><Redo2 size={16}/></button>
          <button className="toolbar-btn gap-1 max-sm:min-h-10 disabled:opacity-40" disabled={cannotSave}
            onClick={() => void save()}><Download size={15}/>사본 저장</button>
          <button className={btn} aria-label="정밀 편집 닫기" onClick={close}><X size={18}/></button>
        </header>
        <div className="min-h-0 flex-1 flex flex-col md:flex-row">
          {page ? <PreciseEditPage page={previous && showBefore ? { ...page, image: previous.image, hits: [] } : page}
            box={showBefore ? previous?.region : box} blocked={blocked}
            onPage={i => {
              if (changed) return setError('현재 입력을 적용하거나 취소한 뒤 이동하세요.');
              setPrevious(undefined);
              setNumber(i);
            }}
            onSelect={selectHit} onDraw={rect => { setBox(rect); setError(''); }}/>
            : <div className="flex-1 min-h-0 grid place-items-center bg-[var(--canvas)]">
                {busy ? <Loader2 className="animate-spin" size={22}/> : '이 문서의 인쇄 화면을 표시할 수 없습니다.'}
              </div>}
          <aside ref={panel} className="min-h-0 md:w-[294px] max-md:max-h-[47%] overflow-y-auto border-t md:border-t-0 md:border-l border-[var(--border)] px-3 sm:px-4 py-3 space-y-3 leading-relaxed">
            <div className="flex gap-1 items-center">
              <b>{sourceName} {output ? '출력' : '인쇄 화면'} 기준</b>
              {page?.sheet && <span className="ml-auto truncate">{page.sheet}</span>}
            </div>
            {discard ? <div className="space-y-2">
              <p>저장하지 않은 변경을 버리고 닫을까요?</p>
              <button className="toolbar-btn" onClick={() => setDiscard(false)}>계속 편집</button>
              <button className="toolbar-btn text-red-600" onClick={onClose}>변경 버리기</button>
            </div> : <>
              {busy && <p role="status" className="flex gap-2 items-center"><Loader2 className="animate-spin shrink-0" size={14}/>{busy}</p>}
              {!busy && error && <p role="alert" className="text-rose-700 dark:text-rose-300 break-words">{error}</p>}
              {!busy && message && <p role="status">{message}</p>}
              {!busy && page && checked && !field && <div role="status" className="space-y-1" data-testid="precise-checked">
                <p className="font-medium text-emerald-700 dark:text-emerald-300 flex gap-1 items-center">
                  <Check size={15}/>전체 {checked.pages}쪽 검사 · 범위 밖 차이 0픽셀
                </p>
                <p>직전 수정으로 {checked.page + 1}쪽 범위 안에서 {checked.changed.toLocaleString('ko-KR')}픽셀이 바뀌었습니다.</p>
                <p>변경 영역 {checked.detail.dpi} dpi 정밀 검사 · {checked.detail.changed.toLocaleString('ko-KR')}픽셀 변화</p>
                {previous && <button className="toolbar-btn w-full justify-center" aria-pressed={showBefore}
                  onClick={() => setShowBefore(!showBefore)}>
                  {showBefore ? '수정 후로 돌아가기' : '수정 전 보기'}
                </button>}
                <button className="toolbar-btn w-full justify-center disabled:opacity-40" disabled={cannotSave}
                  onClick={() => onOpen(current)}>편집본을 새 탭에서 열기</button>
              </div>}
              {!busy && checked && checked.detail.warnings.length > 0 && <div role="note" aria-label="정밀 검사 주의사항" className="space-y-1 text-amber-800 dark:text-amber-200" data-testid="precise-warnings">
                <p className="font-medium">출력 확인이 필요한 위험</p>
                {checked.detail.warnings.map(warning => <p key={warning}>{warning}</p>)}
              </div>}
              {showBefore ? <p>지금은 수정 전 화면입니다. 수정 후로 돌아가면 편집과 저장을 계속할 수 있습니다.</p> : pending ? <>
                <p>검사용 사본을 {sourceName}에서 출력한 후 새 출력 묶음을 여세요. 문서와 출력이 확인되면 모든 쪽을 검사합니다.</p>
                <OriginalAppOutput forVerification doc={pending.doc} disabled={!!busy} onOutput={pdf => {
                  if (pdf) void run('새 출력 확인 중…', signal => check({ ...pending, output: pdf }, signal));
                }}/>
                <button className="toolbar-btn" disabled={!!busy} onClick={() => { setPending(undefined); setError(''); }}>입력으로 돌아가기</button>
              </> : field ? <>
                <div className="flex gap-2 items-center">
                  <label className="font-semibold truncate" htmlFor="precision-input">{field.label}</label>
                  <button className="toolbar-btn ml-auto" disabled={blocked} onClick={() => { choose(); setBox(undefined); }}>
                    <ArrowLeft size={13}/>선택 취소
                  </button>
                </div>
                <textarea id="precision-input" aria-label="수정할 내용" className={input}
                  ref={textInput} value={text} disabled={blocked} rows={Math.min(5, Math.max(2, text.split('\n').length))}
                  onChange={e => { setText(e.target.value); setError(''); }}
                  onKeyDown={e => {
                    if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) {
                      e.preventDefault();
                      if (box && changed) void apply();
                    }
                  }}/>
                <p>{!box ? '범위 지정을 누르고 수정할 곳을 드래그하세요.' :
                  '파란 테두리 안만 바꿀 수 있습니다. 필요한 경우 범위를 다시 지정하세요.'}</p>
                <button data-testid="precise-apply" className="w-full flex justify-center items-center gap-1 px-3 min-h-10 rounded-md bg-[var(--accent)] text-white font-medium disabled:opacity-45"
                  disabled={blocked || !changed || !box} onClick={() => void apply()}>
                  {output?.origin === 'bundle' ? '검사용 사본 준비' : output ? sourceName + '에서 검사 후 적용' : '검사 후 적용'}
                </button>
                {output?.origin === 'direct' && <p>검사할 때 이 Mac의 {sourceName}에서 임시 사본을 엽니다.</p>}
              </> : page && <>
                <p>{output ? '출력 화면에서 글자나 범위를 고른 뒤 원본 주소를 선택하세요.' :
                  '화면의 글자를 누르세요. 빈칸은 범위를 지정하고 원본 주소를 선택하세요.'}</p>
                {current.doc.payload.kind === 'spreadsheet' && !page.sheet && <select aria-label="원본 시트"
                  className={input} value={sheet} onChange={event => setSheet(event.target.value)}>
                  {current.doc.payload.data.sheets.map(s => <option key={s.id}>{s.name}</option>)}
                </select>}
                <input type="search" aria-label="원본 주소 검색" className={input} disabled={blocked}
                  placeholder={current.doc.payload.kind === 'spreadsheet' ? '셀 주소 입력 (예: B4)' : '원본 문구 또는 주소 찾기'}
                  value={search} onChange={event => setSearch(event.target.value)}/>
                <div className="divide-y divide-[var(--border)] max-md:max-h-32 overflow-y-auto">
                  {options.map(item => <button key={item.label} className="block py-2 px-1 w-full text-left hover:bg-[var(--surface-muted)]" disabled={blocked}
                    onClick={() => choose(item)}>
                    <span className="block text-[var(--text-secondary)]">{item.label}</span>
                    <span className="block truncate text-sm">{item.value || '빈칸'}</span>
                  </button>)}
                  {options.length >= 150 && <p>검색어를 입력해 다른 주소를 찾으세요.</p>}
                  {!options.length && <p>수정할 주소가 없습니다. 검색어 또는 선택한 쪽을 확인하세요.</p>}
                </div>
              </>}
              <p className="text-[var(--text-secondary)]">{LOCAL_CHECK_LIMITATION}</p>
              <p className="text-[var(--text-secondary)]">원본 형식으로 사본을 저장합니다. 전체 쪽은 최대 144 dpi, 변경 영역과 주변 3pt는 300 dpi 타일로 비교합니다. 정밀 검사 캔버스와 타일의 메모리 상한은 80 MB이며 렌더러 내부 메모리는 별도입니다. 한도를 넘으면 적용을 차단합니다.</p>
            </>}
          </aside>
        </div>
      </div>
    </dialog>
  );
}
