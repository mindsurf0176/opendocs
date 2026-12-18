import { useCallback, useEffect, useRef, useState } from 'react';
import { t } from '../i18n';
import { compareSaveBytes, highlightChange, MAX_SNAPSHOT_BYTES, type ComparisonResult, type FileSnapshot, type ProofTarget, type SaveChange } from '../platform/saveComparison';
import type { SaveVerificationReport } from '../platform/saveVerification';
import type { DocumentFormat, OpenDocument } from '../types/document';

type Comparison = {
  id: string; name: string; pdf: boolean; progress?: string;
  verification?: SaveVerificationReport;
  result: ComparisonResult | { state: 'pending' };
};

const baselines = new Map<string, FileSnapshot | 'limit'>();
export function submissionBaseline(doc: OpenDocument) {
  return baselines.get(doc.id);
}

export function useSaveComparison(docs: OpenDocument[]) {
  // Draft checkpoints can replace the recent record while typing. Keep the
  // actual opened/saved baseline independent of the recent list.
  const owned = useRef(new Set<string>());
  const controller = useRef<AbortController | null>(null);
  const [comparison, setComparison] = useState<Comparison>();
  const rememberSource = useCallback((doc: OpenDocument, bytes: Uint8Array) => {
    owned.current.add(doc.id);
    baselines.set(doc.id, bytes.length > MAX_SNAPSHOT_BYTES ? 'limit' : { name: doc.name, format: doc.format, bytes });
  }, []);
  const dismissComparison = useCallback(() => {
    controller.current?.abort();
    setComparison(undefined);
  }, []);
  useEffect(() => () => {
    controller.current?.abort();
    for (const id of owned.current) baselines.delete(id);
  }, []);
  useEffect(() => {
    const ids = new Set(docs.map(doc => doc.id));
    for (const id of owned.current) if (!ids.has(id)) { baselines.delete(id); owned.current.delete(id); }
    if (comparison && !ids.has(comparison.id)) dismissComparison();
  }, [docs, comparison, dismissComparison]);

  const compareSaved = useCallback((doc: OpenDocument, name: string, format: DocumentFormat, bytes: Uint8Array, advance: boolean, verification?: SaveVerificationReport) => {
    const before = baselines.get(doc.id);
    const after = { name, format, bytes };
    if (advance) { owned.current.add(doc.id); baselines.set(doc.id, bytes.length > MAX_SNAPSHOT_BYTES ? 'limit' : after); }
    controller.current?.abort();
    const job = new AbortController();
    controller.current = job;
    const show = (result: Comparison['result'], progress?: string) => {
      if (!job.signal.aborted) setComparison({ id: doc.id, name, pdf: format === 'pdf', progress, verification, result });
    };
    if (verification?.status === 'failed') return show({ state: 'failed' });
    if (before === 'limit') return show({ state: 'limit' });
    show({ state: 'pending' });
    // Never block or fail the save on secondary analysis.
    window.setTimeout(() => {
      if (!job.signal.aborted) void compareSaveBytes(before, after, job.signal, stage => show({ state: 'pending' }, stage)).then(show, () => show({ state: 'failed' }));
    }, 0);
  }, []);
  return { rememberSource, compareSaved, comparison, dismissComparison };
}

export function summary(result: Comparison['result']) {
  switch (result.state) {
    case 'pending': return t('저장본 비교 중…', 'Comparing saved file…');
    case 'cancelled': return t('검사를 취소했습니다.', 'Check cancelled.');
    case 'identical': return t('저장 전과 파일이 같습니다.', 'File bytes are unchanged.');
    case 'limit': return t('안전 한도를 넘어 비교하지 못했습니다. 파일 64MiB, ZIP 해제 48MiB, 항목 2천 개, 개별 XML 6MiB 등', 'Comparison skipped at a safety limit. File 64 MiB, ZIP expanded 48 MiB, 2,000 entries, individual XML 6 MiB and other limits.');
    case 'missing': return t('비교할 이전 파일이 없습니다.', 'No previous file to compare.');
    case 'unsupported': return t('서로 다른 문서 유형은 비교할 수 없습니다.', 'Cannot compare different document types.');
    case 'failed': return t('파일을 안전하게 읽지 못해 비교하지 못했습니다.', 'Could not safely read the file for comparison.');
    case 'compared': {
      if (result.identical) return t('원본과 바이트가 같습니다.', 'File bytes are unchanged.');
      if (result.hasBaseline === false) return t('이전 파일이 없어 현재 파일만 검사했습니다.', 'Current file only · no previous file.');
      const count = result.count + (result.structure?.count ?? 0);
      const pages = result.pages?.filter(p => p.changes.length).length;
      return t('내용·구조 차이 ' + count + '건', count + ' content/structure changes') +
        (pages ? t(' · 출력 변화 ' + pages + '쪽', ' · ' + pages + ' changed pages') : '');
    }
  }
}

type Jump = (target: ProofTarget) => void;
export function Location({ target, onJump }: { target?: ProofTarget; onJump?: Jump }) {
  if (!target || !onJump) return null;
  return <button type="button" className="min-h-11 px-2 underline shrink-0" onClick={() => onJump(target)}>
    {target.page ? t(target.page + '쪽 이동', 'Go to p. ' + target.page) : t('이동', 'Go to')}
  </button>;
}

function Changes({ changes, onJump }: { changes: SaveChange[]; onJump?: Jump }) {
  return <ol className="divide-y divide-[var(--border)]">
    {changes.map((change, index) => (
      <li key={index} className="px-3 py-2 [overflow-wrap:anywhere]">
        <div className="flex items-center justify-between gap-2"><strong>{change.location}</strong><Location target={change.target} onJump={onJump} /></div>
        {highlightChange(change).map(({ prefix, delta, suffix }, i) =>
          <p key={i} className="whitespace-pre-wrap">
            <span className="inline-block text-xs text-[var(--text-secondary)] min-w-14">{i ? t('저장 후', 'After') : t('저장 전', 'Before')}</span>
            {prefix}<mark className={i ? 'bg-emerald-100 text-emerald-950' : 'bg-rose-100 text-rose-950 line-through'}>
              {delta || (!prefix && !suffix ? ((i ? change.after : change.before) === undefined ? t('없음', 'Absent') : t('빈 값', 'Empty')) : '')}
            </mark>{suffix}
          </p>)}
      </li>
    ))}
  </ol>;
}

function RegionMap({ page, path, ratio = 1 }: { page: number; path: string; ratio?: number }) {
  const [large, setLarge] = useState(false);
  const aspect = Number.isFinite(ratio) && ratio > 0 ? ratio : 1;
  const bands = [0, 0, 0];
  for (const match of path.matchAll(/M(\d+) (\d+)/g)) bands[Math.floor(Number(match[2]) * 3 / 32)]++;
  const names = [t('상단', 'Top'), t('중단', 'Middle'), t('하단', 'Bottom')];
  const area = bands.map((n, i) => n ? names[i] + ' ' + n : '').filter(Boolean).join(' · ');
  return <figure className="py-2">
    <button type="button" aria-expanded={large} onClick={() => setLarge(!large)}
      className="block w-full text-left">
      <svg viewBox="0 0 32 32" preserveAspectRatio="none" aria-hidden="true"
        style={{ width: large ? `min(100%, ${55 * aspect}dvh)` : `min(100%, ${Math.min(140, 160 * aspect)}px)`, aspectRatio: aspect }}
        className="bg-white border border-slate-400">
        <path d={path} fill="#be123c" />
        <path d="M0 11H32 M0 22H32" stroke="#64748b" strokeWidth=".15" strokeDasharray=".5 .5" />
      </svg>
      <span className="inline-block py-2 underline">{page}{t('쪽 변경 영역 ', ' · change map ')}{large ? t('축소', 'Zoom out') : t('확대', 'Zoom in')}</span>
    </button>
    <figcaption className="text-xs">{t('화면이 달라진 칸 수 · ', 'Changed tiles · ')}{area}</figcaption>
  </figure>;
}

export function ProofDetails({ result, onJump }: { result: ComparisonResult; onJump?: Jump }) {
  const [changed, setChanged] = useState(true);
  if (result.state !== 'compared') return null;
  const { structure, issues, pages } = result;
  const selected = pages?.filter(p => !changed || p.changes.length);
  return <>
    {pages && <p className="p-3 text-xs text-[var(--text-secondary)]">
      {t('기기 내 인쇄 엔진으로 쪽별 화면과 글자 위치를 대조합니다. 글리프별 대체 글꼴, 가림·잘림, 타 앱 출력 일치는 보장할 수 없습니다. 구조와 내용은 위치 순으로 비교해 삽입 뒤 차이가 늘어날 수 있습니다.',
        'On-device print rendering and text positions. Per-glyph substitution, occlusion, clipping and output in other apps remain unverified. Positional comparison may show extra differences after insertions.')}
    </p>}
    {!!issues?.length && <details open className="px-3 py-2 border-t border-[var(--border)]">
      <summary className="font-semibold cursor-pointer">{t('확인 필요 · ', 'Review · ')}{issues.length}</summary>
      <ul>{issues.map(({ label, target }, i) => <li className="flex justify-between gap-2 items-center py-1 [overflow-wrap:anywhere]" key={i}>
        <span>{target?.page && !onJump && t(target.page + '쪽 · ', 'p. ' + target.page + ' · ')}{label}</span><Location target={target} onJump={onJump} />
      </li>)}</ul>
    </details>}
    {!!pages?.length && <section className="p-3 border-t border-[var(--border)]">
      <label className="flex items-center gap-2 min-h-11"><input type="checkbox" checked={changed} onChange={e => setChanged(e.target.checked)} />
        {t('변경된 쪽만', 'Changed pages only')} ({selected?.length}/{pages.length})</label>
      {selected?.map(p => <div key={p.page}>
        <div className="flex justify-between items-center gap-2">
          <strong>{t(p.page + '쪽', 'Page ' + p.page)} · {p.size} {p.partial && t(' · 일부 미확인', ' · partial')}</strong>
          <Location target={p.target} onJump={onJump} />
        </div>
        {p.regions && <RegionMap page={p.page} path={p.regions} ratio={p.ratio} />}
        <Changes changes={p.changes} onJump={onJump} />
      </div>)}
    </section>}
    {[result, structure].map((group, i) => group && group.count > 0 && <details key={i} open className="border-t border-[var(--border)]">
      <summary className="px-3 py-2 font-semibold cursor-pointer">{i ? t('문서 구조', 'Structure') : t('내용', 'Content')} · {group.count}
        {group.count > group.changes.length && t(' (처음 80건)', ' (first 80)')}</summary>
      <Changes changes={group.changes} onJump={onJump} />
    </details>)}
  </>;
}

export function SaveComparisonPanel({ comparison, onDismiss, onJump }: { comparison?: Comparison; onDismiss: () => void; onJump?: Jump }) {
  if (!comparison) return null;
  const { result, name, progress, verification } = comparison;
  return (
    <aside aria-label={t('저장본 비교', 'Saved file comparison')} data-testid="save-comparison"
      className="fixed z-50 right-3 bottom-[calc(7.5rem+env(safe-area-inset-bottom))] sm:bottom-20 w-[min(26rem,calc(100vw-1.5rem))] max-h-[45dvh] overflow-y-auto overscroll-contain rounded-xl border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)] shadow-xl text-sm">
      <header className="sticky top-0 bg-[var(--surface)] flex gap-2 items-center px-3 py-2 border-b border-[var(--border)]">
        <div className="min-w-0 flex-1">
          <p className="text-xs truncate text-[var(--text-secondary)]">{name}</p>
          <p role="status" className="font-semibold">{progress ?? summary(result)}</p>
        </div>
        <button type="button" className="min-h-11 min-w-11 font-medium" onClick={onDismiss}>{result.state === 'pending' ? t('취소', 'Cancel') : t('닫기', 'Close')}</button>
      </header>
      {verification && (
        <div data-testid="save-verification-badge" className={`px-3 py-2 text-xs border-b border-[var(--border)] ${
          verification.status === 'verified'
            ? 'bg-emerald-50 text-emerald-900 dark:bg-emerald-950/40 dark:text-emerald-200'
            : verification.status === 'warning'
              ? 'bg-amber-50 text-amber-900 dark:bg-amber-950/40 dark:text-amber-200'
              : 'bg-rose-50 text-rose-900 dark:bg-rose-950/40 dark:text-rose-200'
        }`}>
          <p className="font-medium">{verification.summary}</p>
          {verification.warnings.length > 0 && (
            <ul className="mt-1 list-disc pl-4 space-y-0.5">
              {verification.warnings.slice(0, 4).map((w, i) => <li key={i}>{w}</li>)}
            </ul>
          )}
        </div>
      )}
      {result.state !== 'pending' && <ProofDetails result={result} onJump={onJump} />}
    </aside>
  );
}
