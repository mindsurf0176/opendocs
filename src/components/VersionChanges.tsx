import { useEffect, useState } from 'react';
import { t } from '../i18n';
import type { RecentDoc } from '../platform/storage';
import { highlightChange } from '../platform/saveComparison';

async function preview(doc: RecentDoc, version: number, signal: AbortSignal) {
  const { recoverDocument } = await import('../platform/recovery');
  signal.throwIfAborted();
  const previous = await recoverDocument(doc, version);
  signal.throwIfAborted();
  const latest = await recoverDocument(doc);
  const { diffDocuments } = await import('../agent/engine');
  signal.throwIfAborted();
  const { changes } = diffDocuments(previous.doc, latest.doc);
  // Crop around the edit, even when both versions share a long prefix.
  return { count: changes.length, changes: changes.slice(0, 80).map(change => ({
    location: change.location, parts: highlightChange(change),
  })) };
}

export function VersionChanges({ doc, version }: { doc: RecentDoc; version: number }) {
  const [result, setResult] = useState<Awaited<ReturnType<typeof preview>> | 'error'>();
  const [limit, setLimit] = useState(10);
  useEffect(() => {
    const controller = new AbortController();
    setResult(undefined);
    setLimit(10);
    void preview(doc, version, controller.signal)
      .then(data => { if (!controller.signal.aborted) setResult(data); }, () => { if (!controller.signal.aborted) setResult('error'); });
    return () => controller.abort();
  }, [doc, version]);
  const labels = [t('선택한 버전', 'Selected version'), t('최신 기록', 'Latest')];
  return <div className="mb-3 rounded-md bg-[var(--surface-muted)] p-3 text-xs [overflow-wrap:anywhere]" aria-live="polite">
    {!result ? t('비교 중…', 'Comparing…') : result === 'error'
      ? t('버전을 확인하지 못했습니다.', 'Could not verify the versions.')
      : <>
        <p>{t('선택한 버전 → 최신 기록 · 내용 변경 ', 'Selected version → Latest · Content changes ')}{result.count}</p>
        {result.changes.slice(0, limit).map(({ location, parts }, i) => <div key={i} className="mt-2 border-t border-[var(--border)] pt-2">
          <b>{location}</b>
          {parts.map(({ prefix, delta, suffix }, index) => <p key={index} className="whitespace-pre-wrap">
            <span className="inline-block min-w-20 text-[var(--text-secondary)]">{labels[index]} </span>
            {prefix}<mark className={index ? 'bg-emerald-100 text-emerald-950' : 'bg-rose-100 text-rose-950 line-through'}>
              {delta || (!prefix && !suffix ? t('빈 값', 'Empty') : '')}
            </mark>{suffix}
          </p>)}
        </div>)}
        {limit < result.changes.length && <button type="button" className="min-h-11 underline" onClick={() => setLimit(limit + 10)}>
          {t('변경 더 보기', 'Show more changes')} ({limit}/{result.changes.length})
        </button>}
        <p className="mt-2 text-[var(--text-secondary)]">{t('처음 80곳까지 변경 부분을 발췌합니다. 일부 서식과 이미지는 비교에서 제외됩니다.', 'Excerpts from the first 80 changes. Some formatting and images are excluded.')}</p>
      </>}
  </div>;
}
