import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight, RefreshCw, X } from 'lucide-react';
import type { OpenDocument } from '../types/document';
import type { ProofTarget } from '../platform/saveComparison';
import type { SubmissionCategory, SubmissionIssue, SubmissionReport } from '../platform/submissionCheck';
import { t } from '../i18n';
import { ProofDetails, submissionBaseline, summary } from './SaveComparison';

type FilterTab = 'all' | SubmissionCategory;

export function SubmissionCheck({
  doc,
  onClose,
  onJump,
  onCompareLayout,
}: {
  doc: OpenDocument;
  onClose: () => void;
  onJump: (target: ProofTarget) => void;
  onCompareLayout?: () => void;
}) {
  const [report, setReport] = useState<SubmissionReport>();
  const [stage, setStage] = useState('');
  const [runSeq, setRunSeq] = useState(0);
  const [filter, setFilter] = useState<FilterTab>('all');
  const [checkedIds, setCheckedIds] = useState<Set<string>>(() => new Set());
  const [activeIdx, setActiveIdx] = useState(0);
  const latestDocRef = useRef(doc);
  latestDocRef.current = doc;

  // Reset checklist state when switching documents, NOT while editing the same doc
  useEffect(() => {
    setCheckedIds(new Set());
    setActiveIdx(0);
    setFilter('all');
    setRunSeq((s) => s + 1);
  }, [doc.id]);

  useEffect(() => {
    if (runSeq === 0) return;
    const job = new AbortController();
    const { signal } = job;
    const targetDoc = latestDocRef.current;
    setReport(undefined);
    const baseline = submissionBaseline(targetDoc);
    const update = (text: string) => {
      if (!signal.aborted) setStage(text);
    };
    import('../platform/submissionCheck')
      .then(({ checkSubmission }) => checkSubmission(targetDoc, baseline, signal, update))
      .then((value) => {
        if (!signal.aborted) setReport(value);
      })
      .catch(() => {
        if (!signal.aborted) setReport({ fields: [], checklist: [], comparison: { state: 'failed' } });
      });
    return () => job.abort();
  }, [runSeq]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose]);

  const allItems = useMemo(() => report?.checklist ?? [], [report]);
  const counts = useMemo(() => {
    const c = { all: allItems.length, blank: 0, signature: 0, overflow: 0, formatting: 0 };
    for (const item of allItems) {
      if (item.category === 'blank') c.blank++;
      else if (item.category === 'signature') c.signature++;
      else if (item.category === 'overflow') c.overflow++;
      else c.formatting++;
    }
    return c;
  }, [allItems]);

  const filteredItems = useMemo(() => {
    if (filter === 'all') return allItems;
    if (filter === 'overflow') return allItems.filter((i) => i.category === 'overflow' || i.category === 'formatting' || i.category === 'save');
    return allItems.filter((i) => i.category === filter);
  }, [allItems, filter]);

  const doneCount = useMemo(
    () => allItems.filter((item) => checkedIds.has(item.id)).length,
    [allItems, checkedIds],
  );

  const toggleChecked = (id: string) => {
    setCheckedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const focusItem = useCallback(
    (index: number) => {
      if (!filteredItems.length) return;
      const wrapped = ((index % filteredItems.length) + filteredItems.length) % filteredItems.length;
      setActiveIdx(wrapped);
      const item = filteredItems[wrapped];
      if (item?.target) onJump(item.target);
    },
    [filteredItems, onJump],
  );

  const handleAction = (item: SubmissionIssue) => {
    if (item.action === 'compare' && onCompareLayout) {
      onCompareLayout();
      return;
    }
    if (item.action === 'smart-fill') {
      const trigger = document.querySelector<HTMLButtonElement>('[data-testid="form-review"], [data-testid="generic-smart-form-btn"]');
      trigger?.click();
    }
  };

  return (
    <aside
      role="dialog"
      aria-modal="false"
      aria-labelledby="submission-title"
      data-testid="submission-check-panel"
      className="fixed z-40 right-0 top-12 bottom-0 w-full max-w-[26rem] border-l border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)] text-sm shadow-xl flex flex-col max-sm:top-auto max-sm:inset-x-0 max-sm:max-w-none max-sm:max-h-[52dvh] max-sm:rounded-t-xl max-sm:border-t max-sm:border-l-0"
    >
      <header className="shrink-0 bg-[var(--surface)] border-b border-[var(--border)] px-3 py-2 flex items-center gap-2">
        <div className="min-w-0 flex-1">
          <h2 className="text-sm font-semibold" id="submission-title">{t('제출 도우미', 'Submission helper')}</h2>
          <p className="truncate text-xs text-[var(--text-secondary)]">{doc.name}</p>
        </div>
        <button
          type="button"
          onClick={() => setRunSeq((s) => s + 1)}
          className="toolbar-btn text-xs gap-1 min-h-9"
          title={t('편집 내용을 반영해 다시 검사', 'Re-check with latest edits')}
          data-testid="submission-recheck"
        >
          <RefreshCw className={`w-3.5 h-3.5 ${!report ? 'animate-spin' : ''}`} />
          <span>{t('다시 검사', 'Re-check')}</span>
        </button>
        <button
          type="button"
          className="toolbar-icon-btn min-h-9 min-w-9"
          aria-label={report ? t('닫기', 'Close') : t('취소', 'Cancel')}
          onClick={onClose}
        >
          <X className="w-4 h-4" />
        </button>
      </header>

      <div className="shrink-0 px-3 py-2 border-b border-[var(--border)] bg-[var(--surface-muted)]/40 space-y-1.5">
        <div className="flex items-center justify-between gap-2 text-xs">
          <span role="status" className="font-semibold">
            {report ? summary(report.comparison) : stage || t('검사 준비 중…', 'Preparing…')}
          </span>
          {report && (
            <span className="tabular-nums text-[var(--text-secondary)]">
              {t(`확인 완료 ${doneCount}/${allItems.length}`, `Reviewed ${doneCount}/${allItems.length}`)}
            </span>
          )}
        </div>
        <p className="text-[11px] text-[var(--text-secondary)] leading-snug">
          {t(
            '편집 화면을 가리지 않고 유지됩니다. 항목을 눌러 바로 이동하고 수정한 뒤 다시 검사하세요.',
            'Stays open while you edit. Jump to items, fix them, and click Re-check.',
          )}
        </p>
        {report && (
          <div className="flex flex-wrap items-center gap-1 pt-0.5">
            {([
              ['all', t('전체', 'All'), counts.all],
              ['blank', t('빈칸', 'Blanks'), counts.blank],
              ['signature', t('서명', 'Signatures'), counts.signature],
              ['overflow', t('잘림·서식', 'Layout'), counts.overflow + counts.formatting],
            ] as Array<[FilterTab, string, number]>).map(([key, label, count]) => (
              <button
                key={key}
                type="button"
                onClick={() => { setFilter(key); setActiveIdx(0); }}
                className={`px-2 py-1 rounded text-xs font-medium ${
                  filter === key ? 'bg-[var(--accent)] text-white' : 'bg-[var(--surface)] border border-[var(--border)]'
                }`}
              >
                {label} <span className="tabular-nums opacity-80">{count}</span>
              </button>
            ))}
            {filteredItems.length > 0 && (
              <div className="ml-auto flex items-center gap-1">
                <button
                  type="button"
                  onClick={() => focusItem(activeIdx - 1)}
                  className="toolbar-icon-btn min-h-8 min-w-8"
                  aria-label={t('이전 확인 항목', 'Previous finding')}
                  title={t('이전 항목으로 이동', 'Previous finding')}
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={() => focusItem(activeIdx + 1)}
                  className="toolbar-icon-btn min-h-8 min-w-8"
                  aria-label={t('다음 확인 항목', 'Next finding')}
                  title={t('다음 항목으로 이동', 'Next finding')}
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>
            )}
          </div>
        )}
      </div>

      <div className="flex-1 min-h-0 overflow-y-auto overscroll-contain">
        {report && (
          <>
            <section className="p-3 space-y-1">
              <h3 className="text-xs font-semibold text-[var(--text-secondary)] mb-1">{t('입력·서명 확인', 'Fields & signatures')}</h3>
              {filteredItems.length === 0 ? (
                <p className="text-xs text-[var(--text-secondary)] py-3">
                  {t('선택한 분류에 확인 항목이 없습니다.', 'No items in this category.')}
                </p>
              ) : (
                <ul className="divide-y divide-[var(--border)]">
                  {filteredItems.map((item, idx) => {
                    const checked = checkedIds.has(item.id);
                    const isCurrent = idx === activeIdx;
                    return (
                      <li
                        key={item.id}
                        className={`flex items-start gap-2 py-2 px-1 rounded ${
                          isCurrent ? 'bg-[var(--accent-soft)]/50' : ''
                        }`}
                      >
                        <input
                          type="checkbox"
                          className="mt-1 size-4 shrink-0"
                          checked={checked}
                          aria-label={t(`${item.label} 확인 완료 표시`, `Mark ${item.label} reviewed`)}
                          onChange={() => toggleChecked(item.id)}
                        />
                        <div className={`flex-1 min-w-0 [overflow-wrap:anywhere] text-xs ${checked ? 'line-through opacity-60' : ''}`}>
                          <p className="font-medium leading-snug">{item.label}</p>
                          <div className="flex flex-wrap items-center gap-2 mt-1">
                            {item.target && (
                              <button
                                type="button"
                                className="underline text-[var(--accent)]"
                                onClick={() => focusItem(idx)}
                              >
                                {item.target.page
                                  ? t(`${item.target.page}쪽 이동`, `Go to p. ${item.target.page}`)
                                  : item.target.sheet && item.target.cell
                                    ? `${item.target.cell} (${t(`${item.target.sheet}시트`, `S${item.target.sheet}`)})`
                                    : item.target.slide
                                      ? t(`슬라이드 ${item.target.slide}`, `Slide ${item.target.slide}`)
                                      : t('위치 이동', 'Go to')}
                              </button>
                            )}
                            {item.action === 'compare' && onCompareLayout && (
                              <button type="button" className="underline text-[var(--text-secondary)]" onClick={() => handleAction(item)}>
                                {t('양식 비교 열기', 'Open compare')}
                              </button>
                            )}
                            {item.action === 'smart-fill' && (
                              <button type="button" className="underline text-[var(--text-secondary)]" onClick={() => handleAction(item)}>
                                {t('스마트 양식', 'Smart form')}
                              </button>
                            )}
                          </div>
                        </div>
                      </li>
                    );
                  })}
                </ul>
              )}
            </section>
            <ProofDetails result={report.comparison} onJump={onJump} />
          </>
        )}
      </div>
    </aside>
  );
}
