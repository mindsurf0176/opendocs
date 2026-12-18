import { useMemo, useRef, useState } from 'react';
import { ListChecks, X } from 'lucide-react';
import type { FormCandidate } from '../platform/formCandidates';
import {
  clearSmartFormProfile,
  groupDisplayLabel,
  isPersistentFormGroup,
  loadSmartFormProfile,
  saveSmartFormProfile,
} from '../platform/smartFormProfile';
import { t } from '../i18n';

export function SmartFormGenericModal({
  fields,
  onApply,
  onJump,
  disabled,
}: {
  fields: FormCandidate[];
  onApply: (updates: Array<{ field: FormCandidate; value: string }>) => Promise<void> | void;
  onJump?: (field: FormCandidate) => void;
  disabled?: boolean;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [groupDraft, setGroupDraft] = useState<Record<string, string>>({});
  const [individualDraft, setIndividualDraft] = useState<Record<string, string>>({});
  const [overwrite, setOverwrite] = useState(false);
  const [saveProfile, setSaveProfile] = useState(true);
  const [tab, setTab] = useState<'batch' | 'list'>('batch');
  const [message, setMessage] = useState('');
  const [busy, setBusy] = useState(false);

  const fillable = useMemo(() => fields.filter((f) => !f.signature), [fields]);
  const emptyCount = useMemo(() => fillable.filter((f) => !f.value.trim()).length, [fillable]);
  const grouped = useMemo(() => {
    const map = new Map<string, FormCandidate[]>();
    for (const f of fillable) {
      if (!f.group) continue;
      const arr = map.get(f.group);
      if (arr) arr.push(f);
      else map.set(f.group, [f]);
    }
    return [...map.entries()];
  }, [fillable]);

  if (!fillable.length) return null;

  const openModal = () => {
    setMessage('');
    const stored = loadSmartFormProfile();
    const g: Record<string, string> = {};
    for (const [group, items] of grouped) {
      const existing = items.find((i) => i.value.trim())?.value.trim();
      g[group] = stored[group as keyof typeof stored] ?? existing ?? '';
    }
    setGroupDraft(g);
    const ind: Record<string, string> = {};
    for (const f of fillable) ind[f.sourceId] = f.value;
    setIndividualDraft(ind);
    setTab(grouped.length ? 'batch' : 'list');
    dialog.current?.showModal();
  };

  const applyBatch = async (e: React.FormEvent) => {
    e.preventDefault();
    const updates: Array<{ field: FormCandidate; value: string }> = [];
    for (const f of fillable) {
      if (!f.group) continue;
      const next = (groupDraft[f.group] ?? '').trim();
      if (!next) continue;
      if (!overwrite && f.value.trim()) continue;
      updates.push({ field: f, value: next });
    }
    if (saveProfile) saveSmartFormProfile(groupDraft);
    if (!updates.length) {
      setMessage(t('채울 수 있는 빈칸이 없습니다. 이미 채운 칸을 바꾸려면 아래 옵션을 켜세요.', 'No matching empty fields to update.'));
      return;
    }
    setBusy(true);
    try {
      await onApply(updates);
      dialog.current?.close();
    } finally {
      setBusy(false);
    }
  };

  const applyIndividual = async (e: React.FormEvent) => {
    e.preventDefault();
    const updates = fillable
      .map((f) => ({ field: f, value: (individualDraft[f.sourceId] ?? '').trim() }))
      .filter((u) => u.value !== u.field.value.trim() && (u.value.length > 0 || overwrite));
    if (!updates.length) {
      dialog.current?.close();
      return;
    }
    setBusy(true);
    try {
      await onApply(updates);
      dialog.current?.close();
    } finally {
      setBusy(false);
    }
  };

  return (
    <>
      <button
        type="button"
        disabled={disabled}
        onClick={openModal}
        data-testid="generic-smart-form-btn"
        className="toolbar-btn shrink-0 gap-1"
        title={t('양식 빈칸 자동 채우기', 'Smart fill form fields')}
      >
        <ListChecks className="w-3.5 h-3.5" />
        <span>{t('스마트 양식', 'Smart form')}</span>
        <span className="tabular-nums text-[var(--text-secondary)]">{emptyCount}/{fillable.length}</span>
      </button>

      <dialog
        ref={dialog}
        aria-labelledby="generic-smart-title"
        className="m-auto w-[min(32rem,94vw)] max-h-[85dvh] overflow-y-auto rounded-xl border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)] p-4 shadow-xl backdrop:bg-black/35"
      >
        <div className="flex items-center gap-2">
          <h2 id="generic-smart-title" className="font-semibold text-base flex-1">{t('스마트 양식 채우기', 'Smart form fill')}</h2>
          <button type="button" className="toolbar-icon-btn" aria-label={t('닫기', 'Close')} onClick={() => dialog.current?.close()}>
            <X size={18} />
          </button>
        </div>

        {grouped.length > 0 && (
          <div className="flex items-center gap-1 mt-2 border-b border-[var(--border)] pb-2 text-xs">
            <button
              type="button"
              onClick={() => setTab('batch')}
              className={`px-2.5 py-1.5 rounded-md font-medium ${tab === 'batch' ? 'bg-[var(--accent)] text-white' : 'bg-[var(--surface-muted)]'}`}
            >
              {t('한 번에 채우기', 'Batch fill')} ({grouped.length})
            </button>
            <button
              type="button"
              onClick={() => setTab('list')}
              className={`px-2.5 py-1.5 rounded-md font-medium ${tab === 'list' ? 'bg-[var(--accent)] text-white' : 'bg-[var(--surface-muted)]'}`}
            >
              {t('모든 항목', 'All fields')} ({fillable.length})
            </button>
          </div>
        )}

        {tab === 'batch' && grouped.length > 0 ? (
          <form className="mt-3 space-y-2.5 text-sm" onSubmit={applyBatch}>
            {grouped.map(([group, items]) => (
              <label key={group} className="block space-y-1">
                <div className="flex justify-between text-xs">
                  <span className="font-medium">{groupDisplayLabel(group)}</span>
                  <span className="text-[var(--text-secondary)] tabular-nums">
                    {items.filter((i) => !i.value.trim()).length}/{items.length} {t('빈칸', 'blank')}
                  </span>
                </div>
                <input
                  type="text"
                  className="w-full min-h-10 border border-[var(--border)] rounded-md px-2.5 py-1.5 text-sm bg-[var(--paper)]"
                  value={groupDraft[group] ?? ''}
                  placeholder={items[0]?.label}
                  onChange={(e) => setGroupDraft((prev) => ({ ...prev, [group]: e.target.value }))}
                />
              </label>
            ))}
            <label className="flex items-center gap-2 text-xs min-h-9">
              <input type="checkbox" checked={overwrite} onChange={(e) => setOverwrite(e.target.checked)} />
              {t('이미 채워진 칸도 덮어쓰기', 'Overwrite filled fields')}
            </label>
            {grouped.some(([g]) => isPersistentFormGroup(g)) && (
              <div className="flex items-center justify-between gap-2 text-xs text-[var(--text-secondary)]">
                <label className="flex items-center gap-2 min-h-9">
                  <input type="checkbox" checked={saveProfile} onChange={(e) => setSaveProfile(e.target.checked)} />
                  {t('다음 문서에도 기억', 'Remember on this device')}
                </label>
                <button type="button" className="underline" onClick={() => { clearSmartFormProfile(); setMessage(t('저장된 프로필을 비웠습니다.', 'Profile cleared.')); }}>
                  {t('기록 지우기', 'Clear saved')}
                </button>
              </div>
            )}
            {message && <p role="status" className="text-xs text-amber-700 dark:text-amber-300">{message}</p>}
            <div className="flex justify-end gap-2 pt-2 border-t border-[var(--border)]">
              <button type="button" className="toolbar-btn" onClick={() => dialog.current?.close()}>{t('닫기', 'Close')}</button>
              <button type="submit" disabled={busy || !Object.values(groupDraft).some((v) => v.trim())} className="toolbar-btn font-semibold text-[var(--accent)]">
                {t('모두 채우기', 'Fill all')}
              </button>
            </div>
          </form>
        ) : (
          <form className="mt-3 space-y-2 text-sm" onSubmit={applyIndividual}>
            {fillable.slice(0, 60).map((f) => (
              <div key={f.sourceId} className="space-y-1 border-b border-[var(--border)] pb-2">
                <div className="flex items-center justify-between gap-2 text-xs">
                  <span className="font-medium truncate">{f.label}</span>
                  {onJump && (
                    <button type="button" className="underline text-[var(--accent)] shrink-0" onClick={() => { dialog.current?.close(); onJump(f); }}>
                      {f.cell ?? (f.page ? `${f.page}${t('쪽', 'p')}` : t('이동', 'Go'))}
                    </button>
                  )}
                </div>
                <input
                  type="text"
                  className="w-full min-h-9 border border-[var(--border)] rounded px-2 py-1 text-sm bg-[var(--paper)]"
                  value={individualDraft[f.sourceId] ?? ''}
                  onChange={(e) => setIndividualDraft((prev) => ({ ...prev, [f.sourceId]: e.target.value }))}
                />
              </div>
            ))}
            <div className="flex justify-end gap-2 pt-2">
              <button type="button" className="toolbar-btn" onClick={() => dialog.current?.close()}>{t('닫기', 'Close')}</button>
              <button type="submit" disabled={busy} className="toolbar-btn font-semibold text-[var(--accent)]">{t('적용', 'Apply')}</button>
            </div>
          </form>
        )}
      </dialog>
    </>
  );
}
