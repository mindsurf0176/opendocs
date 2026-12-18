import { useMemo, useRef, useState } from 'react';
import { ListChecks, Sparkles, X } from 'lucide-react';
import type { Editor } from '@tiptap/react';
import { closeHistory } from '@tiptap/pm/history';
import type { NativeRich } from '../formats/nativeRich';
import { candidateFields, type FormCandidate } from '../platform/formCandidates';
import {
  clearSmartFormProfile,
  groupDisplayLabel,
  isPersistentFormGroup,
  loadSmartFormProfile,
  saveSmartFormProfile,
} from '../platform/smartFormProfile';
import { layoutParagraphs } from '../components/HangulLayoutView';
import { jumpTo } from '../platform/documentJump';
import { t } from '../i18n';

export interface FillOptions {
  allowOverwrite?: boolean;
}

function applyFieldEdits(
  editor: Editor,
  targets: Array<{ para: { pos: number; text: string }; cell: FormCandidate; value: string }>,
): boolean {
  if (!editor.isEditable || !targets.length) return false;
  // A single undo must remove the whole batch fill without reverting prior edits.
  const tr = closeHistory(editor.state.tr);
  for (const { para, cell, value } of targets.sort((a, b) => b.para.pos - a.para.pos)) {
    if (cell.kind === 'placeholder' && cell.replaceStart !== undefined && cell.replaceEnd !== undefined) {
      const from = para.pos + 1 + Math.min(para.text.length, cell.replaceStart);
      const to = cell.value.trim()
        ? para.pos + 1 + para.text.length
        : para.pos + 1 + Math.min(para.text.length, cell.replaceEnd);
      tr.insertText(value, from, Math.max(from, to));
    } else if (cell.kind === 'inline-label' && cell.replaceStart !== undefined) {
      const tail = para.pos + 1 + Math.min(para.text.length, cell.replaceStart);
      const prefix = para.text.slice(0, cell.replaceStart);
      const textToInsert = prefix && !/\s$/.test(prefix) ? ' ' + value : value;
      tr.insertText(textToInsert, tail, para.pos + 1 + para.text.length);
    } else {
      tr.insertText(value, para.pos + 1, para.pos + 1 + para.text.length);
    }
  }
  editor.view.dispatch(tr);
  if (!editor.state.doc.eq(tr.doc)) return false;
  editor.view.dispatch(closeHistory(editor.state.tr));
  return true;
}

export function fillBlanks(
  editor: Editor,
  native: NativeRich,
  selected: string[],
  value: string,
  options?: FillOptions,
) {
  if (!editor.isEditable || !selected.length || !value.trim() || /[\r\n]/.test(value)) return false;
  const cells = new Map(candidateFields(native).map((c) => [c.sourceId, c]));
  const paras = new Map(layoutParagraphs(editor).map((p) => [p.sourceId, p]));
  const targets: Array<{ para: { pos: number; text: string }; cell: FormCandidate; value: string }> = [];
  for (const id of new Set(selected)) {
    const cell = cells.get(id);
    const para = paras.get(id);
    if (!para || !cell || cell.signature) return false;
    if (!options?.allowOverwrite && (cell.value.trim() || (cell.kind === 'table-cell' && para.text.trim()))) {
      return false;
    }
    if (selected.length > 1) {
      const first = cells.get(selected[0]);
      const sameGroup = (cell.group && cell.group === first?.group)
        || (cell.canonicalGroup && cell.canonicalGroup === first?.canonicalGroup);
      if (!sameGroup) return false;
    }
    targets.push({ para, cell, value: value.trim() });
  }
  return applyFieldEdits(editor, targets);
}

export function fillGroupedFields(
  editor: Editor,
  native: NativeRich,
  groupValues: Record<string, string>,
  options?: FillOptions,
): number {
  if (!editor.isEditable) return 0;
  const fields = candidateFields(native);
  const paras = new Map(layoutParagraphs(editor).map((p) => [p.sourceId, p]));
  const targets: Array<{ para: { pos: number; text: string }; cell: FormCandidate; value: string }> = [];
  for (const cell of fields) {
    const grp = cell.canonicalGroup ?? cell.group;
    if (cell.signature || !grp) continue;
    const raw = groupValues[grp];
    const clean = raw?.trim();
    if (!clean || /[\r\n]/.test(clean)) continue;
    if (!options?.allowOverwrite && cell.value.trim()) continue;
    const para = paras.get(cell.sourceId);
    if (!para) continue;
    targets.push({ para, cell, value: clean });
  }
  if (!targets.length) return 0;
  return applyFieldEdits(editor, targets) ? targets.length : 0;
}

export function SmartFields({ editor, native, select, compact = false }: {
  editor: Editor; native: NativeRich; select: (id: string) => void; compact?: boolean;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [missing, onlyMissing] = useState(true);
  const [overwriteFilled, setOverwriteFilled] = useState(false);
  const [ids, choose] = useState<string[]>([]);
  const [value, setValue] = useState('');
  const [groupDraft, setGroupDraft] = useState<Record<string, string>>({});
  const [saveProfile, setSaveProfile] = useState(true);
  const [issue, showIssue] = useState(false);
  const [batchMessage, setBatchMessage] = useState('');
  const [limit, setLimit] = useState(40);

  const fields = useMemo(() => candidateFields(native), [native]);
  const empty = useMemo(() => fields.filter((f) => !f.value.trim()), [fields]);
  const grouped = useMemo(() => {
    const map = new Map<string, FormCandidate[]>();
    for (const f of fields) {
      const grp = f.canonicalGroup ?? f.group;
      if (f.signature || !grp) continue;
      const list = map.get(grp);
      if (list) list.push(f);
      else map.set(grp, [f]);
    }
    return [...map.entries()];
  }, [fields]);

  const selected = fields.find((f) => f.sourceId === ids[0]);
  if (!fields.length) return null;
  const list = missing ? empty : fields;

  function reset() {
    choose([]);
    setValue('');
    showIssue(false);
    setBatchMessage('');
  }

  function openModal() {
    reset();
    onlyMissing(!!empty.length);
    setLimit(40);
    const stored = loadSmartFormProfile();
    const nextDraft: Record<string, string> = {};
    for (const [group, items] of grouped) {
      const existing = items.find((i) => i.value.trim())?.value.trim();
      nextDraft[group] = stored[group as keyof typeof stored] ?? existing ?? '';
    }
    setGroupDraft(nextDraft);
    dialog.current?.showModal();
  }

  function jump(field: FormCandidate) {
    dialog.current?.close();
    select(field.sourceId);
    jumpTo({ page: field.page, sourceId: field.sourceId });
  }

  return <>
    <button type="button" className="toolbar-btn shrink-0 gap-1" data-testid="form-review" onClick={openModal}
      title={t('양식 빈칸·반복 항목 자동 채우기', 'Smart fill blank and repeating fields')}>
      {compact ? <Sparkles size={15} /> : <ListChecks size={16} />}
      <span>{t('스마트 양식', 'Smart form')}</span>
      <span className="tabular-nums text-[var(--text-secondary)]">{empty.length}/{fields.length}</span>
    </button>
    <dialog ref={dialog} aria-labelledby="smart-title" onClose={reset}
      className="m-auto w-[min(32rem,94vw)] max-h-[85dvh] overflow-y-auto rounded-xl border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)] p-4 shadow-xl backdrop:bg-black/35">
      <div className="flex items-center gap-2">
        <h2 id="smart-title" className="font-semibold text-base flex-1">{t('스마트 양식 채우기', 'Smart form fill')}</h2>
        <button type="button" className="toolbar-icon-btn" aria-label={t('닫기', 'Close')} onClick={() => dialog.current?.close()}><X size={18} /></button>
      </div>

      {grouped.length > 0 && (
        <form className="mt-3 space-y-2.5 text-sm pb-3 border-b border-[var(--border)]" onSubmit={(e) => {
          e.preventDefault();
          const count = fillGroupedFields(editor, native, groupDraft, { allowOverwrite: overwriteFilled });
          if (saveProfile) saveSmartFormProfile(groupDraft);
          if (!count) {
            setBatchMessage(t('채울 수 있는 빈칸이 없거나 입력값이 비어 있습니다. 이미 채운 칸을 바꾸려면 아래 옵션을 켜세요.', 'No matching fields updated. Enable overwrite to update filled fields.'));
            return;
          }
          setBatchMessage('');
          dialog.current?.close();
        }}>
          <div className="flex items-center justify-between gap-2">
            <h3 className="text-xs font-semibold text-[var(--text-secondary)]">{t('한 번에 채우기', 'Batch fill')} ({grouped.length})</h3>
          </div>
          <p className="text-xs text-[var(--text-secondary)]">
            {t('성명·연락처·주소 등 같은 의미의 칸을 묶었습니다. 입력한 항목이 한 번에 채워집니다(실행 취소 1회로 되돌림).', 'Fields sharing the same meaning are grouped. Entered values fill all matching locations in one undoable step.')}
          </p>
          <div className="space-y-2">
            {grouped.map(([group, items]) => {
              const unfilledCount = items.filter((i) => !i.value.trim()).length;
              return (
                <label key={group} className="block space-y-1">
                  <div className="flex items-center justify-between text-xs">
                    <span className="font-medium">{groupDisplayLabel(group)}</span>
                    <span className="text-[var(--text-secondary)] tabular-nums">
                      {unfilledCount}/{items.length} {t('빈칸', 'blank')}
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
              );
            })}
          </div>
          <label className="flex items-center gap-2 text-xs min-h-9">
            <input type="checkbox" checked={overwriteFilled} onChange={(e) => setOverwriteFilled(e.target.checked)} />
            {t('이미 채워진 칸도 덮어쓰기', 'Overwrite already filled fields')}
          </label>
          {grouped.some(([g]) => isPersistentFormGroup(g)) && (
            <div className="flex items-center justify-between gap-2 text-xs text-[var(--text-secondary)]">
              <label className="flex items-center gap-2 min-h-9">
                <input type="checkbox" checked={saveProfile} onChange={(e) => setSaveProfile(e.target.checked)} />
                {t('다음 문서에도 이 기기에서 기억(주민·계좌 제외)', 'Remember on this device (excludes ID/bank)')}
              </label>
              <button type="button" className="underline" onClick={() => {
                clearSmartFormProfile();
                setBatchMessage(t('저장된 프로필을 비웠습니다.', 'Saved profile cleared.'));
              }}>{t('기록 지우기', 'Clear saved')}</button>
            </div>
          )}
          {batchMessage && <p role="status" className="text-xs text-amber-700 dark:text-amber-300">{batchMessage}</p>}
          <div className="flex justify-end gap-2">
            <button type="submit" data-testid="smart-fill-all" className="toolbar-btn font-semibold text-[var(--accent)]"
              disabled={!Object.values(groupDraft).some((v) => v.trim())}>
              {t('모두 채우기', 'Fill all')}
            </button>
          </div>
        </form>
      )}

      <div className={grouped.length > 0 ? 'mt-3' : 'mt-2'}>
        <h3 className="text-xs font-semibold text-[var(--text-secondary)]">{t('개별 칸 목록', 'Field list')} ({fields.length})</h3>
        <p className="my-1.5 text-sm">{t('비어 있던 칸과 입력 안내를 모았습니다. 필요한 칸만 선택하세요.', 'These fields need input. Choose the ones you need.')}</p>
        <div className="flex flex-wrap gap-3 items-center text-xs">
          <label className="inline-flex min-h-9 items-center gap-2"><input type="checkbox" checked={missing} onChange={(e) => onlyMissing(e.target.checked)} />{t('미작성만 보기', 'Only unfilled')} ({empty.length})</label>
          <label className="inline-flex min-h-9 items-center gap-2"><input type="checkbox" checked={overwriteFilled} onChange={(e) => setOverwriteFilled(e.target.checked)} />{t('채운 칸도 수정', 'Edit filled too')}</label>
        </div>
        {!list.length && <p className="py-3">{t('표시할 빈칸이 없습니다.', 'No blank fields to show.')}</p>}
        <ul className="divide-y divide-[var(--border)]">
          {list.slice(0, limit).map((f) => {
            const checked = ids.includes(f.sourceId);
            const allowed = !selected || (!!f.group && f.group === selected.group) || (!!f.canonicalGroup && f.canonicalGroup === selected.canonicalGroup);
            const selectable = !f.signature && (!f.value.trim() || overwriteFilled);
            return <li key={f.sourceId} className="flex items-center gap-2">
              {selectable && <input type="checkbox" className="size-4 mx-1" disabled={!checked && !allowed}
                aria-label={t(f.label + ' 선택', 'Select ' + f.label)} checked={checked}
                onChange={() => { choose(checked ? ids.filter((id) => id !== f.sourceId) : [...ids, f.sourceId]); showIssue(false); }} />}
              <button type="button" onClick={() => jump(f)} className="flex-1 min-w-0 text-left flex items-center justify-between gap-2 py-2 min-h-12">
                <span className="min-w-0"><b className="block truncate text-sm">{f.label}</b>
                <span className="text-xs text-[var(--text-secondary)]">
                  {f.table > 0
                    ? t(`표 ${f.table} · ${f.row + 1}행 ${f.col + 1}열`, `Table ${f.table} · R${f.row + 1} C${f.col + 1}`)
                    : (f.page ? t(`${f.page}쪽 · 본문 항목`, `p. ${f.page} · Inline field`) : t('본문 항목', 'Inline field'))}
                </span></span>
                <span className="max-w-1/2 truncate text-xs text-[var(--accent)]">{f.value.trim() || (f.signature ? t('서명 확인', 'Review signature') : t('이동', 'Go to'))}</span>
              </button>
            </li>;
          })}
        </ul>
        {list.length > limit && <button type="button" className="toolbar-btn" onClick={() => setLimit(limit + 40)}>{t('더 보기', 'More')}</button>}
        {selected && <form className="sticky bottom-0 bg-[var(--surface)] py-2 space-y-2 border-t border-[var(--border)]" onSubmit={(e) => {
          e.preventDefault();
          if (!fillBlanks(editor, native, ids, value, { allowOverwrite: overwriteFilled })) { showIssue(true); return; }
          select(selected.sourceId);
          reset();
        }}>
          {(selected.canonicalGroup ?? selected.group) && <button type="button" className="toolbar-btn underline" onClick={() => choose(list.filter((f) => ((f.canonicalGroup ?? f.group) === (selected.canonicalGroup ?? selected.group) || (f.group && f.group === selected.group)) && !f.signature && (!f.value.trim() || overwriteFilled)).map((f) => f.sourceId))}>{t('같은 항목의 빈칸 모두 선택', 'Select all matching blanks')}</button>}
          <div className="flex gap-2">
            <input className="flex-1 min-w-0 border border-[var(--border)] rounded-md p-2 text-base" aria-label={t('함께 입력할 내용', 'Fill value')} value={value} onChange={(e) => setValue(e.target.value)} placeholder={selected.label} />
            <button className="toolbar-btn font-semibold text-[var(--accent)]" type="submit" disabled={!value.trim()}>{t(ids.length + '칸 입력', 'Fill ' + ids.length)}</button>
          </div>
          {issue && <p role="alert">{t('칸을 다시 확인하세요. 입력하지 않았습니다.', 'Check the selection. No fields were filled.')}</p>}
        </form>}
      </div>
    </dialog>
  </>;
}
