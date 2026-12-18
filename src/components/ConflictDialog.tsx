import { useEffect, useRef, useState } from 'react';
import { diffDocuments } from '../agent/engine';
import { makeDocId, openDocumentFromBytes, serializeDocumentToBytes } from '../formats';
import { t } from '../i18n';
import { readCurrentFile } from '../platform/fileSystem';
import { mergePayload } from '../platform/mergeChanges';
import { highlightChange } from '../platform/saveComparison';
import type { OpenDocument } from '../types/document';

async function compare(doc: OpenDocument, source?: Uint8Array, selected?: Uint8Array) {
  const bytes = selected ?? await readCurrentFile(doc);
  const disk = await openDocumentFromBytes(doc.name, bytes);
  const external = { ...disk, name: t('외부본-', 'External-') + disk.name };
  const changes = diffDocuments(doc, disk).changes;
  const result = { bytes, external, count: changes.length, changes: changes.slice(0, 50).map(change => ({
    location: change.location, parts: highlightChange(change),
  })) };
  if (!source || !doc.dirty) return { ...result, merged: undefined, reason: undefined };
  try {
    const base = await openDocumentFromBytes(doc.name, source, { forceFormat: doc.format });
    const merged = { ...disk, payload: mergePayload(base, doc, disk), name: t('병합본-', 'Merged-') + doc.name,
      dirty: true, updatedAt: Date.now(), id: makeDocId() };
    const saved = await serializeDocumentToBytes(merged);
    if (saved.actualFormat !== doc.format) throw Error(t('변환이 필요합니다.', 'Conversion required.'));
    const verified = await openDocumentFromBytes(doc.name, saved.bytes, { forceFormat: doc.format });
    if (diffDocuments(merged, verified).changed) throw Error(t('병합 후 다시 읽은 내용이 다릅니다.', 'Round-trip validation failed.'));
    return { ...result, merged, reason: undefined };
  } catch (e) {
    return { ...result, merged: undefined, reason: (e as Error).message };
  }
}

export default function ConflictDialog({ doc, source, selected, close, open }: {
  doc: OpenDocument; source?: Uint8Array; selected?: Uint8Array; close: () => void; open: (copy: OpenDocument, source: Uint8Array) => void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const [result, setResult] = useState<Awaited<ReturnType<typeof compare>>>();
  const [error, setError] = useState('');
  useEffect(() => {
    const dialog = ref.current!;
    setResult(undefined);
    setError('');
    dialog.showModal();
    let alive = true;
    void compare(doc, source, selected).then(r => { if (alive) setResult(r); }).catch(() => {
      if (alive) setError(t('외부 파일을 읽지 못했습니다. 편집본을 다른 이름으로 저장해 주세요.', 'Could not read the external file. Save your edits under a new name.'));
    });
    return () => { alive = false; dialog.close(); };
  }, [doc, source, selected]);
  return <dialog ref={ref} aria-labelledby="conflict-title" onCancel={close}
    className="m-auto w-[calc(100%-2rem)] max-w-xl max-h-[90dvh] overflow-auto rounded-xl bg-[var(--surface)] text-[var(--text-primary)] p-4 text-sm backdrop:bg-black/40">
    <h2 className="font-semibold text-base" id="conflict-title">{t('외부 변경 비교', 'Compare external edits')}</h2>
    <p className="my-2">{t('비교 시점의 사본을 새 탭에서 엽니다. 현재 탭과 원본 파일은 그대로 유지됩니다.', 'Open a snapshot in a new tab. The current tab and file stay unchanged.')}</p>
    {error ? <p role="alert">{error}</p> : !result ? <p role="status">{t('비교 중…', 'Comparing…')}</p> :
      <>
        <div className="max-h-[45dvh] overflow-auto break-words" tabIndex={0}>
          <div className="sticky top-0 grid grid-cols-2 gap-3 py-2 font-medium bg-[var(--surface)]"><span>{t('내 편집본', 'My edits')}</span><span>{t('외부 파일', 'External file')}</span></div>
          {result.changes.map(({ location, parts }, i) =>
            <div key={i} className="border-t border-[var(--border)] py-2">
              <span className="text-xs opacity-80">{location}</span>
              <div className="grid grid-cols-2 gap-3 whitespace-pre-wrap">{parts.map(({ prefix, delta, suffix },j) =>
                <div key={j} className="min-w-0 [overflow-wrap:anywhere]">{prefix}<mark>{delta || '—'}</mark>{suffix}</div>)}</div>
            </div>)}
          {!result.changes.length && <p>{t('비교 가능한 내용에서 차이를 찾지 못했습니다.', 'No differences in comparable content.')}</p>}
          {result.count > 50 && <p>{t(`차이점 ${result.count}개 중 50개를 표시합니다.`, `Showing 50 of ${result.count} differences.`)}</p>}
        </div>
        {result.reason && <p role="status" className="my-3">{result.reason} {t('자동 병합하지 않았습니다.', 'No automatic merge was made.')}</p>}
      </>}
    <div className="flex flex-wrap justify-end mt-4 gap-2">
      <button className="toolbar-btn min-h-11" onClick={close}>{t('닫기','Close')}</button>
      {result && <button className="toolbar-btn min-h-11" onClick={() => open(result.external, result.bytes)}>{t('외부본 열기', 'Open external copy')}</button>}
      {result?.merged && <button className="px-3 rounded-md min-h-11 bg-blue-700 text-white" onClick={() => open(result.merged!, result.bytes)}>{t('병합본 열기','Open merged copy')}</button>}
    </div>
  </dialog>;
}
