import { useCallback, useEffect, useRef, useState, type RefObject } from 'react';
import { serializeDocumentToBytes } from '../formats';
import { replaceExtension } from '../formats/registry';
import { deleteWorkspaceDoc, listWorkspaceDocs, saveWorkspaceDoc, type RecentDoc, type StoredDocRecord } from '../platform/storage';
import type { OpenDocument } from '../types/document';
import { isIosTauriRuntime, isTauriRuntime } from '../platform/fileSystem';

type DraftState = 'saving' | 'saved' | 'failed';
type Timer = { deadline: number; handle: ReturnType<typeof setTimeout>; doc: OpenDocument };
const PREFS = 'opendocs.recentPreferences';
export interface Preferences { hidden: boolean; days: number }
function preferences(): Preferences {
  try {
    const value = JSON.parse(localStorage.getItem(PREFS) ?? '{}');
    return { hidden: value.hidden === true, days: [7, 30, 90].includes(value.days) ? value.days : 0 };
  } catch { return { hidden: false, days: 0 }; }
}

export function useWorkspace(docs: OpenDocument[], activeId: string | null, saving: RefObject<boolean>) {
  const [recentDocs, setRecentDocs] = useState<RecentDoc[]>([]);
  const [prefs, setPrefs] = useState(preferences);
  const [error, setError] = useState('');
  const [status, setStatus] = useState<Map<OpenDocument, DraftState>>(() => new Map());
  const generation = useRef(0);
  const live = useRef(docs);
  live.current = docs;
  const timers = useRef(new Map<string, Timer>());
  const chains = useRef(new Map<string, Promise<boolean>>());
  const submitted = useRef(new WeakMap<OpenDocument, Promise<boolean>>());
  const durable = useRef(new WeakSet<OpenDocument>());
  const draftIssues = useRef(new WeakMap<OpenDocument, string>());
  const lastActive = useRef(activeId);

  const refresh = useCallback(async () => {
    const seq = ++generation.current;
    try {
      let rows = await listWorkspaceDocs();
      const days = preferences().days;
      if (days) {
        const cutoff = Date.now() - days * 86_400_000;
        const expired = rows.filter(r => !r.draft && r.updatedAt < cutoff && !live.current.some(d => d.id === r.id));
        for (const row of expired) await deleteWorkspaceDoc(row.id, cutoff);
        if (expired.length) rows = await listWorkspaceDocs();
      }
      if (seq === generation.current) setRecentDocs(rows);
    } catch {
      if (seq === generation.current) setError('기기 저장소를 열지 못했습니다. 저장 공간과 다른 OpenDocs 창을 확인해 주세요.');
    }
  }, []);
  useEffect(() => { void refresh(); }, [refresh, prefs.days]);

  const updatePreferences = useCallback((next: Preferences) => {
    try {
      localStorage.setItem(PREFS, JSON.stringify(next));
      setPrefs(next);
    } catch { setError('이 기기에 최근 문서 설정을 저장할 수 없습니다.'); }
  }, []);

  // Keep operations ordered within one document without delaying unrelated tabs.
  const enqueue = useCallback((id: string, job: () => Promise<void>, fail: () => void) => {
    const queue = chains.current;
    const task = (queue.get(id) ?? Promise.resolve()).then(job).then(() => {
      void refresh();
      return true;
    }, () => { fail(); return false; });
    queue.set(id, task);
    void task.then(() => { if (queue.get(id) === task) queue.delete(id); });
    return task;
  }, [refresh]);

  const cancelTimer = useCallback((id: string) => {
    clearTimeout(timers.current.get(id)?.handle);
    timers.current.delete(id);
  }, []);

  const record = useCallback((doc: OpenDocument, data: StoredDocRecord) => {
    // A native save may have completed after the user made another edit.
    const current = live.current.find(d => d.id === doc.id);
    if (current && current !== doc && current.dirty) return Promise.resolve(false);
    cancelTimer(doc.id);
    return enqueue(doc.id, async () => {
      await saveWorkspaceDoc(data);
      // A blur while Files is closing must not turn the just-saved revision
      // into a draft again. Subsequent edits use a different object.
      durable.current.add(doc);
    },
      () => setError('최근 문서에 사본을 기록하지 못했습니다. 기기 저장 공간을 확인해 주세요.'));
  }, [cancelTimer, enqueue]);

  const flush = useCallback((doc: OpenDocument) => {
    if (!doc.dirty || durable.current.has(doc)) return Promise.resolve(true);
    const pending = submitted.current.get(doc);
    if (pending) return pending;
    if (timers.current.get(doc.id)?.doc === doc) cancelTimer(doc.id);
    const mark = (value: DraftState) => {
      if (live.current.includes(doc)) setStatus(prev => new Map(prev).set(doc, value));
    };
    draftIssues.current.delete(doc);
    mark('saving');
    const task = enqueue(doc.id, async () => {
      if (!live.current.includes(doc) || durable.current.has(doc)) return;
      // A layout rejection needs an edit to the document. Retrying the same
      // bytes or choosing a new destination cannot repair an overflowing field.
      const { bytes, actualFormat } = await serializeDocumentToBytes(doc).catch((error: unknown) => {
        if (doc.payload.kind === 'rich' && (doc.payload.data.formMode || doc.payload.data.layoutLocked) &&
            error instanceof Error && /[가-힣]/.test(error.message)) {
          draftIssues.current.set(doc, error.message);
        }
        throw error;
      });
      // A long serialization can finish between keystrokes. Keep the checkpoint
      // and let the newer revision follow it on this document's queue.
      if (!live.current.some(d => d.id === doc.id && d.dirty)) return;
      await saveWorkspaceDoc({
        id: doc.id, format: actualFormat, bytes, draft: true, fileSize: bytes.byteLength, updatedAt: Date.now(),
        name: actualFormat === doc.format ? doc.name : replaceExtension(doc.name, actualFormat),
      });
      durable.current.add(doc);
      mark('saved');
    }, () => mark('failed'));
    submitted.current.set(doc, task);
    void task.then(() => submitted.current.delete(doc));
    return task;
  }, [cancelTimer, enqueue]);

  useEffect(() => {
    const previous = lastActive.current;
    lastActive.current = activeId;
    setStatus(prev => {
      if (Array.from(prev.keys()).every(d => docs.includes(d))) return prev;
      return new Map([...prev].filter(([d]) => docs.includes(d)));
    });
    for (const id of timers.current.keys()) {
      if (!docs.some(d => d.id === id && d.dirty)) cancelTimer(id);
    }
    for (const doc of docs) {
      if (!doc.dirty || durable.current.has(doc) || submitted.current.has(doc)) continue;
      if (document.hidden || (previous === doc.id && previous !== activeId)) {
        void flush(doc);
        continue;
      }
      const old = timers.current.get(doc.id);
      if (old?.doc === doc) continue;
      // Bound continuous input as well as short edits. Avoid rebuilding a
      // large package after each keystroke while its last write is in flight.
      const large = doc.fileSize > 8 * 1024 * 1024;
      const deadline = old?.deadline ?? Date.now() + (large ? 2500 : 1500);
      cancelTimer(doc.id);
      const handle = setTimeout(() => void flush(doc), Math.min(large ? 750 : 350, Math.max(0, deadline - Date.now())));
      timers.current.set(doc.id, { doc, deadline, handle });
    }
  }, [docs, activeId, cancelTimer, flush]);

  useEffect(() => {
    const pending = () => live.current.filter(d => d.dirty && !durable.current.has(d));
    const flushAll = () => { for (const doc of pending()) void flush(doc); };
    const afterInput = () => queueMicrotask(flushAll);
    const onVisibility = () => { if (document.hidden) flushAll(); };
    const beforeUnload = (event: BeforeUnloadEvent) => {
      if (!pending().length) return;
      flushAll();
      event.preventDefault();
      event.returnValue = true;
    };
    window.addEventListener('pagehide', flushAll);
    window.addEventListener('blur', afterInput);
    window.addEventListener('opendocs:flush-layout', afterInput);
    document.addEventListener('freeze', flushAll);
    window.addEventListener('beforeunload', beforeUnload);
    document.addEventListener('visibilitychange', onVisibility);
    const scheduled = timers.current;
    return () => {
      window.removeEventListener('pagehide', flushAll);
      window.removeEventListener('blur', afterInput);
      window.removeEventListener('opendocs:flush-layout', afterInput);
      document.removeEventListener('freeze', flushAll);
      window.removeEventListener('beforeunload', beforeUnload);
      document.removeEventListener('visibilitychange', onVisibility);
      for (const { handle } of scheduled.values()) clearTimeout(handle);
      scheduled.clear();
    };
  }, [flush]);

  useEffect(() => {
    if (!isTauriRuntime() || isIosTauriRuntime() || !/Macintosh/.test(navigator.userAgent)) return;
    let disposed = false;
    let unlisten: (() => void) | undefined;
    let closing = false;
    const pending = () => live.current.filter(d => d.dirty && !durable.current.has(d));
    void import('@tauri-apps/api/window').then(async ({ getCurrentWindow }) => {
      if (disposed) return;
      const stop = await getCurrentWindow().onCloseRequested(async event => {
        if (closing || saving.current) {
          event.preventDefault();
          return;
        }
        closing = true;
        try {
          if (document.activeElement instanceof HTMLElement) document.activeElement.blur();
          // Let compositionend and the editor's state update run before taking the snapshot.
          await new Promise(resolve => setTimeout(resolve, 0));
          await Promise.all(pending().map(flush));
          if (pending().length || saving.current) {
            event.preventDefault();
            setError('아직 저장하지 못한 입력이 있습니다. 저장 상태를 확인한 뒤 창을 닫아 주세요.');
          }
        } catch {
          event.preventDefault();
          setError('임시 저장에 실패해 창을 열어 두었습니다. 파일로 저장해 주세요.');
        } finally { closing = false; }
      });
      if (disposed) stop();
      else unlisten = stop;
    }).catch(() => { if (!disposed) setError('창을 닫기 전에 파일로 저장해 주세요. 종료 시 임시 저장을 확인할 수 없습니다.'); });
    return () => { disposed = true; unlisten?.(); };
  }, [flush, saving]);

  const adoptDraft = useCallback((doc: OpenDocument) => {
    durable.current.add(doc);
    setStatus(prev => new Map(prev).set(doc, 'saved'));
  }, []);

  const remove = useCallback((id: string) => {
    if (live.current.some(d => d.id === id && d.dirty)) {
      setError('열려 있는 문서에 저장하지 않은 변경사항이 있습니다. 먼저 저장하거나 탭을 닫아 주세요.');
      return;
    }
    void enqueue(id, () => deleteWorkspaceDoc(id), () => setError('보관된 문서를 삭제하지 못했습니다.'));
  }, [enqueue]);

  const draftIssue = (doc: OpenDocument) => draftIssues.current.get(doc);
  return { recentDocs, record, flush, adoptDraft, remove, prefs, updatePreferences, status, draftIssue, error, setError, live };
}
