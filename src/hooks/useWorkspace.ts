import { useCallback, useEffect, useLayoutEffect, useRef, useState, type RefObject } from 'react';
import { t } from '../i18n';
import { useWorkspaceTabs } from './useWorkspaceTabs';
import { clearAllDocViewStates, clearDocViewState } from '../platform/docViewState';
import { deleteWorkspaceDoc, listWorkspaceDocs, saveWorkspaceDoc, type RecentDoc, type StoredDocRecord } from '../platform/storage';
import type { OpenDocument } from '../types/document';
import { isIosTauriRuntime, isTauriRuntime } from '../platform/runtime';

type DraftState = 'saving' | 'saved' | 'failed';
type Timer = { deadline: number; handle: ReturnType<typeof setTimeout>; doc: OpenDocument };
const PREFS = 'opendocs.recentPreferences';
export interface Preferences { hidden: boolean; days: number; resume?: boolean }
function preferences(): Preferences {
  try {
    const value = JSON.parse(localStorage.getItem(PREFS) ?? '{}');
    return { hidden: value.hidden === true, resume: value.resume !== false, days: [7, 30, 90].includes(value.days) ? value.days : 0 };
  } catch { return { hidden: false, days: 0 }; }
}

export function useWorkspace(docs: OpenDocument[], activeId: string | null, saving: RefObject<boolean>) {
  const [recentDocs, setRecentDocs] = useState<RecentDoc[]>([]);
  const [prefs, setPrefs] = useState(preferences);
  const tabs = useWorkspaceTabs(docs, activeId, prefs.resume !== false);
  const versions = useRef(new Map<string, number>());
  const sources = useRef(new Map<string, Uint8Array>());
  const [error, setError] = useState('');
  const [status, setStatus] = useState<Map<OpenDocument, DraftState>>(() => new Map());
  const generation = useRef(0);
  const live = useRef(docs);
  // Only committed React state is eligible for a checkpoint.
  useLayoutEffect(() => { live.current = docs; }, [docs]);
  const lastAttempt = useRef(new Map<string, number>());
  const background = useRef(false);
  const timers = useRef(new Map<string, Timer>());
  const chains = useRef(new Map<string, Promise<boolean>>());
  const submitted = useRef(new WeakMap<OpenDocument, Promise<boolean>>());
  const durable = useRef(new WeakSet<OpenDocument>());
  const draftIssues = useRef(new WeakMap<OpenDocument, string>());
  const retries = useRef(new WeakMap<OpenDocument, number>());
  const lastActive = useRef(activeId);

  const persist = useCallback(async (row: StoredDocRecord) => {
    const version = versions.current.get(row.id) ?? 0;
    await saveWorkspaceDoc(row, version);
    versions.current.set(row.id, version + 1);
  }, []);

  const refresh = useCallback(async () => {
    const seq = ++generation.current;
    try {
      let rows = await listWorkspaceDocs();
      const days = preferences().days;
      if (days) {
        const cutoff = Date.now() - days * 86_400_000;
        let changed = false;
        for (const row of rows) {
          // Each write yields to the UI. A later candidate may now be open.
          if (seq !== generation.current) return;
          if (row.draft || live.current.some(d => d.id === row.id)) continue;
          if (row.updatedAt >= cutoff && !row.versions.some(v => v.updatedAt < cutoff)) continue;
          await deleteWorkspaceDoc(row.id, cutoff, row.version);
          changed = true;
        }
        if (changed) rows = await listWorkspaceDocs();
      }
      if (seq === generation.current) setRecentDocs(rows);
    } catch {
      if (seq === generation.current) setError(t('기기 저장소를 열지 못했습니다. 저장 공간과 다른 OpenDocs 창을 확인해 주세요.', 'Could not open device storage. Check free space and other OpenDocs windows.'));
    }
  }, []);
  useEffect(() => { void refresh(); }, [refresh, prefs.days]);

  useEffect(() => {
    const sync = (event: StorageEvent) => { if (event.key === PREFS) setPrefs(preferences()); };
    window.addEventListener('storage', sync);
    return () => window.removeEventListener('storage', sync);
  }, []);

  const updatePreferences = useCallback((next: Preferences) => {
    try {
      localStorage.setItem(PREFS, JSON.stringify(next));
      if (next.resume === false) clearAllDocViewStates();
      setPrefs(next);
    } catch { setError(t('이 기기에 최근 문서 설정을 저장할 수 없습니다.', 'Could not save recent document settings on this device.')); }
  }, []);

  // Keep operations ordered within one document without delaying unrelated tabs.
  const enqueue = useCallback((id: string, job: () => Promise<void>, fail: (error: unknown) => void) => {
    const queue = chains.current;
    const task = (queue.get(id) ?? Promise.resolve()).then(job).then(() => {
      void refresh();
      return true;
    }, error => { fail(error); return false; });
    queue.set(id, task);
    void task.then(() => { if (queue.get(id) === task) queue.delete(id); });
    return task;
  }, [refresh]);

  const cancelTimer = useCallback((id: string) => {
    clearTimeout(timers.current.get(id)?.handle);
    timers.current.delete(id);
  }, []);

  const record = useCallback((doc: OpenDocument, data: StoredDocRecord, mode: 'open' | 'save' | 'reload' = doc.dirty ? 'save' : 'open') => {
    // A native save may have completed after the user made another edit.
    const current = live.current.find(d => d.id === doc.id);
    if ((current && current !== doc) || (!current && doc.dirty) || data.id !== doc.id ||
        (mode !== 'reload' && data.format !== doc.format) ||
        !(data.bytes instanceof Uint8Array) || data.bytes.byteLength !== data.fileSize) return Promise.resolve(false);
    if (mode === 'open') sources.current.set(doc.id, data.bytes);
    cancelTimer(doc.id);
    return enqueue(doc.id, async () => {
      if (mode !== 'open' && !live.current.includes(doc)) throw Error('stale');
      await persist({ ...data, layoutLocked: doc.payload.kind === 'text' ? undefined : doc.payload.data.layoutLocked });
      if (mode === 'reload' && !live.current.includes(doc)) throw Error('stale');
      if (live.current.some(d => d.id === doc.id)) sources.current.set(doc.id, data.bytes);
      if (mode === 'reload') return;
      // A blur while Files is closing must not turn the just-saved revision
      // into a draft again. Subsequent edits use a different object.
      durable.current.add(doc);
    },
      () => setError(t('최근 문서에 사본을 기록하지 못했습니다. 기기 저장 공간을 확인해 주세요.', 'Could not save a recent copy. Check free space on this device.')));
  }, [cancelTimer, enqueue, persist]);

  const flush = useCallback((doc: OpenDocument): Promise<boolean> => {
    if (!doc.dirty || durable.current.has(doc)) return Promise.resolve(true);
    if (!live.current.includes(doc)) return Promise.resolve(false);
    const pending = submitted.current.get(doc);
    if (pending) return pending;
    cancelTimer(doc.id);
    const mark = (value: DraftState) => {
      if (live.current.includes(doc)) setStatus(prev => new Map(prev).set(doc, value));
    };
    draftIssues.current.delete(doc);
    mark('saving');
    // Capture the time before waiting for serialization, including in another window.
    const updatedAt = Date.now();
    lastAttempt.current.set(doc.id, updatedAt);
    const task = enqueue(doc.id, async () => {
      if (!live.current.includes(doc) || durable.current.has(doc)) return;
      const edits = doc.payload;
      const baseline = sources.current.get(doc.id) ?? (edits.kind === 'pdf'
        ? edits.data.savedPrintBytes ?? edits.data.sourceBytes
        : edits.kind === 'text' ? undefined : edits.data.originalBytes);
      // Keep an editable structured clone, even for non-exportable forms,
      // legacy spreadsheets and PDF operations on a different base file.
      let bytes = baseline;
      if (edits.kind === 'text') {
        const { serializeDocumentToBytes } = await import('../formats');
        bytes = (await serializeDocumentToBytes(doc)).bytes;
      } else if (doc.format === 'docx' && baseline && baseline.length <= 4 * 1024 * 1024) {
        // Older clients read the DOCX projection directly. Never wait on a
        // blocked renderer indefinitely or treat export failure as data loss.
        let timeout: number | undefined;
        try {
          const projection = await Promise.race([
            import('../formats').then(m => m.serializeDocumentToBytes(doc)),
            new Promise<undefined>(resolve => { timeout = window.setTimeout(resolve, 350); }),
          ]);
          if (projection?.actualFormat === doc.format && projection.bytes instanceof Uint8Array) bytes = projection.bytes;
        } catch { /* use the baseline */ } finally { clearTimeout(timeout); }
      }
      if (!(bytes instanceof Uint8Array)) throw Error('missing source');
      if (!live.current.some(d => d.id === doc.id && d.dirty)) return;
      await persist({
        id: doc.id, format: doc.format, name: doc.name, bytes, draft: true, fileSize: bytes.byteLength, updatedAt,
        source: baseline, edits, layoutLocked: edits.kind === 'text' ? undefined : edits.data.layoutLocked,
      });
      retries.current.delete(doc);
      durable.current.add(doc);
      mark('saved');
    }, error => {
      if (!live.current.includes(doc) || durable.current.has(doc)) return;
      const attempt = retries.current.get(doc) ?? 0;
      if (error instanceof DOMException && ['AbortError', 'UnknownError', 'TimeoutError'].includes(error.name) &&
          attempt < 2 && !timers.current.has(doc.id)) {
        const delay = attempt === 0 ? 2000 : 8000;
        retries.current.set(doc, attempt + 1);
        const handle = setTimeout(() => void flush(doc), delay);
        timers.current.set(doc.id, { doc, deadline: Date.now() + delay, handle });
      }
      draftIssues.current.set(doc, t('기기 공간과 다른 창의 변경 사항을 확인한 뒤 재시도하거나 사본으로 저장해 주세요.',
        'Check free space and changes in other windows, then retry or save a copy.'));
      mark('failed');
    }).then(ok => ok && durable.current.has(doc));
    submitted.current.set(doc, task);
    void task.then(() => submitted.current.delete(doc));
    return task;
  }, [cancelTimer, enqueue, persist]);

  useLayoutEffect(() => {
    const previous = lastActive.current;
    lastActive.current = activeId;
    setStatus(prev => {
      if (Array.from(prev.keys()).every(d => docs.includes(d))) return prev;
      return new Map([...prev].filter(([d]) => docs.includes(d)));
    });
    for (const id of sources.current.keys()) {
      if (!docs.some(d => d.id === id)) sources.current.delete(id);
    }
    for (const id of versions.current.keys()) {
      if (!docs.some(d => d.id === id) && !chains.current.has(id)) versions.current.delete(id);
    }
    for (const id of lastAttempt.current.keys()) {
      if (!docs.some(d => d.id === id && d.dirty)) lastAttempt.current.delete(id);
    }
    for (const id of timers.current.keys()) {
      if (!docs.some(d => d.id === id && d.dirty)) cancelTimer(id);
    }
    for (const doc of docs) {
      if (!doc.dirty || durable.current.has(doc) || submitted.current.has(doc)) continue;
      const large = doc.fileSize > 8 * 1024 * 1024;
      const last = lastAttempt.current.get(doc.id);
      // Write the first edit immediately. Inactive tabs can still receive a
      // final IME update after the tab selection itself has committed.
      if (document.hidden || background.current || doc.id !== activeId || previous !== activeId ||
          last === undefined || Date.now() - last >= (large ? 1500 : 600)) {
        void flush(doc);
        continue;
      }
      const old = timers.current.get(doc.id);
      if (old?.doc === doc) continue;
      // Bound continuous input as well as short edits. Avoid rebuilding a
      // large package after each keystroke while its last write is in flight.
      const deadline = old?.deadline ?? last + (large ? 1500 : 600);
      cancelTimer(doc.id);
      const handle = setTimeout(() => void flush(doc), Math.min(large ? 450 : 150, Math.max(0, deadline - Date.now())));
      timers.current.set(doc.id, { doc, deadline, handle });
    }
  }, [docs, activeId, cancelTimer, flush]);

  useEffect(() => {
    const pending = () => live.current.filter(d => d.dirty && !durable.current.has(d));
    const flushAll = () => { for (const doc of pending()) void flush(doc); };
    const afterInput = () => queueMicrotask(flushAll);
    const leave = () => {
      background.current = true;
      window.dispatchEvent(new Event('opendocs:flush-layout'));
      flushAll();
    };
    const resume = () => { background.current = false; };
    const onVisibility = () => { if (document.hidden) leave(); else resume(); };
    let followUp: number | undefined;
    const focusOut = () => {
      // React may commit a blur handler after the synchronous event.
      afterInput();
      window.clearTimeout(followUp);
      followUp = window.setTimeout(flushAll, 0);
    };
    const beforeUnload = (event: BeforeUnloadEvent) => {
      leave();
      if (!pending().length && !saving.current) return;
      event.preventDefault();
      event.returnValue = true;
    };
    window.addEventListener('pagehide', leave);
    window.addEventListener('blur', leave);
    window.addEventListener('focus', resume);
    window.addEventListener('pageshow', resume);
    document.addEventListener('resume', resume);
    document.addEventListener('focusout', focusOut);
    document.addEventListener('compositionend', focusOut);
    window.addEventListener('opendocs:flush-layout', afterInput);
    document.addEventListener('freeze', leave);
    window.addEventListener('beforeunload', beforeUnload);
    document.addEventListener('visibilitychange', onVisibility);
    const scheduled = timers.current;
    return () => {
      window.removeEventListener('pagehide', leave);
      window.removeEventListener('blur', leave);
      window.removeEventListener('focus', resume);
      window.removeEventListener('pageshow', resume);
      document.removeEventListener('resume', resume);
      document.removeEventListener('focusout', focusOut);
      document.removeEventListener('compositionend', focusOut);
      window.removeEventListener('opendocs:flush-layout', afterInput);
      document.removeEventListener('freeze', leave);
      window.removeEventListener('beforeunload', beforeUnload);
      document.removeEventListener('visibilitychange', onVisibility);
      window.clearTimeout(followUp);
      for (const { handle } of scheduled.values()) clearTimeout(handle);
      scheduled.clear();
    };
  }, [flush, saving]);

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
            setError(t('아직 저장하지 못한 입력이 있습니다. 저장 상태를 확인한 뒤 창을 닫아 주세요.', 'Some edits are still unsaved. Check the save status before closing.'));
          }
        } catch {
          event.preventDefault();
          setError(t('임시 저장에 실패해 창을 열어 두었습니다. 파일로 저장해 주세요.', 'Draft save failed. The window is still open. Save to a file.'));
        } finally { closing = false; }
      });
      if (disposed) stop();
      else unlisten = stop;
    }).catch(() => { if (!disposed) setError(t('창을 닫기 전에 파일로 저장해 주세요. 종료 시 임시 저장을 확인할 수 없습니다.', 'Save to a file before closing. Draft saving at exit could not be verified.')); });
    return () => { disposed = true; unlisten?.(); };
  }, [flush, saving]);

  const adoptDraft = useCallback((doc: OpenDocument, source?: Uint8Array, version?: number) => {
    if (source) sources.current.set(doc.id, source);
    if (version !== undefined) versions.current.set(doc.id, version);
    if (!doc.dirty || version === 0) return;
    durable.current.add(doc);
    setStatus(prev => new Map(prev).set(doc, 'saved'));
  }, []);

  const remove = useCallback((id: string, expected: number) => {
    if (live.current.some(d => d.id === id)) {
      setError(t('기록을 지우려면 먼저 문서 탭을 닫아 주세요.', 'Close this tab before removing its history.'));
      return;
    }
    // The dialog can outlive a catalog refresh. Never upgrade its consent to a newer version.
    if (!expected || recentDocs.find(row => row.id === id)?.version !== expected) {
      setError(t('기록이 변경되었습니다. 최신 기록을 확인하고 다시 선택해 주세요.', 'History changed. Review the latest entry and select it again.'));
      return;
    }
    void enqueue(id, async () => {
      if (live.current.some(d => d.id === id)) throw new Error('Document reopened');
      await deleteWorkspaceDoc(id, undefined, expected);
      tabs.forget(id);
      clearDocViewState(id);
      versions.current.delete(id);
    }, () => {
      setError(t('기록을 삭제하지 못했습니다. 최신 목록과 열린 탭을 확인해 주세요.', 'Could not remove this entry. Check recent documents and open tabs.'));
      void refresh();
    });
  }, [enqueue, recentDocs, refresh, tabs]);

  const draftIssue = (doc: OpenDocument) => draftIssues.current.get(doc);
  return { tabs, recentDocs, record, flush, adoptDraft, remove, prefs, updatePreferences, status, draftIssue, error, setError, live };
}
