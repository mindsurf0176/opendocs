import { lazy, Suspense, useCallback, useEffect, useRef, useState } from 'react';
import {
  FolderOpen,
  Save,
  SaveAll,
  Plus,
  X,
  Menu,
  Sun,
  Moon,
  FileStack,
  CheckCircle2,
  AlertTriangle,
  Home,
  Printer,
  Bot,
  RefreshCw,
  Scale,
  Search,
  Sparkles,
  Loader2,
} from 'lucide-react';
import type { DocumentFormat, DocumentPayload, OpenDocument } from './types/document';
import {
  createSampleDocument,
  openDocumentFromBytes,
  serializeDocumentToBytes,
  type SampleTemplateKey,
} from './formats';
import { getFormatMeta, replaceExtension, suggestEditedCopyName } from './formats/registry';
import { convertDocumentToTarget, type ConversionTarget } from './formats/convert';
import { inspectXlsxSaveStrategy } from './formats/spreadsheet';
import { createWorkbookBaseline, inspectXlsxPreservedFeatures } from './formats/xlsxInPlace';
import { extractPdfPagesTextBrowser } from './platform/pdfBrowser';
import {
  isTauriRuntime,
  pickLocalFiles,
  selectNativeFile,
  type LocalFileSelection,
  readDroppedFiles,
  readNativeFilePath,
  saveBytesToDisk,
  statNativeFile,
  subscribeNativeOpenFiles,
} from './platform/fileSystem';
import {
  deleteWorkspaceDoc,
  listWorkspaceDocs,
  saveWorkspaceDoc,
  type StoredDocRecord,
} from './platform/storage';
import {
  isProFeatureAllowed,
  purchaseMobilePro,
  resolveEntitlementState,
  restoreMobilePro,
  syncMobileProEntitlement,
  type ProEntitlementState,
} from './platform/pro';
import { initMobileBillingBridge } from './platform/mobileBillingBridge';
import { FormatBadge } from './components/FormatBadge';
import { WelcomeView } from './components/WelcomeView';
import { AgentDrawer } from './components/AgentDrawer';
import { ConvertMenu } from './components/ConvertMenu';
import { PrintModal } from './components/PrintModal';
import {
  applyPatchOps,
  diffDocuments,
  inspectDocument,
  readDocumentSlice,
  searchDocument,
  validateDocument,
  type AgentPatchOp,
} from './agent/engine';
const TextEditor = lazy(() =>
  import('./editors/TextEditor').then((m) => ({ default: m.TextEditor })),
);
const RichDocEditor = lazy(() =>
  import('./editors/RichDocEditor').then((m) => ({ default: m.RichDocEditor })),
);
const SpreadsheetEditor = lazy(() =>
  import('./editors/SpreadsheetEditor').then((m) => ({ default: m.SpreadsheetEditor })),
);
const PresentationEditor = lazy(() =>
  import('./editors/PresentationEditor').then((m) => ({ default: m.PresentationEditor })),
);
const PdfEditor = lazy(() =>
  import('./editors/PdfEditor').then((m) => ({ default: m.PdfEditor })),
);

interface ToastState {
  type: 'ok' | 'error';
  message: string;
}

export function App() {
  const [docs, setDocs] = useState<OpenDocument[]>([]);
  const [activeId, setActiveId] = useState<string | null>(null);
  const [recentDocs, setRecentDocs] = useState<StoredDocRecord[]>([]);
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [dark, setDark] = useState(false);
  const [draggingOver, setDraggingOver] = useState(false);
  const [toast, setToast] = useState<ToastState | null>(null);
  const [busy, setBusy] = useState(false);
  const [opening, setOpening] = useState(false);
  const [openError, setOpenError] = useState<string>();
  const choosingFiles = useRef(false);
  const openQueue = useRef(Promise.resolve());
  const [findOpen, setFindOpen] = useState(false);
  const [agentOpen, setAgentOpen] = useState(false);
  const [printOpen, setPrintOpen] = useState(false);
  const [licenseOpen, setLicenseOpen] = useState(false);
  const [entitlement, setEntitlement] = useState<ProEntitlementState>(() =>
    resolveEntitlementState(),
  );
  const [proModalOpen, setProModalOpen] = useState(false);
  const [autosaveStatus, setAutosaveStatus] = useState<'idle' | 'saved'>('idle');
  const [externalChangedId, setExternalChangedId] = useState<string | null>(null);
  const mtimeByDocIdRef = useRef<Record<string, number>>({});

  const activeDoc = docs.find((d) => d.id === activeId) ?? null;

  const notify = useCallback((type: 'ok' | 'error', message: string) => {
    setToast({ type, message });
  }, []);

  useEffect(() => {
    if (!toast) return;
    const timer = setTimeout(() => setToast(null), 3400);
    return () => clearTimeout(timer);
  }, [toast]);

  useEffect(() => {
    document.documentElement.classList.toggle('dark', dark);
  }, [dark]);

  const refreshRecents = useCallback(async () => {
    const items = await listWorkspaceDocs();
    setRecentDocs(items);
  }, []);

  useEffect(() => {
    void refreshRecents();
  }, [refreshRecents]);

  useEffect(() => {
    if (!initMobileBillingBridge()) return;
    let cancelled = false;
    void syncMobileProEntitlement().then((synced) => {
      if (!cancelled) setEntitlement(synced);
    });
    return () => {
      cancelled = true;
    };
  }, []);

  const addOpenedDocs = useCallback(
    async (opened: OpenDocument[], rawBytesList?: Uint8Array[]) => {
      if (opened.length === 0) return;
      setDocs((prev) => {
        const byId = new Map(prev.map((d) => [d.id, d]));
        for (const doc of opened) byId.set(doc.id, doc);
        return Array.from(byId.values());
      });
      setActiveId(opened[opened.length - 1].id);
      setSidebarOpen(false);

      if (rawBytesList) {
        for (let i = 0; i < opened.length; i++) {
          const d = opened[i];
          const b = rawBytesList[i];
          if (b) {
            await saveWorkspaceDoc({
              id: d.id,
              name: d.name,
              format: d.format,
              bytes: b,
              updatedAt: d.updatedAt,
              fileSize: b.byteLength,
            });
          }
        }
        await refreshRecents();
      }
    },
    [refreshRecents],
  );

  const openSelected = useCallback((files: LocalFileSelection[]) => {
    if (!files.length) return Promise.resolve();
    const task = openQueue.current.then(async () => {
      setOpening(true);
      setOpenError(undefined);
      const parsed: OpenDocument[] = [];
      const rawBytes: Uint8Array[] = [];
      const unreadable: string[] = [];
      const unsupported: string[] = [];
      try {
        for (const file of files) {
          let loaded;
          try { loaded = await file.read(); }
          catch { unreadable.push(file.name); continue; }
          try {
            const doc = await openDocumentFromBytes(loaded.name, loaded.bytes, {
              nativeHandle: loaded.handle, nativePath: loaded.nativePath,
            });
            parsed.push(doc);
            rawBytes.push(loaded.bytes);
          } catch { unsupported.push(loaded.name); }
        }
        await addOpenedDocs(parsed, rawBytes);
        const errors: string[] = [];
        if (unreadable.length) errors.push(`‘${unreadable[0]}’${unreadable.length > 1 ? ` 외 ${unreadable.length - 1}개` : ''}를 읽지 못했습니다. 기기에 다운로드한 뒤 다시 열어 보세요.`);
        if (unsupported.length) errors.push(`‘${unsupported[0]}’${unsupported.length > 1 ? ` 외 ${unsupported.length - 1}개` : ''}의 형식이나 파일 상태를 확인해 주세요.`);
        if (errors.length) setOpenError(errors.join(' '));
        else notify('ok', `${parsed.length}개 문서를 열었습니다.`);
      } finally { setOpening(false); }
    });
    openQueue.current = task.catch(() => { setOpenError('문서를 여는 중 문제가 발생했습니다. 파일을 다시 선택해 주세요.'); });
    return openQueue.current;
  }, [addOpenedDocs, notify]);

  // Listen once for both a cold-start file and files sent by the OS while running.
  useEffect(() => {
    const controller = new AbortController();
    let unlisten: (() => void) | undefined;
    void subscribeNativeOpenFiles((paths) => { void openSelected(paths.map(selectNativeFile)); }, controller.signal)
      .then((fn) => { if (controller.signal.aborted) fn(); else unlisten = fn; }).catch(() => {});
    return () => { controller.abort(); unlisten?.(); };
  }, [openSelected]);

  const handleOpenFiles = useCallback(async () => {
    if (busy || opening || choosingFiles.current) return;
    choosingFiles.current = true;
    setOpening(true);
    setOpenError(undefined);
    try { await openSelected(await pickLocalFiles()); }
    catch { setOpenError('파일 선택기를 열지 못했습니다. 다시 시도해 주세요.'); }
    finally { choosingFiles.current = false; setOpening(false); }
  }, [busy, opening, openSelected]);

  const handleCreateSample = useCallback(
    async (kind: SampleTemplateKey) => {
      try {
        setBusy(true);
        const doc = await createSampleDocument(kind);
        const { bytes } = await serializeDocumentToBytes(doc);
        await addOpenedDocs([doc], [bytes]);
      } catch (err) {
        notify('error', (err as Error).message || '새 문서를 생성하지 못했습니다.');
      } finally {
        setBusy(false);
      }
    },
    [addOpenedDocs, notify],
  );

  const handleOpenRecent = useCallback(
    async (rec: StoredDocRecord) => {
      const existing = docs.find((d) => d.id === rec.id);
      if (existing) {
        setActiveId(existing.id);
        setSidebarOpen(false);
        return;
      }
      try {
        setBusy(true);
        const doc = await openDocumentFromBytes(rec.name, rec.bytes, {
          id: rec.id,
          forceFormat: rec.format,
        });
        await addOpenedDocs([doc]);
      } catch (err) {
        notify('error', (err as Error).message || '최근 문서를 불러오지 못했습니다.');
      } finally {
        setBusy(false);
      }
    },
    [docs, addOpenedDocs, notify],
  );

  const handleDeleteRecent = useCallback(
    async (id: string) => {
      await deleteWorkspaceDoc(id);
      await refreshRecents();
    },
    [refreshRecents],
  );

  const updateActivePayload = useCallback(
    (nextPayload: DocumentPayload) => {
      if (!activeId) return;
      setDocs((prev) =>
        prev.map((d) =>
          d.id === activeId
            ? {
                ...d, dirty: true, updatedAt: Date.now(),
                payload: d.payload.kind === 'pdf' && nextPayload.kind === 'pdf'
                  ? { kind: 'pdf', data: { ...nextPayload.data, savedPrintBytes: d.payload.data.savedPrintBytes } }
                  : nextPayload,
              }
            : d,
        ),
      );
    },
    [activeId],
  );

  const selectSpreadsheetSheet = useCallback((index: number) => {
    setDocs((prev) => prev.map((doc) => {
      if (doc.id !== activeId || doc.payload.kind !== 'spreadsheet') return doc;
      const { data } = doc.payload;
      if (!data.sheets[index] || data.activeSheetIndex === index) return doc;
      return { ...doc, payload: { kind: 'spreadsheet', data: { ...data, activeSheetIndex: index } } };
    }));
  }, [activeId]);

  const handleSave = useCallback(
    async (options?: { forceSaveAs?: boolean; targetFormat?: DocumentFormat }) => {
      if (!activeDoc) return;
      try {
        setBusy(true);
        const xlsxStrategy =
          activeDoc.payload.kind === 'spreadsheet' &&
          (options?.targetFormat ?? activeDoc.format) === 'xlsx'
            ? inspectXlsxSaveStrategy(activeDoc.payload.data)
            : null;
        const targetFmt = options?.targetFormat ?? activeDoc.format;
        const payload = activeDoc.payload;
        const unchangedOriginal = !activeDoc.dirty && targetFmt === activeDoc.format
          ? targetFmt === 'pptx' && payload.kind === 'presentation'
            ? payload.data.originalBytes
            : targetFmt === 'docx' && payload.kind === 'rich' && payload.data.originalFormat === 'docx'
              ? payload.data.originalBytes
              : undefined
          : undefined;
        const hasNativeTarget = Boolean(activeDoc.nativePath || activeDoc.nativeHandle);
        const protectOriginalDoc = Boolean(
          !options?.forceSaveAs &&
            !unchangedOriginal &&
            hasNativeTarget &&
            targetFmt === activeDoc.format &&
            (Boolean(xlsxStrategy?.lossy) ||
              (activeDoc.protectOriginalOverwrite &&
                (activeDoc.format === 'docx' ||
                  activeDoc.format === 'hwpx' ||
                  activeDoc.format === 'pptx'))),
        );

        const { bytes, actualFormat } = unchangedOriginal
          ? { bytes: unchangedOriginal, actualFormat: targetFmt }
          : await serializeDocumentToBytes(activeDoc, options?.targetFormat);
        const meta = getFormatMeta(actualFormat);
        const baseTargetName =
          actualFormat !== activeDoc.format
            ? replaceExtension(activeDoc.name, meta.saveExtension)
            : activeDoc.name;
        const targetName = protectOriginalDoc
          ? suggestEditedCopyName(baseTargetName)
          : baseTargetName;

        const { savedName, handle, nativePath } = await saveBytesToDisk(targetName, bytes, {
          handle:
            actualFormat === activeDoc.format && !protectOriginalDoc
              ? activeDoc.nativeHandle
              : undefined,
          nativePath:
            actualFormat === activeDoc.format && !protectOriginalDoc
              ? activeDoc.nativePath
              : undefined,
          forceSaveAs:
            options?.forceSaveAs || actualFormat !== activeDoc.format || protectOriginalDoc,
          mimeType: meta.mimeTypes[0],
        });

        await saveWorkspaceDoc({
          id: activeDoc.id,
          name: savedName,
          format: actualFormat,
          bytes,
          updatedAt: Date.now(),
          fileSize: bytes.byteLength,
        });
        await refreshRecents();

        const nextPreserved =
          !options?.targetFormat &&
          activeDoc.payload.kind === 'spreadsheet' &&
          actualFormat === 'xlsx'
            ? await inspectXlsxPreservedFeatures(bytes)
            : null;

        if (!options?.targetFormat) {
          setDocs((prev) =>
            prev.map((d) => {
              if (d.id !== activeDoc.id) return d;
              let nextPayload: DocumentPayload = d.payload;
              if (d.payload.kind === 'spreadsheet' && actualFormat === 'xlsx') {
                nextPayload = {
                  kind: 'spreadsheet',
                  data: {
                    ...d.payload.data,
                    originalBytes: new Uint8Array(bytes),
                    originalBaseline: createWorkbookBaseline(d.payload.data.sheets),
                    preservedFeatures: nextPreserved ?? [],
                  },
                };
              } else if (d.payload.kind === 'rich' && actualFormat === 'hwpx') {
                nextPayload = {
                  kind: 'rich',
                  data: {
                    ...d.payload.data,
                    originalFormat: 'hwpx',
                    originalBytes: new Uint8Array(bytes),
                    warnings:
                      d.payload.data.originalFormat === 'hwp' ? [] : d.payload.data.warnings,
                  },
                };
              } else if (d.payload.kind === 'rich' && actualFormat === 'docx') {
                nextPayload = {
                  kind: 'rich',
                  data: { ...d.payload.data, originalBytes: bytes },
                };
              } else if (d.payload.kind === 'presentation' && actualFormat === 'pptx') {
                nextPayload = {
                  kind: 'presentation',
                  data: { ...d.payload.data, originalBytes: bytes },
                };
              } else if (d.payload.kind === 'pdf' && actualFormat === 'pdf') {
                nextPayload = { kind: 'pdf', data: { ...d.payload.data, savedPrintBytes: bytes } };
              }
              return {
                ...d,
                name: savedName,
                format: actualFormat,
                payload: nextPayload,
                dirty: false,
                fileSize: bytes.byteLength,
                nativeHandle: handle ?? d.nativeHandle,
                nativePath: nativePath ?? d.nativePath,
                protectOriginalOverwrite: unchangedOriginal && (d.payload.kind === 'rich' || d.payload.kind === 'presentation')
                  ? Boolean((handle || nativePath || d.nativeHandle || d.nativePath) && d.payload.data.preservedFeatures?.length)
                  : protectOriginalDoc ? false : d.protectOriginalOverwrite,
              };
            }),
          );
        }
        if (nativePath) {
          const st = await statNativeFile(nativePath);
          if (st) mtimeByDocIdRef.current[activeDoc.id] = st.mtimeMs;
        }
        notify(
          'ok',
          protectOriginalDoc
            ? `${savedName} 별도 저장 완료 (원본 서식 보호를 위해 덮어쓰지 않음)`
            : `${savedName} 저장 완료`,
        );
      } catch (err) {
        if ((err as DOMException)?.name === 'AbortError') return;
        notify('error', (err as Error).message || '저장 중 오류가 발생했습니다.');
      } finally {
        setBusy(false);
      }
    },
    [activeDoc, notify, refreshRecents],
  );

  const handleConvert = useCallback(
    async (target: ConversionTarget) => {
      if (!activeDoc) return;
      if (!isProFeatureAllowed(entitlement, 'cross_format_convert')) {
        setProModalOpen(true);
        return;
      }
      try {
        setBusy(true);
        const pdfExtractedPages =
          activeDoc.payload.kind === 'pdf' && target !== 'pdf'
            ? await extractPdfPagesTextBrowser(activeDoc.payload.data.sourceBytes)
            : undefined;
        const { bytes, extension, mimeType } = await convertDocumentToTarget(activeDoc, target, {
          pdfExtractedPages,
        });
        const targetName = replaceExtension(activeDoc.name, extension);
        const { savedName } = await saveBytesToDisk(targetName, bytes, {
          forceSaveAs: true,
          mimeType,
        });
        notify('ok', `${savedName} 변환 완료`);
      } catch (err) {
        if ((err as DOMException)?.name === 'AbortError') return;
        notify('error', (err as Error).message || '문서 변환 중 오류가 발생했습니다.');
      } finally {
        setBusy(false);
      }
    },
    [activeDoc, entitlement, notify],
  );

  const closeDoc = (id: string) => {
    setDocs((prev) => {
      const next = prev.filter((d) => d.id !== id);
      if (activeId === id) {
        setActiveId(next.length > 0 ? next[next.length - 1].id : null);
      }
      return next;
    });
  };

  // Watch active native local file for external AI agent CLI/MCP modifications
  useEffect(() => {
    if (!isTauriRuntime() || !activeDoc?.nativePath) return;
    const docId = activeDoc.id;
    const filePath = activeDoc.nativePath;
    let cancelled = false;

    const checkStat = async () => {
      const info = await statNativeFile(filePath);
      if (cancelled || !info) return;
      const known = mtimeByDocIdRef.current[docId];
      if (known === undefined) {
        mtimeByDocIdRef.current[docId] = info.mtimeMs;
      } else if (info.mtimeMs > known) {
        setExternalChangedId(docId);
      }
    };

    void checkStat();
    const interval = setInterval(() => {
      if (document.visibilityState === 'visible') void checkStat();
    }, 2000);
    return () => {
      cancelled = true;
      clearInterval(interval);
    };
  }, [activeDoc?.id, activeDoc?.nativePath]);

  const reloadExternalActiveDoc = useCallback(async () => {
    if (!activeDoc?.nativePath) return;
    try {
      setBusy(true);
      const loaded = await readNativeFilePath(activeDoc.nativePath);
      const reopened = await openDocumentFromBytes(loaded.name, loaded.bytes, {
        id: activeDoc.id,
        nativePath: activeDoc.nativePath,
      });
      const diff = diffDocuments(activeDoc, reopened);
      const statInfo = await statNativeFile(activeDoc.nativePath);
      if (statInfo) {
        mtimeByDocIdRef.current[activeDoc.id] = statInfo.mtimeMs;
      }
      setDocs((prev) => prev.map((d) => (d.id === activeDoc.id ? reopened : d)));
      setExternalChangedId(null);
      notify(
        'ok',
        diff.changed
          ? `외부 변경사항 불러옴 (${diff.changes.length}곳 변경)`
          : '외부 파일과 동기화되었습니다.',
      );
    } catch (err) {
      notify('error', (err as Error).message || '외부 변경사항을 불러오지 못했습니다.');
    } finally {
      setBusy(false);
    }
  }, [activeDoc, notify]);

  // Debounced IndexedDB autosave for dirty documents so reloads never lose edits
  useEffect(() => {
    if (!activeDoc || !activeDoc.dirty) return;
    setAutosaveStatus('idle');
    const timer = setTimeout(() => {
      void (async () => {
        try {
          const { bytes, actualFormat } = await serializeDocumentToBytes(activeDoc);
          await saveWorkspaceDoc({
            id: activeDoc.id,
            name: activeDoc.name,
            format: actualFormat,
            bytes,
            updatedAt: Date.now(),
            fileSize: bytes.byteLength,
          });
          setAutosaveStatus('saved');
          void refreshRecents();
        } catch {
          // Non-fatal
        }
      })();
    }, 2500);
    return () => clearTimeout(timer);
  }, [activeDoc, refreshRecents]);

  // Expose live structured Agent Automation Bridge on window.__OPENDOCS_AGENT__
  useEffect(() => {
    const win = window as unknown as Record<string, unknown>;
    win.__OPENDOCS_AGENT__ = {
      version: '0.1.0',
      listTabs: () =>
        docs.map((d) => ({
          id: d.id,
          name: d.name,
          format: d.format,
          dirty: d.dirty,
          active: d.id === activeId,
        })),
      selectTab: (id: string) => setActiveId(id),
      openSample: (kind: SampleTemplateKey) => handleCreateSample(kind),
      inspect: () => (activeDoc ? inspectDocument(activeDoc) : null),
      read: (format: 'markdown' | 'json' | 'text' = 'markdown') =>
        activeDoc ? readDocumentSlice(activeDoc, { format }) : null,
      search: (query: string) => (activeDoc ? searchDocument(activeDoc, query) : []),
      validate: () => (activeDoc ? validateDocument(activeDoc) : null),
      applyOps: (ops: AgentPatchOp[]) => {
        if (!activeDoc) throw new Error('열린 문서가 없습니다.');
        const res = applyPatchOps(activeDoc, ops);
        setDocs((prev) => prev.map((d) => (d.id === activeDoc.id ? res.document : d)));
        notify('ok', `에이전트 패치 ${res.appliedCount}건 적용`);
        return { appliedCount: res.appliedCount, log: res.log };
      },
    };
    return () => {
      delete win.__OPENDOCS_AGENT__;
    };
  }, [docs, activeId, activeDoc, handleCreateSample, notify]);

  // Global keyboard shortcuts (Cmd/Ctrl + S, O, F, P)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (!(e.metaKey || e.ctrlKey)) return;
      const key = e.key.toLowerCase();
      if (key === 's') {
        e.preventDefault();
        void handleSave({ forceSaveAs: e.shiftKey });
      } else if (key === 'o') {
        e.preventDefault();
        void handleOpenFiles();
      } else if (key === 'f' && activeDoc) {
        e.preventDefault();
        setFindOpen(true);
      } else if (key === 'p' && activeDoc) {
        e.preventDefault();
        setPrintOpen(true);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleSave, handleOpenFiles, activeDoc]);

  // Drag & drop files anywhere
  const handleDrop = async (e: React.DragEvent) => {
    e.preventDefault();
    setDraggingOver(false);
    if (!e.dataTransfer.files?.length) return;
    try {
      setBusy(true);
      const dropped = await readDroppedFiles(e.dataTransfer.files);
      const parsed: OpenDocument[] = [];
      const rawBytes: Uint8Array[] = [];
      for (const f of dropped) {
        parsed.push(await openDocumentFromBytes(f.name, f.bytes));
        rawBytes.push(f.bytes);
      }
      await addOpenedDocs(parsed, rawBytes);
      notify('ok', `${parsed.length}개 문서를 불러왔습니다.`);
    } catch (err) {
      notify('error', (err as Error).message || '드롭한 파일을 열지 못했습니다.');
    } finally {
      setBusy(false);
    }
  };

  return (
    <div
      className="h-full h-[100dvh] flex flex-col bg-[var(--bg)] text-[var(--text-primary)] overflow-hidden"
      onDragOver={(e) => {
        e.preventDefault();
        setDraggingOver(true);
      }}
      onDragLeave={(e) => {
        if (e.currentTarget === e.target) setDraggingOver(false);
      }}
      onDrop={handleDrop}
    >
      {/* Top Application Bar */}
      <header className="min-h-12 h-[calc(3rem+env(safe-area-inset-top))] safe-top safe-x sm:px-3 border-b border-[var(--border)] bg-[var(--surface)] flex items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-1.5 min-w-0 flex-1">
          <button
            type="button"
            onClick={() => setSidebarOpen((v) => !v)}
            className="toolbar-icon-btn max-sm:w-11 max-sm:h-11"
            aria-expanded={sidebarOpen}
            aria-label="문서 목록 열기"
            title="문서 목록"
          >
            <Menu className="w-4 h-4" />
          </button>

          <button
            type="button"
            onClick={() => setActiveId(null)}
            className="inline-flex max-sm:min-h-11 max-sm:min-w-11 justify-center items-center gap-1.5 px-2 py-1 rounded-md hover:bg-[var(--surface-muted)] transition-colors shrink-0"
            aria-label="홈 화면"
            title="홈 화면"
          >
            <FileStack className="w-4 h-4 text-[var(--accent)]" />
            <span className={`text-sm font-semibold tracking-tight ${activeDoc ? 'hidden sm:inline' : ''}`}>
              OpenDocs
            </span>
          </button>

          {/* Desktop Tab Strip */}
          {docs.length > 0 && (
            <nav
              aria-label="열린 문서"
              className="hidden md:flex items-center gap-1 ml-2 overflow-x-auto flex-1 min-w-0"
            >
              {docs.map((doc) => {
                const isActive = doc.id === activeId;
                return (
                  <div
                    key={doc.id}
                    ref={(el) => {
                      if (isActive && el) {
                        el.scrollIntoView({ inline: 'nearest', block: 'nearest' });
                      }
                    }}
                    onClick={() => setActiveId(doc.id)}
                    className={`group flex items-center gap-1.5 h-8 pl-2.5 pr-1.5 rounded-md text-xs cursor-pointer border transition-colors shrink-0 max-w-[200px] ${
                      isActive
                        ? 'bg-[var(--surface-muted)] border-[var(--border)] text-[var(--text-primary)] font-medium'
                        : 'border-transparent text-[var(--text-secondary)] hover:bg-[var(--surface-muted)]/60'
                    }`}
                  >
                    <FormatBadge format={doc.format} compact />
                    <span className="truncate">{doc.name}</span>
                    {doc.dirty && (
                      <span
                        className="w-1.5 h-1.5 rounded-full bg-[var(--accent)] shrink-0"
                        title="저장되지 않은 변경사항"
                      />
                    )}
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        closeDoc(doc.id);
                      }}
                      className="p-0.5 rounded opacity-60 hover:opacity-100 hover:bg-black/10 dark:hover:bg-white/10"
                      aria-label={`${doc.name} 닫기`}
                    >
                      <X className="w-3 h-3" />
                    </button>
                  </div>
                );
              })}
            </nav>
          )}

          {/* Mobile Active Document Title */}
          {activeDoc && (
            <div className="flex md:hidden items-center gap-1.5 min-w-0 ml-1">
              <FormatBadge format={activeDoc.format} compact />
              <span className="text-xs font-medium truncate">{activeDoc.name}</span>
              {activeDoc.dirty && (
                <span className="w-1.5 h-1.5 rounded-full bg-[var(--accent)] shrink-0" />
              )}
            </div>
          )}
        </div>

        {/* Right Actions */}
        <div className="flex items-center gap-1.5 shrink-0">
          <div className={activeDoc ? '' : 'hidden sm:block'}>
            <button type="button" onClick={handleOpenFiles} disabled={busy || opening}
              className="toolbar-btn max-sm:min-h-11" aria-label="로컬 파일 열기" title="로컬 파일 열기 (Cmd/Ctrl+O)">
              <FolderOpen className="w-3.5 h-3.5" aria-hidden="true" />
              <span className="hidden sm:inline">열기</span>
            </button>
          </div>

          {activeDoc && (
            <>
              {autosaveStatus === 'saved' && activeDoc.dirty && (
                <span className="hidden xl:inline text-[11px] text-[var(--text-secondary)] mr-1">
                  임시 저장됨
                </span>
              )}
              <button
                type="button"
                data-testid="agent-drawer-toggle"
                onClick={() => setAgentOpen((v) => !v)}
                className={`toolbar-btn mobile-desktop-action ${agentOpen ? 'active' : ''}`}
                title="AI 에이전트 IR / JSON 패치 / MCP"
              >
                <Bot className="w-3.5 h-3.5" />
                <span className="hidden md:inline">에이전트</span>
              </button>
              <div className="hidden sm:block">
                <ConvertMenu doc={activeDoc} disabled={busy} onSelect={(t) => void handleConvert(t)} />
              </div>
              <button
                type="button"
                data-testid="print-modal-btn"
                onClick={() => setPrintOpen(true)}
                className="toolbar-icon-btn mobile-desktop-action"
                title="인쇄 미리보기 및 설정 (Cmd/Ctrl+P)"
                aria-label="인쇄 또는 PDF 저장"
              >
                <Printer className="w-4 h-4" />
              </button>
              <button
                type="button"
                onClick={() => void handleSave()}
                disabled={busy}
                className="inline-flex items-center gap-1.5 h-11 sm:h-7 px-2.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white hover:opacity-92 disabled:opacity-50"
                title="저장 (Cmd/Ctrl+S)"
              >
                <Save className="w-3.5 h-3.5" />
                <span>저장</span>
              </button>
              <button
                type="button"
                onClick={() => void handleSave({ forceSaveAs: true })}
                disabled={busy}
                className="toolbar-icon-btn mobile-desktop-action"
                title="다른 이름으로 저장 (Cmd/Ctrl+Shift+S)"
                aria-label="다른 이름으로 저장"
              >
                <SaveAll className="w-4 h-4" />
              </button>
            </>
          )}

          <button
            type="button"
            onClick={() => setDark((d) => !d)}
            className="toolbar-icon-btn disabled:opacity-50"
            title={dark ? '라이트 모드' : '다크 모드'}
            aria-label={dark ? '라이트 모드' : '다크 모드'}
          >
            {dark ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
          </button>
        </div>
      </header>

      {/* Main Content + Drawer */}
      <div className="flex-1 min-h-0 flex relative overflow-hidden">
        {/* Slide-over Workspace Sidebar */}
        {sidebarOpen && (
          <>
            <div
              className="fixed inset-0 z-30 bg-black/25 lg:hidden"
              onClick={() => setSidebarOpen(false)}
            />
            <aside className="fixed lg:static inset-y-0 left-0 z-40 w-72 max-w-[calc(100%-2rem)] safe-top safe-bottom border-r border-[var(--border)] bg-[var(--surface)] flex flex-col shrink-0 shadow-lg lg:shadow-none">
              <div className="h-12 px-3 border-b border-[var(--border)] flex items-center justify-between lg:hidden">
                <span className="text-sm font-semibold">워크스페이스</span>
                <button
                  type="button"
                  onClick={() => setSidebarOpen(false)}
                  className="toolbar-icon-btn"
                  aria-label="사이드바 닫기"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>

              <div className="p-2.5 border-b border-[var(--border)] flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => {
                    setActiveId(null);
                    setSidebarOpen(false);
                  }}
                  className="toolbar-btn flex-1 justify-center"
                >
                  <Home className="w-3.5 h-3.5" />
                  <span>홈</span>
                </button>
                <button
                  type="button"
                  onClick={handleOpenFiles}
                  className="toolbar-btn flex-1 justify-center"
                >
                  <FolderOpen className="w-3.5 h-3.5" />
                  <span>열기</span>
                </button>
              </div>
              {activeDoc && (
                <div className="sm:hidden flex items-center gap-2 p-2.5 border-b border-[var(--border)]">
                  <ConvertMenu doc={activeDoc} disabled={busy || opening} onSelect={(target) => {
                    setSidebarOpen(false);
                    void handleConvert(target);
                  }} />
                  <button type="button" className="toolbar-btn" onClick={() => { setSidebarOpen(false); setAgentOpen(true); }}>
                    <Bot className="w-4 h-4" aria-hidden="true" /> 에이전트
                  </button>
                </div>
              )}

              <div className="flex-1 overflow-y-auto p-2.5 space-y-5">
                <div>
                  <div className="text-[11px] font-semibold uppercase tracking-wider text-[var(--text-secondary)] px-1.5 mb-1.5">
                    열린 문서 ({docs.length})
                  </div>
                  {docs.length === 0 ? (
                    <p className="text-xs text-[var(--text-secondary)] px-1.5">
                      열려 있는 문서가 없습니다.
                    </p>
                  ) : (
                    <div className="space-y-0.5">
                      {docs.map((doc) => (
                        <div
                          key={doc.id}
                          onClick={() => {
                            setActiveId(doc.id);
                            setSidebarOpen(false);
                          }}
                          className={`flex items-center justify-between gap-2 px-2 py-1.5 rounded-md text-xs cursor-pointer ${
                            doc.id === activeId
                              ? 'bg-[var(--accent-soft)] text-[var(--accent)] font-medium'
                              : 'hover:bg-[var(--surface-muted)]'
                          }`}
                        >
                          <div className="flex items-center gap-2 min-w-0">
                            <FormatBadge format={doc.format} compact />
                            <span className="truncate">{doc.name}</span>
                          </div>
                          <button
                            type="button"
                            onClick={(e) => {
                              e.stopPropagation();
                              closeDoc(doc.id);
                            }}
                            className="p-0.5 opacity-60 hover:opacity-100"
                            aria-label="닫기"
                          >
                            <X className="w-3 h-3" />
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                </div>

                <div>
                  <div className="text-[11px] font-semibold uppercase tracking-wider text-[var(--text-secondary)] px-1.5 mb-1.5">
                    빠른 새 문서
                  </div>
                  <div className="grid grid-cols-2 gap-1">
                    {(
                      [
                        ['docx', 'Word'],
                        ['hwpx', '한글'],
                        ['xlsx', '시트'],
                        ['pptx', '슬라이드'],
                        ['pdf', 'PDF'],
                        ['markdown', 'Markdown'],
                      ] as Array<[SampleTemplateKey, string]>
                    ).map(([kind, label]) => (
                      <button
                        key={kind}
                        type="button"
                        onClick={() => void handleCreateSample(kind)}
                        className="flex items-center gap-1.5 px-2 py-1.5 rounded-md border border-[var(--border)] text-xs hover:bg-[var(--surface-muted)] text-left"
                      >
                        <Plus className="w-3 h-3 text-[var(--text-secondary)]" />
                        <span>{label}</span>
                      </button>
                    ))}
                  </div>
                </div>

                {recentDocs.length > 0 && (
                  <div>
                    <div className="text-[11px] font-semibold uppercase tracking-wider text-[var(--text-secondary)] px-1.5 mb-1.5">
                      최근 저장됨
                    </div>
                    <div className="space-y-0.5">
                      {recentDocs.slice(0, 8).map((rec) => (
                        <button
                          key={rec.id}
                          type="button"
                          onClick={() => void handleOpenRecent(rec)}
                          className="w-full flex items-center gap-2 px-2 py-1.5 rounded-md text-xs hover:bg-[var(--surface-muted)] text-left"
                        >
                          <FormatBadge format={rec.format} compact />
                          <span className="truncate">{rec.name}</span>
                        </button>
                      ))}
                    </div>
                  </div>
                )}
              </div>
              <div className="p-2.5 border-t border-[var(--border)] space-y-1 shrink-0">
                {entitlement.edition !== 'open-source' && (
                  <button
                    type="button"
                    data-testid="mobile-pro-open-btn"
                    onClick={() => setProModalOpen(true)}
                    className="w-full flex items-center justify-between gap-2 px-2 py-1.5 rounded-md text-[11px] font-medium text-[var(--accent)] hover:bg-[var(--accent-soft)]"
                  >
                    <span className="flex items-center gap-2">
                      <Sparkles className="w-3.5 h-3.5" />
                      <span>OpenDocs Pro (무광고)</span>
                    </span>
                    <span className="text-[10px]">
                      {entitlement.isUnlocked ? '활성' : '잠금 해제'}
                    </span>
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setLicenseOpen(true)}
                  className="w-full flex items-center gap-2 px-2 py-1.5 rounded-md text-[11px] text-[var(--text-secondary)] hover:bg-[var(--surface-muted)]"
                >
                  <Scale className="w-3.5 h-3.5" />
                  <span>오픈소스 라이선스 고지</span>
                </button>
              </div>
            </aside>
          </>
        )}

        {/* Active Editor Surface or Welcome Screen */}
        <main className="flex-1 min-w-0 min-h-0 flex flex-col overflow-hidden">
          {activeDoc && externalChangedId === activeDoc.id && (
            <div className="flex items-center justify-between gap-3 px-4 py-2 text-xs bg-amber-50 dark:bg-amber-950/40 border-b border-amber-300 dark:border-amber-800 text-amber-950 dark:text-amber-200 shrink-0">
              <span>외부(AI 에이전트 CLI/MCP 등)에서 이 파일이 수정되었습니다.</span>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => void reloadExternalActiveDoc()}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-amber-600 text-white font-medium hover:bg-amber-700"
                >
                  <RefreshCw className="w-3 h-3" /> 변경 불러오기
                </button>
                <button
                  type="button"
                  onClick={() => setExternalChangedId(null)}
                  className="px-2 py-1 rounded hover:bg-black/5"
                >
                  무시
                </button>
              </div>
            </div>
          )}
          {openError && activeDoc && (
            <div role="alert" className="flex shrink-0 items-center gap-2 border-b border-rose-300 dark:border-rose-800 bg-rose-50 dark:bg-rose-950 text-rose-900 dark:text-rose-100 px-3 py-1">
              <AlertTriangle className="w-4 h-4 shrink-0" aria-hidden="true" />
              <p className="flex-1 min-w-0 break-words text-sm">{openError}</p>
              <button type="button" className="size-11 shrink-0 grid place-items-center" aria-label="파일 열기 오류 닫기" onClick={() => setOpenError(undefined)}><X className="w-4 h-4" /></button>
            </div>
          )}
          {!activeDoc ? (
            <WelcomeView
              recentDocs={recentDocs}
              picking={opening}
              busy={busy}
              openError={openError}
              onPickFiles={() => void handleOpenFiles()}
              onCreateSample={(kind) => void handleCreateSample(kind)}
              onOpenRecent={(rec) => void handleOpenRecent(rec)}
              onDeleteRecent={(id) => void handleDeleteRecent(id)}
            />
          ) : (
            <Suspense
              fallback={(
                <div className="flex flex-1 items-center justify-center gap-2 text-xs text-[var(--text-secondary)]">
                  <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                  <span>편집기 불러오는 중…</span>
                </div>
              )}
            >
              {activeDoc.payload.kind === 'text' ? (
                <TextEditor
                  format={activeDoc.format}
                  model={activeDoc.payload.data}
                  dark={dark}
                  onChange={(data) => updateActivePayload({ kind: 'text', data })}
                  findOpen={findOpen}
                  onFindOpenChange={setFindOpen}
                />
              ) : activeDoc.payload.kind === 'rich' ? (
                <RichDocEditor
                  docId={activeDoc.id}
                  format={activeDoc.format}
                  model={activeDoc.payload.data}
                  dirty={activeDoc.dirty}
                  protectOriginal={activeDoc.protectOriginalOverwrite}
                  onChange={(data) => updateActivePayload({ kind: 'rich', data })}
                  onExportFormat={(target) => void handleSave({ targetFormat: target })}
                  findOpen={findOpen}
                  onFindOpenChange={setFindOpen}
                />
              ) : activeDoc.payload.kind === 'spreadsheet' ? (
                <SpreadsheetEditor
                  docId={activeDoc.id}
                  format={activeDoc.format}
                  dirty={activeDoc.dirty}
                  model={activeDoc.payload.data}
                  onChange={(data) => updateActivePayload({ kind: 'spreadsheet', data })}
                  onSelectSheet={selectSpreadsheetSheet}
                  onExportFormat={(target) => void handleSave({ targetFormat: target })}
                  findOpen={findOpen}
                  onFindOpenChange={setFindOpen}
                />
              ) : activeDoc.payload.kind === 'presentation' ? (
                <PresentationEditor
                  docId={activeDoc.id}
                  model={activeDoc.payload.data}
                  dirty={activeDoc.dirty}
                  protectOriginal={activeDoc.protectOriginalOverwrite}
                  onChange={(data) => updateActivePayload({ kind: 'presentation', data })}
                  findOpen={findOpen}
                  onFindOpenChange={setFindOpen}
                />
              ) : (
                <PdfEditor
                  docId={activeDoc.id}
                  docName={activeDoc.name}
                  model={activeDoc.payload.data}
                  onChange={(data) => updateActivePayload({ kind: 'pdf', data })}
                  findOpen={findOpen}
                  onFindOpenChange={setFindOpen}
                />
              )}
            </Suspense>
          )}
        </main>
      </div>

      {/* Mobile Bottom Quick-Action Bar */}
      {activeDoc && (
        <nav
          data-testid="mobile-bottom-bar"
          aria-label="모바일 빠른 도구"
          className="flex sm:hidden items-center justify-around border-t border-[var(--border)] bg-[var(--surface)] safe-bottom safe-x shrink-0"
        >
          <button
            type="button"
            onClick={() => setFindOpen((v) => !v)}
            aria-pressed={findOpen}
            className={`mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] ${
              findOpen ? 'text-[var(--accent)] font-semibold' : 'text-[var(--text-secondary)]'
            }`}
            title="문서 내 검색"
          >
            <Search className="w-4 h-4" />
            <span>검색</span>
          </button>
          <button
            type="button"
            onClick={() => setPrintOpen(true)}
            className="mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] text-[var(--text-secondary)]"
            title="인쇄 및 PDF 저장"
          >
            <Printer className="w-4 h-4" />
            <span>인쇄/PDF</span>
          </button>
          <button
            type="button"
            onClick={() => void handleSave({ forceSaveAs: true })}
            disabled={busy}
            className="mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] text-[var(--text-secondary)] disabled:opacity-40"
            title="다른 이름으로 저장"
          >
            <SaveAll className="w-4 h-4" />
            <span>다른 이름</span>
          </button>
          <button
            type="button"
            onClick={() => setSidebarOpen((v) => !v)}
            className="mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] text-[var(--text-secondary)]"
            title="문서 목록 및 추가 도구"
            aria-expanded={sidebarOpen}
          >
            <Menu className="w-4 h-4" />
            <span>더 보기</span>
          </button>
        </nav>
      )}

      {/* Agent Inspector & Patch Drawer */}
      {activeDoc && (
        <AgentDrawer
          open={agentOpen}
          doc={activeDoc}
          onClose={() => setAgentOpen(false)}
          onApplyDocument={(nextDoc, summary) => {
            setDocs((prev) => prev.map((d) => (d.id === activeDoc.id ? nextDoc : d)));
            notify('ok', summary);
          }}
        />
      )}

      {/* Print Preview & Settings Modal */}
      {activeDoc && (
        <PrintModal
          open={printOpen}
          doc={activeDoc}
          onClose={() => setPrintOpen(false)}
        />
      )}

      {/* Third-Party Open Source Licenses Modal */}
      {licenseOpen && (
        <div
          role="dialog"
          aria-label="오픈소스 라이선스 고지"
          className="fixed inset-0 z-50 bg-black/35 flex items-center justify-center p-4"
          onClick={() => setLicenseOpen(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-lg rounded-lg border border-[var(--border)] bg-[var(--surface)] shadow-xl p-5 space-y-3"
          >
            <div className="flex items-center justify-between">
              <h2 className="text-sm font-semibold">오픈소스 라이선스 고지</h2>
              <button
                type="button"
                onClick={() => setLicenseOpen(false)}
                className="toolbar-icon-btn"
                aria-label="닫기"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <p className="text-xs text-[var(--text-secondary)] leading-relaxed">
              OpenDocs는 허용적 오픈소스 라이선스(MIT, Apache-2.0, ISC, Zlib) 패키지들로 구성되어
              있으며 강한 카피레프트(GPL/AGPL) 의존성을 포함하지 않습니다. 전체 목록은 저장소 루트의{' '}
              <code className="font-mono">THIRD-PARTY-LICENSES.md</code>에서 확인할 수 있습니다.
            </p>
            <ul className="text-xs text-[var(--text-primary)] space-y-1 font-mono bg-[var(--surface-muted)] p-3 rounded-md border border-[var(--border)] max-h-56 overflow-y-auto">
              <li>React, TipTap, CodeMirror 6, marked — MIT</li>
              <li>@rhwp/core — MIT (HWP/HWPX 원본 양식)</li>
              <li>@silurus/ooxml — MIT (DOCX/XLSX/PPTX 원본 양식)</li>
              <li>docx, exceljs, pptxgenjs, pdf-lib, @pdf-lib/fontkit — MIT</li>
              <li>pdfjs-dist, cfb — Apache-2.0</li>
              <li>jszip — MIT (dual MIT / GPL-3.0)</li>
              <li>pako — MIT / Zlib</li>
              <li>lucide-react — ISC</li>
              <li>Tauri v2 & plugins — MIT / Apache-2.0</li>
            </ul>
          </div>
        </div>
      )}

      {/* Drag Overlay */}
      {draggingOver && (
        <div className="fixed inset-0 z-50 bg-blue-950/35 backdrop-blur-[1px] flex items-center justify-center p-6 pointer-events-none">
          <div className="px-6 py-5 rounded-xl bg-[var(--surface)] border-2 border-dashed border-[var(--accent)] shadow-lg text-center">
            <p className="text-base font-semibold text-[var(--text-primary)]">
              문서를 놓아서 바로 열기
            </p>
            <p className="mt-1 text-xs text-[var(--text-secondary)]">
              DOCX · HWPX · HWP · XLSX · CSV · PPTX · PDF · Markdown · 코드
            </p>
          </div>
        </div>
      )}

      {/* Mobile Store Pro Unlock Modal (hidden in open-source builds) */}
      {proModalOpen && entitlement.edition !== 'open-source' && (
        <div
          role="dialog"
          data-testid="mobile-pro-modal"
          aria-label="OpenDocs Pro 무광고 업그레이드"
          className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4"
          onClick={() => setProModalOpen(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-sm rounded-lg border border-[var(--border)] bg-[var(--surface)] shadow-xl p-5 space-y-4"
          >
            <div className="flex items-center justify-between">
              <div className="flex items-center gap-2">
                <Sparkles className="w-4 h-4 text-[var(--accent)]" />
                <h2 className="text-sm font-semibold">OpenDocs Pro (무광고 · 1회 구매)</h2>
              </div>
              <button
                type="button"
                onClick={() => setProModalOpen(false)}
                className="toolbar-icon-btn"
                aria-label="닫기"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <p className="text-xs text-[var(--text-secondary)] leading-relaxed">
              OpenDocs는 광고와 추적 없이 완전 오프라인으로 동작합니다. 일회성 Pro 잠금 해제로
              교차 포맷 변환, PDF 서명/페이지 추출, 일괄 도구를 영구 이용할 수 있습니다.
            </p>
            <div className="flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={async () => {
                  const res = await restoreMobilePro();
                  setEntitlement(res.state);
                  if (res.message) notify(res.state.isUnlocked ? 'ok' : 'error', res.message);
                }}
                className="toolbar-btn"
              >
                구매 복원
              </button>
              <button
                type="button"
                disabled={entitlement.isUnlocked}
                onClick={async () => {
                  const res = await purchaseMobilePro();
                  setEntitlement(res.state);
                  if (res.message) notify(res.state.isUnlocked ? 'ok' : 'error', res.message);
                  if (res.state.isUnlocked) setProModalOpen(false);
                }}
                className="px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white disabled:opacity-50"
              >
                {entitlement.isUnlocked ? 'Pro 활성화됨' : 'Pro 잠금 해제'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Toast Notification */}
      {toast && (
        <div
          role="status"
          className={`fixed right-4 z-50 flex items-center gap-2 px-3.5 py-2.5 rounded-lg border shadow-md text-xs font-medium ${
            activeDoc ? 'bottom-16 sm:bottom-4' : 'bottom-4'
          } ${
            toast.type === 'ok'
              ? 'bg-[var(--surface)] border-[var(--border)] text-[var(--text-primary)]'
              : 'bg-rose-50 dark:bg-rose-950 border-rose-300 dark:border-rose-800 text-rose-800 dark:text-rose-200'
          }`}
        >
          {toast.type === 'ok' ? (
            <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
          ) : (
            <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0" />
          )}
          <span>{toast.message}</span>
        </div>
      )}
    </div>
  );
}
export default App;
