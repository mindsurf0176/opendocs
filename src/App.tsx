import { flushSync } from 'react-dom';
import { jumpTo } from './platform/documentJump';
import { isAppleScanAvailable, pickPhotoPdf } from './platform/photoOcr';
import { lazy, Suspense, useCallback, useEffect, useRef, useState } from 'react';
import {
  ClipboardCheck,
  FolderOpen,
  Save,
  SaveAll,
  Plus,
  X,
  Menu,
  Sun,
  Moon,
  FileStack,
  Type,
  FileOutput,
  Columns2,
  LockKeyhole,
  ScanText,
  LockKeyholeOpen,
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
  Layers,
  Eye,
} from 'lucide-react';
import type { DocumentFormat, DocumentPayload, OpenDocument } from './types/document';
import type { SampleTemplateKey } from './formats';
import type { ConversionTarget } from './formats/convert';
import { restoreLocalFonts } from './platform/localFonts';
import { getFormatMeta, getExtension, replaceExtension, suggestEditedCopyName } from './formats/registry';
import {
  isIosTauriRuntime,
  updateIosOriginal,
  isTauriRuntime,
  pickLocalFiles,
  selectNativeFile,
  type LocalFileSelection,
  readDroppedFiles,
  readCurrentFile,
  readSavedFileBack,
  saveBytesToDisk,
  statNativeFile,
  subscribeNativeOpenFiles,
} from './platform/fileSystem';
import type { RecentDoc } from './platform/storage';
import { useSaveComparison, SaveComparisonPanel } from './components/SaveComparison';
import {
  clearMacRecentDocuments,
  macNativeAvailable,
  noteMacRecentDocument,
  quickLookPreviewOnMac,
  subscribeMacNativeEvents,
  syncMacRecentMenu,
  takePendingMacServiceActions,
  type MacServiceAction,
} from './platform/macNative';
import type { BatchInputItem, BatchOperation } from './platform/batchProcessor';
import { useWorkspace } from './hooks/useWorkspace';
import { useVirtualKeyboard } from './hooks/mobileViewport';
import { useProAccess } from './hooks/useProAccess';
import { t } from './i18n';
import { useLocale } from './hooks/useLocale';
import { FormatBadge } from './components/FormatBadge';
import { WelcomeView } from './components/WelcomeView';
import { useOutputPin } from './hooks/useOutputPin';
import { supportsOriginalApp, type ApplicationOutput } from './platform/originalRender';
import { LicenseModal, ProModal } from './components/AppModals';
import type { AgentPatchOp } from './agent/engine';

// Keep the automation bridge synchronous once a document is live. Loading the
// format, agent and font modules together leaves the Home screen independent.
let agent: typeof import('./agent/engine');
async function documentTools() {
  const [formats, engine] = await Promise.all([import('./formats'), import('./agent/engine'), restoreLocalFonts()]);
  agent = engine;
  return formats;
}

const AgentDrawer = lazy(() => import('./components/AgentDrawer').then(m => ({ default: m.AgentDrawer })));
const ConvertMenu = lazy(() => import('./components/ConvertMenu').then(m => ({ default: m.ConvertMenu })));
const OutputPane = lazy(() => import('./components/OutputPane').then(m => ({ default: m.OutputPane })));
const PrintModal = lazy(() => import('./components/PrintModal').then(m => ({ default: m.PrintModal })));
const DocumentFonts = lazy(() => import('./components/DocumentFonts').then(m => ({ default: m.DocumentFonts })));
const ConflictDialog = lazy(() => import('./components/ConflictDialog'));
const SubmissionCheck = lazy(() => import('./components/SubmissionCheck').then(m => ({ default: m.SubmissionCheck })));
const PreciseEditor = lazy(() => import('./components/PreciseEditor').then(m => ({ default: m.PreciseEditor })));
const BatchModal = lazy(() => import('./components/BatchModal').then(m => ({ default: m.BatchModal })));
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
  useLocale();
  const [docs, setDocs] = useState<OpenDocument[]>([]);
  const [activeId, setActiveId] = useState<string | null>(null);
  const saving = useRef(false);
  const workspace = useWorkspace(docs, activeId, saving);
  const { rememberSource, compareSaved, comparison, dismissComparison } = useSaveComparison(docs);
  const { record, flush, adoptDraft, live } = workspace;
  const recentDocs = workspace.prefs.hidden ? [] : workspace.recentDocs;
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [sidebarSide, setSidebarSide] = useState<'left' | 'right'>('left');
  const [dark, setDark] = useState(() => {
    try { return localStorage.getItem('opendocs.dark') === 'true'; } catch { return false; }
  });
  const [draggingOver, setDraggingOver] = useState(false);
  const [toast, setToast] = useState<ToastState | null>(null);
  const [copyRequest,setCopyRequest] = useState<{id:string;reason:string}>();
  const discard = useRef<HTMLDialogElement>(null);
  const [closing, setClosing] = useState<OpenDocument>();
  const ios = isIosTauriRuntime();
  const iosSources = useRef(new Map<string, { name: string; bytes: Uint8Array }>());
  const saveChoice = useRef<HTMLDialogElement>(null);
  // If a keystroke races an overwrite, keep the pending command history based
  // on its own original bytes but check the next write against the saved file.
  const diskSources = useRef(new Map<string, Uint8Array>());
  useEffect(() => {
    const activeIds = new Set(docs.map((d) => d.id));
    for (const id of iosSources.current.keys()) {
      if (!activeIds.has(id)) iosSources.current.delete(id);
    }
    for (const id of diskSources.current.keys()) {
      if (!activeIds.has(id)) diskSources.current.delete(id);
    }
  }, [docs]);
  const [conflict, setConflict] = useState<{ doc: OpenDocument; selected?: Uint8Array }>();
  const [busy, setBusy] = useState(false);
  const [opening, setOpening] = useState(false);
  const [openError, setOpenError] = useState<string>();
  const choosingFiles = useRef(false);
  const openEpoch = useRef(0);
  const openQueue = useRef(Promise.resolve());
  const [findOpen, setFindOpen] = useState(false);
  const [agentOpen, setAgentOpen] = useState(false);
  const [printOpen, setPrintOpen] = useState<boolean | 'application' | 'compare' | 'pair'>(false);
  const [batchState, setBatchState] = useState<{ open: boolean; operation: BatchOperation; files: BatchInputItem[] }>({
    open: false,
    operation: 'convert-pdf',
    files: [],
  });
  const [precise, setPrecise] = useState<{ doc: OpenDocument; output?: ApplicationOutput; page?: number }>();
  const [checkingDocId, setCheckingDocId] = useState<string | null>(null);
  const keyboard = useVirtualKeyboard();
  const [toolbarExpanded, setToolbarExpanded] = useState(false);
  useEffect(() => {
    if (!keyboard.open) {
      setToolbarExpanded(false);
      delete document.documentElement.dataset.toolbarExpanded;
    } else if (toolbarExpanded) {
      document.documentElement.dataset.toolbarExpanded = 'true';
    } else {
      delete document.documentElement.dataset.toolbarExpanded;
    }
  }, [keyboard.open, toolbarExpanded]);
  const [scanDoc, setScanDoc] = useState<string>();
  const [fontOpen, setFontOpen] = useState(false);
  useEffect(() => {
    const show = () => setFontOpen(true);
    window.addEventListener('opendocs:fonts', show);
    return () => window.removeEventListener('opendocs:fonts', show);
  }, []);
  const [licenseOpen, setLicenseOpen] = useState(false);
  const [externalChangedId, setExternalChangedId] = useState<string | null>(null);
  const mtimeByDocIdRef = useRef<Record<string, number>>({});

  const activeDoc = docs.find((d) => d.id === activeId) ?? null;
  useEffect(() => { setFindOpen(false); }, [activeDoc?.id]);
  const { entitlement, billing, proModalOpen, openPro, closePro, requestFeature } = useProAccess(activeDoc);
  const iosSource = activeDoc && iosSources.current.get(activeDoc.id);
  const autosaveStatus = activeDoc ? workspace.status.get(activeDoc) : undefined;
  const failedDraft = activeDoc?.dirty && autosaveStatus === 'failed' ? activeDoc :
    docs.find(d => d.dirty && workspace.status.get(d) === 'failed');
  const proof = useOutputPin(activeDoc, docs);
  const authoritative = proof.pin && proof.pin.output.origin !== 'reference';
  const canUseOriginalApp = activeDoc && supportsOriginalApp(activeDoc);
  // A new revision, bridge edit, reload or tab change invalidates this session.
  useEffect(() => {
    if (precise && (precise.doc !== activeDoc || (precise.output && precise.output !== proof.current)))
      setPrecise(undefined);
  }, [precise, activeDoc, proof.current]);
  const compareEdits = activeDoc?.dirty && (canUseOriginalApp || activeDoc.format === 'pdf');
  const lockAvailable = activeDoc?.payload.kind !== 'text' && activeDoc?.payload.data.layoutLocked !== undefined;
  const layoutLocked = activeDoc?.payload.kind !== 'text' && !!activeDoc?.payload.data.layoutLocked;
  const toggleLayoutLock = () => {
    if (!activeDoc) return;
    setToast(null);
    setDocs(list=>list.map(d=>{
      if (d.id !== activeDoc.id) return d;
      const p=d.payload;
      switch(p.kind){
        case 'rich': return {...d,payload:{kind:p.kind,data:{...p.data,layoutLocked:!layoutLocked,formMode:false}}};
        case 'spreadsheet': return {...d,payload:{kind:p.kind,data:{...p.data,layoutLocked:!layoutLocked}}};
        case 'presentation': return {...d,payload:{kind:p.kind,data:{...p.data,layoutLocked:!layoutLocked}}};
        case 'pdf': return {...d,payload:{kind:p.kind,data:{...p.data,layoutLocked:!layoutLocked}}};
        default: return d;
      }
    }));
  };
  const bridgeDoc = useRef(activeDoc);
  bridgeDoc.current = activeDoc;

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
    try { localStorage.setItem('opendocs.dark', String(dark)); } catch { /* This session only. */ }
  }, [dark]);

  const addOpenedDocs = useCallback(
    async (opened: OpenDocument[], rawBytesList?: Uint8Array[]) => {
      if (opened.length === 0) return;
      opened.forEach((doc, index) => {
        const bytes = rawBytesList?.[index];
        if (bytes) {
          rememberSource(doc, bytes);
          if (doc.nativePath || doc.nativeHandle) diskSources.current.set(doc.id, bytes);
        }
        if (doc.nativePath) void noteMacRecentDocument(doc.nativePath);
      });
      setDocs((prev) => {
        const byId = new Map(prev.map((d) => [d.id, d]));
        for (const doc of opened) byId.set(doc.id, doc);
        return Array.from(byId.values());
      });
      setActiveId(opened[opened.length - 1].id);
      setSidebarOpen(false);

      if (rawBytesList) {
        await Promise.all(opened.map(async (d, i) => {
          const b = rawBytesList[i];
          if (b) {
            await record(d, {
              id: d.id,
              name: d.name,
              format: d.format,
              bytes: b,
              updatedAt: d.updatedAt,
              fileSize: b.byteLength,
            }, 'open');
          }
        }));
      }
    },
    [record, rememberSource],
  );

  const openPhoto = async () => {
    if (choosingFiles.current || opening || busy) return;
    ++openEpoch.current;
    choosingFiles.current = true;
    setOpenError(undefined);
    setOpening(true);
    try {
      const photo = await pickPhotoPdf();
      if (!photo) return;
      const doc = await (await documentTools()).openDocumentFromBytes(photo.name, photo.bytes);
      setScanDoc(doc.id);
      await addOpenedDocs([doc], [photo.bytes]);
    } catch (error) {
      setOpenError((error as Error).message || t('사진을 열 수 없습니다.', 'Unable to open the photo.'));
    } finally { choosingFiles.current = false; setOpening(false); }
  };

  const openSelected = useCallback((files: LocalFileSelection[]) => {
    if (!files.length) return Promise.resolve();
    ++openEpoch.current;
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
            const doc = await (await documentTools()).openDocumentFromBytes(loaded.name, loaded.bytes, {
              nativeHandle: loaded.handle, nativePath: loaded.nativePath,
            });
            if (isIosTauriRuntime() && loaded.name === doc.name && doc.format !== 'xls' &&
                loaded.bytes.length <= 64 * 1024 * 1024 &&
                getFormatMeta(doc.format).saveExtension === getExtension(doc.name)) {
              iosSources.current.set(doc.id, { name: loaded.name, bytes: loaded.bytes });
            }
            parsed.push(doc);
            rawBytes.push(loaded.bytes);
          } catch { unsupported.push(loaded.name); }
        }
        await addOpenedDocs(parsed, rawBytes);
        const errors: string[] = [];
        if (unreadable.length) errors.push(t(`‘${unreadable[0]}’${unreadable.length > 1 ? ` 외 ${unreadable.length - 1}개` : ''}를 읽지 못했습니다. 기기에 다운로드한 뒤 다시 열어 보세요.`, `Could not read “${unreadable[0]}”${unreadable.length > 1 ? ` and ${unreadable.length - 1} more` : ""}. Download to this device and try again.`));
        if (unsupported.length) errors.push(t(`‘${unsupported[0]}’${unsupported.length > 1 ? ` 외 ${unsupported.length - 1}개` : ''}의 형식이나 파일 상태를 확인해 주세요.`, `Check the file type and contents of “${unsupported[0]}”${unsupported.length > 1 ? ` and ${unsupported.length - 1} more` : ""}.`));
        if (errors.length) setOpenError(errors.join(' '));
        else notify('ok', t(`${parsed.length}개 문서를 열었습니다.`, `Documents opened: ${parsed.length}`));
      } finally { setOpening(false); }
    });
    openQueue.current = task.catch(() => { setOpenError(t('문서를 여는 중 문제가 발생했습니다. 파일을 다시 선택해 주세요.', "Unable to open the document. Select it again.")); });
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
    catch { setOpenError(t('파일 선택기를 열지 못했습니다. 다시 시도해 주세요.', "Could not open the file picker. Try again.")); }
    finally { choosingFiles.current = false; setOpening(false); }
  }, [busy, opening, openSelected]);

  const handleCreateSample = useCallback(
    async (kind: SampleTemplateKey) => {
      try {
        setBusy(true);
        const doc = await (await documentTools()).createSampleDocument(kind);
        const { bytes } = await (await documentTools()).serializeDocumentToBytes(doc);
        await addOpenedDocs([doc], [bytes]);
      } catch (err) {
        notify('error', (err as Error).message || t('새 문서를 생성하지 못했습니다.', "Could not create a document."));
      } finally {
        setBusy(false);
      }
    },
    [addOpenedDocs, notify],
  );

  const pendingTabs = docs.length || workspace.prefs.hidden || workspace.prefs.resume === false ? [] :
    workspace.tabs.previous.ids.flatMap(id => recentDocs.filter(row => row.id === id));
  const recoverTabs = async (items: RecentDoc[], version?: number, selected?: string) => {
    if (opening || busy || !items.length) return;
    const epoch = ++openEpoch.current;
    setBusy(true);
    try {
      const [{ recoverDocument }] = await Promise.all([import('./platform/recovery'), documentTools()]);
      const recovered: Awaited<ReturnType<typeof recoverDocument>>[] = [];
      let failed = 0;
      for (const item of items) {
        if (epoch !== openEpoch.current) return;
        try { recovered.push(await recoverDocument(item, version)); }
        catch { failed++; }
      }
      if (epoch !== openEpoch.current) return;
      const opened: OpenDocument[] = [];
      for (const rec of recovered) {
        const { doc, source } = rec;
        if (live.current.some(d => d.id === doc.id)) continue;
        workspace.tabs.prepare(doc);
        adoptDraft(doc, source, rec.version);
        rememberSource(doc, source);
        // A device copy conveys no native path, file handle or iOS overwrite grant.
        iosSources.current.delete(doc.id);
        opened.push(doc);
      }
      if (opened.length) {
        void addOpenedDocs(opened);
        if (selected && opened.some(d => d.id === selected)) setActiveId(selected);
      }
      if (failed) notify('error', t(`문서 ${failed}개를 복원하지 못했습니다. 이전 버전을 확인하세요.`, `Could not restore ${failed} document(s). Check previous versions.`));
      else if (recovered.some(r => r.convertedHangulCopy)) notify('ok', t('이전 버전의 HWPX 사본입니다. 원본 HWP는 파일 열기로 선택하세요.', 'This is an earlier HWPX copy. Use Open File for the original HWP.'));
      else if (opened.some(d => d.dirty)) notify('ok', t('복구본을 열었습니다. 파일로 보관하려면 저장하세요.', 'Recovered your draft. Save to keep it as a file.'));
    } catch { notify('error', t('문서를 복원하지 못했습니다.', 'Could not restore documents.')); }
    finally { setBusy(false); }
  };
  const handleOpenRecent = (item: RecentDoc, version?: number) => {
    if (version === undefined && live.current.some(d => d.id === item.id)) {
      setActiveId(item.id);
      setSidebarOpen(false);
      return;
    }
    return recoverTabs([item], version);
  };

  const updateActivePayload = useCallback(
    (nextPayload: DocumentPayload) => {
      if (!activeId) return;
      setToast(null);
      setDocs((prev) =>
        prev.map((d) =>
          d.id === activeId
            ? {
                ...d, dirty: true, updatedAt: Date.now(),
                payload: nextPayload.kind !== 'text' && d.payload.kind !== 'text' && nextPayload.kind===d.payload.kind
                  ? { ...nextPayload, data: {
                      ...nextPayload.data, layoutLocked: d.payload.data.layoutLocked,
                      ...(d.payload.kind==='pdf' ? { savedPrintBytes: d.payload.data.savedPrintBytes } : {}),
                      ...(d.payload.kind==='rich' ? { formMode: d.payload.data.formMode } : {}),
                    } } as DocumentPayload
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

  const selectPresentationSlide = useCallback((index: number) => {
    setDocs((prev) => prev.map((doc) => {
      if (doc.id !== activeId || doc.payload.kind !== 'presentation') return doc;
      const { data } = doc.payload;
      if (!data.slides[index] || data.activeSlideIndex === index) return doc;
      return { ...doc, payload: { kind: 'presentation', data: { ...data, activeSlideIndex: index } } };
    }));
  }, [activeId]);

  const handleSave = useCallback(
    async (options?: { forceSaveAs?: boolean; targetFormat?: DocumentFormat; convertCopy?: boolean; updateOriginal?: boolean }): Promise<void> => {
      if (!activeDoc || saving.current) return;
      if (saveChoice.current?.open) return;
      if (iosSource && activeDoc.dirty && !options?.forceSaveAs && !options?.targetFormat &&
          !options?.convertCopy && !options?.updateOriginal) {
        saveChoice.current?.showModal();
        return;
      }
      if (options?.targetFormat && options.targetFormat !== activeDoc.format &&
          !requestFeature('cross_format_convert', () => void handleSave(options))) return;
      const requestedId = activeDoc.id;
      flushSync(() => window.dispatchEvent(new Event('opendocs:flush-layout')));
      saving.current = true;
      let checkingForm = layoutLocked || (activeDoc.payload.kind === 'rich' && activeDoc.payload.data.formMode);
      try {
        setBusy(true);
        const activeDoc = bridgeDoc.current;
        if (!activeDoc || activeDoc.id !== requestedId) return;
        const payload = activeDoc.payload;
        const original = payload.kind === 'rich' || payload.kind === 'presentation' || payload.kind === 'spreadsheet'
          ? payload.data.originalBytes : payload.kind === 'pdf' ? payload.data.savedPrintBytes ?? payload.data.sourceBytes : undefined;
        const unchangedOriginal = !activeDoc.dirty && !options?.targetFormat && !options?.convertCopy && activeDoc.format !== 'xls' ? original : undefined;
        const ext = getExtension(activeDoc.name);
        const wrongHangulExtension = (activeDoc.format === 'hwpx' && ext === 'hwp') ||
          (activeDoc.format === 'hwp' && ext === 'hwpx');
        const protectOriginalDoc = Boolean(options?.convertCopy || options?.targetFormat || wrongHangulExtension);
        let fitNotice = '';
        const {bytes,actualFormat} = unchangedOriginal
          ? {bytes:unchangedOriginal,actualFormat:activeDoc.format}
          : activeDoc.format==='hwp' && options?.targetFormat==='hwpx'
            ? {bytes:(await (await import('./formats/convert')).convertDocumentToTarget(activeDoc,'hwpx')).bytes,actualFormat:'hwpx' as const}
            : await (await documentTools()).serializeDocumentToBytes(activeDoc,options?.targetFormat,{
                allowRebuild:options?.convertCopy, onFit: note=>{fitNotice=note;},
              });
        checkingForm = false;
        const richSaved = !unchangedOriginal && !protectOriginalDoc && payload.kind === 'rich'
          ? await (await documentTools()).openDocumentFromBytes(activeDoc.name,bytes,{forceFormat:actualFormat}) : undefined;
        const meta = getFormatMeta(actualFormat);
        const baseTargetName =
          actualFormat !== activeDoc.format || wrongHangulExtension
            ? replaceExtension(activeDoc.name, meta.saveExtension)
            : activeDoc.name;
        const iosCopy = ios && options?.forceSaveAs && !protectOriginalDoc;
        let targetName = options?.convertCopy || iosCopy
          ? suggestEditedCopyName(baseTargetName)
          : baseTargetName;
        if (iosCopy && targetName === baseTargetName) {
          targetName = baseTargetName.replace(/-edited(?=\.[^.]+$|$)/i, '-edited-copy');
        }

        if (options?.updateOriginal && (!iosSource || iosSource.name !== targetName ||
            protectOriginalDoc || actualFormat !== activeDoc.format)) {
          throw Error(t('원본과 형식 또는 이름이 다릅니다. 사본으로 저장하세요.', "File name or format differs from the original. Save a copy."));
        }
        const { savedName, handle, nativePath } = options?.updateOriginal && iosSource
          ? await updateIosOriginal(iosSource.name, iosSource.bytes, bytes)
          : await saveBytesToDisk(targetName, bytes, {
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
          protectedPath: protectOriginalDoc || actualFormat !== activeDoc.format ? activeDoc.nativePath : undefined,
          protectedHandle: protectOriginalDoc || actualFormat !== activeDoc.format ? activeDoc.nativeHandle : undefined,
          expectedBytes: !protectOriginalDoc && actualFormat === activeDoc.format
            ? diskSources.current.get(activeDoc.id) ?? original : undefined,
        });
        const downloadOnly = !isTauriRuntime() && !handle && !nativePath;
        const readBack = await readSavedFileBack({ nativePath, handle });
        const { verifySavedDocument } = await import('./platform/saveVerification');
        const verification = await verifySavedDocument(
          activeDoc,
          bytes,
          readBack,
          actualFormat,
          unchangedOriginal ? activeDoc : richSaved,
        );
        if (verification.status === 'failed') {
          compareSaved(activeDoc, savedName, actualFormat, bytes, false, verification);
          notify('error', verification.summary);
          return;
        }
        compareSaved(activeDoc, savedName, actualFormat, bytes, !downloadOnly && !protectOriginalDoc && !(iosCopy && iosSource), verification);
        // A failed file-handle write may fall back to an unconfirmed download.
        // Only detached documents can use the durable local save as a checkpoint.
        if (downloadOnly && activeDoc.nativeHandle && activeDoc.dirty && !protectOriginalDoc) {
          const kept = await flush(activeDoc);
          notify(kept ? 'ok' : 'error', kept
            ? t('임시 저장 완료 · 다운로드한 파일을 확인하세요.', 'Draft saved. Check the downloaded file.')
            : t('다운로드를 요청했지만 임시 저장하지 못했습니다.', 'Download requested. Draft could not be saved.'));
          return;
        }
        if (options?.updateOriginal) {
          iosSources.current.set(activeDoc.id, { name: savedName, bytes });
          setExternalChangedId(id => id === activeDoc.id ? null : id);
        }
        if (iosCopy && iosSource) {
          notify('ok', savedName + t(' 사본을 내보냈습니다. 이 탭의 편집 내용은 유지됩니다.', " exported as a copy. Your edits remain in this tab.") + (fitNotice ? ' · ' + fitNotice : ''));
          return;
        }
        if ((nativePath && nativePath === activeDoc.nativePath) || (handle && handle === activeDoc.nativeHandle)) {
          diskSources.current.set(activeDoc.id, bytes);
          setExternalChangedId(id => id === activeDoc.id ? null : id);
        }
        if (protectOriginalDoc) {
          notify('ok', savedName + (wrongHangulExtension && !options?.targetFormat
            ? t(' 실제 파일 형식으로 사본 저장 완료', " saved in its original format") : t(' 변환 사본 저장 완료', " saved as a converted copy")));
          return;
        }

        const committed = await record(activeDoc, {
          id: activeDoc.id,
          name: savedName,
          format: actualFormat,
          bytes,
          updatedAt: Date.now(),
          fileSize: bytes.byteLength,
        });

        const nextBaseline = activeDoc.payload.kind === 'spreadsheet' && actualFormat === 'xlsx'
          ? (await import('./formats/xlsxInPlace')).createWorkbookBaseline(activeDoc.payload.data.sheets) : null;
        if (!committed || !live.current.includes(activeDoc)) {
          if (downloadOnly) {
            notify('error', t('다운로드를 요청했습니다. 최신 편집 내용이 기기에 저장됐는지 확인하세요.', 'Download requested. Check the latest edits on this device.'));
          } else notify('ok', t('파일 저장을 마쳤습니다. 탭의 최신 변경 사항은 유지합니다.', 'File saved. Current tab changes were retained.'));
          return;
        }
        const nextPreserved =
          !options?.targetFormat &&
          activeDoc.payload.kind === 'spreadsheet' &&
          actualFormat === 'xlsx'
            ? await (await import('./formats/xlsxInPlace')).inspectXlsxPreservedFeatures(bytes)
            : null;

        if (!options?.targetFormat) {
          setDocs((prev) =>
            prev.map((d) => {
              if (d.id !== activeDoc.id) return d;
              // A later keystroke must never be marked as part of this saved snapshot.
              if (d.payload !== activeDoc.payload && d.dirty) return d;
              let nextPayload: DocumentPayload = d.payload;
              if (!unchangedOriginal) {
                if (d.payload.kind === 'spreadsheet' && actualFormat === 'xlsx') {
                  nextPayload = {
                    kind: 'spreadsheet',
                    data: {
                      ...d.payload.data,
                      originalBytes: new Uint8Array(bytes),
                      originalBaseline: nextBaseline!,
                      preservedFeatures: nextPreserved ?? [],
                    },
                  };
                } else if (d.payload.kind === 'rich' && richSaved?.payload.kind === 'rich') {
                  nextPayload = {kind:'rich',data:{...richSaved.payload.data,formMode:d.payload.data.formMode,layoutLocked:d.payload.data.layoutLocked}};
                } else if (d.payload.kind === 'presentation' && actualFormat === 'pptx') {
                  nextPayload = {
                    kind: 'presentation',
                    data: { ...d.payload.data, originalBytes: bytes, originalSlides:structuredClone(d.payload.data.slides),
                      originalAspectRatio:d.payload.data.aspectRatio, slideTextEdits:undefined },
                  };
                } else if (d.payload.kind === 'pdf' && actualFormat === 'pdf') {
                  nextPayload = { kind: 'pdf', data: { ...d.payload.data, savedPrintBytes: bytes } };
                }
              }
              return {
                ...d,
                name: savedName,
                format: actualFormat,
                payload: nextPayload,
                dirty: false,
                fileSize: bytes.byteLength,
                nativeHandle: handle ?? (actualFormat === d.format && !options?.forceSaveAs ? d.nativeHandle : undefined),
                nativePath: nativePath ?? (actualFormat === d.format && !options?.forceSaveAs ? d.nativePath : undefined),
                protectOriginalOverwrite: unchangedOriginal && (d.payload.kind === 'rich' || d.payload.kind === 'presentation')
                  ? Boolean((handle || nativePath || d.nativeHandle || d.nativePath) && d.payload.data.preservedFeatures?.length)
                  : protectOriginalDoc ? false : d.protectOriginalOverwrite,
              };
            }),
          );
        }
        if (handle || nativePath) {
          diskSources.current.set(activeDoc.id, bytes);
          setExternalChangedId(id => id === activeDoc.id ? null : id);
        }
        if (nativePath) {
          void noteMacRecentDocument(nativePath);
          const st = await statNativeFile(nativePath);
          if (st) mtimeByDocIdRef.current[activeDoc.id] = st.mtimeMs;
        }
        const result = downloadOnly ? t(' 기기 저장 완료 · 다운로드한 파일을 확인하세요.', ' saved locally. Check the downloaded file.')
          : options?.updateOriginal ? t(' 원본에 저장했습니다.', " saved to the original file.") : ios ? t(' 파일 앱으로 내보냈습니다.', " exported to Files.") : t(' 저장 완료', " saved");
        const verifyTag = verification.status === 'verified' ? t(' · 재열기 검증 완료', ' · Reopen verified') : '';
        notify('ok', savedName + result + verifyTag + (fitNotice ? ' · ' + fitNotice : ''));
      } catch (err) {
        if ((err as DOMException)?.name === 'AbortError') return;
        if ((err as DOMException)?.name === 'InvalidModificationError' &&
          ((options?.updateOriginal && iosSource) || (!options?.convertCopy && !options?.targetFormat &&
            (activeDoc.nativePath || activeDoc.nativeHandle)))) setExternalChangedId(requestedId);
        // A failed preflight for superseded text must not contradict the
        // new layout result. Actual file-write errors are always reported.
        if (checkingForm && bridgeDoc.current?.payload !== activeDoc.payload) return;
        const message = (err as Error).message || t('저장 중 오류가 발생했습니다.', "Could not save this document.");
        if (!layoutLocked && !options?.convertCopy && message.includes('변환 사본')) {
          setCopyRequest({id:activeDoc.id,reason:message});
        } else notify('error',message);
      } finally {
        saving.current = false;
        setBusy(false);
      }
    },
    [activeDoc, notify, record, layoutLocked, requestFeature, ios, iosSource, compareSaved, live, flush],
  );

  const handleConvert = useCallback(
    async (target: ConversionTarget): Promise<void> => {
      if (!activeDoc) return;
      if (target !== activeDoc.format && !requestFeature('cross_format_convert', () => void handleConvert(target))) return;
      try {
        setBusy(true);
        const pdfExtractedPages =
          activeDoc.payload.kind === 'pdf' && target !== 'pdf'
            ? await (await import('./platform/pdfBrowser')).extractPdfPagesTextBrowser(activeDoc.payload.data.sourceBytes)
            : undefined;
        if (target === 'pdf' && authoritative && !proof.current) {
          setPrintOpen('application');
          return;
        }
        const { bytes, extension, mimeType } = target === 'pdf' && proof.current
          ? { bytes: proof.current.pdf, extension: 'pdf', mimeType: 'application/pdf' }
          : await (await import('./formats/convert')).convertDocumentToTarget(activeDoc, target, { pdfExtractedPages });
        const targetName = replaceExtension(activeDoc.name, extension);
        const { savedName } = await saveBytesToDisk(targetName, bytes, {
          forceSaveAs: true,
          protectedPath: activeDoc.nativePath,
          protectedHandle: activeDoc.nativeHandle,
          mimeType,
        });
        compareSaved(activeDoc, savedName, target === 'html' ? 'code' : target, bytes, false);
        notify('ok', t(`${savedName} 변환 완료`, `Converted ${savedName}`));
      } catch (err) {
        if ((err as DOMException)?.name === 'AbortError') return;
        notify('error', (err as Error).message || t('문서 변환 중 오류가 발생했습니다.', "Could not convert the document."));
      } finally {
        setBusy(false);
      }
    },
    [activeDoc, requestFeature, notify, authoritative, proof.current, compareSaved],
  );

  const closeDoc = async (id: string, discardFailed?: OpenDocument) => {
    const doc = docs.find(d => d.id === id);
    if (!doc || saving.current) return;
    if (discardFailed && (discardFailed !== doc || workspace.status.get(doc) !== 'failed')) return;
    if (doc.dirty && !discardFailed) {
      const persisted = await flush(doc);
      if (!live.current.includes(doc)) return;
      if (!persisted) {
        setActiveId(id);
        setSidebarOpen(false);
        return;
      }
    }
    const next = live.current.filter(d => d !== doc);
    setDocs(current => current.filter(d => d !== doc));
    setActiveId(current => current === id ? next.at(-1)?.id ?? null : current);
    delete mtimeByDocIdRef.current[id];
    iosSources.current.delete(id);
    diskSources.current.delete(id);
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
    if (!activeDoc?.nativePath && !activeDoc?.nativeHandle) return;
    try {
      setBusy(true);
      window.dispatchEvent(new Event('opendocs:flush-layout'));
      await new Promise(resolve => setTimeout(resolve, 0));
      if (!live.current.includes(activeDoc) || (activeDoc.dirty && !(await flush(activeDoc)))) return;
      const loaded = { bytes: await readCurrentFile(activeDoc) };
      const reopened = await (await documentTools()).openDocumentFromBytes(activeDoc.name, loaded.bytes, {
        id: activeDoc.id,
        nativeHandle: activeDoc.nativeHandle,
        nativePath: activeDoc.nativePath,
      });
      const diff = agent.diffDocuments(activeDoc, reopened);
      const statInfo = activeDoc.nativePath ? await statNativeFile(activeDoc.nativePath) : undefined;
      if (statInfo) {
        mtimeByDocIdRef.current[activeDoc.id] = statInfo.mtimeMs;
      }
      if (!live.current.includes(activeDoc)) return;
      const stored = await record(activeDoc, { id: activeDoc.id, name: reopened.name, format: reopened.format,
        updatedAt: Date.now(), bytes: loaded.bytes, fileSize: loaded.bytes.byteLength }, 'reload');
      if (!stored || !live.current.includes(activeDoc)) return;
      rememberSource(reopened, loaded.bytes);
      diskSources.current.set(reopened.id, loaded.bytes);
      setDocs(prev => prev.map(d => d === activeDoc ? reopened : d));
      setExternalChangedId(null);
      notify(
        'ok',
        diff.changed
          ? t(`외부 변경사항 불러옴 (${diff.changes.length}곳 변경)`, `Loaded external edits (${diff.changes.length} changes)`)
          : t('외부 파일과 동기화되었습니다.', "Synced with the file on disk."),
      );
    } catch (err) {
      notify('error', (err as Error).message || t('외부 변경사항을 불러오지 못했습니다.', "Could not load external edits."));
    } finally {
      setBusy(false);
    }
  }, [activeDoc, notify, flush, live, record, rememberSource]);

  // Expose live structured Agent Automation Bridge on window.__OPENDOCS_AGENT__
  useEffect(() => {
    const win = window as unknown as Record<string, unknown>;
    win.__OPENDOCS_AGENT__ = {
      version: '0.3.0',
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
      inspect: () => (bridgeDoc.current ? agent.inspectDocument(bridgeDoc.current) : null),
      read: (format: 'markdown' | 'json' | 'text' = 'markdown') =>
        bridgeDoc.current ? agent.readDocumentSlice(bridgeDoc.current, { format }) : null,
      search: (query: string) => (bridgeDoc.current ? agent.searchDocument(bridgeDoc.current, query) : []),
      validate: () => (bridgeDoc.current ? agent.validateDocument(bridgeDoc.current) : null),
      applyOps: (ops: AgentPatchOp[]) => {
        const current = bridgeDoc.current;
        if (!current) throw new Error(t('열린 문서가 없습니다.', "No open document."));
        const res = agent.applyPatchOps(current, ops);
        // Multiple calls in one script can run before React commits its render.
        bridgeDoc.current = res.document;
        setDocs((prev) => prev.map((d) => (d.id === current.id ? res.document : d)));
        notify('ok', t(`에이전트 패치 ${res.appliedCount}건 적용`, `Agent edits applied: ${res.appliedCount}`));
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
      if (!(e.metaKey || e.ctrlKey) || e.isComposing || e.keyCode === 229) return;
      const key = e.key.toLowerCase();
      if (fontOpen || printOpen || precise) {
        if (['o', 's', 'p', 'f'].includes(key)) e.preventDefault();
        return;
      }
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
  }, [handleSave, handleOpenFiles, activeDoc, fontOpen, printOpen, precise]);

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
        parsed.push(await (await documentTools()).openDocumentFromBytes(f.name, f.bytes));
        rawBytes.push(f.bytes);
      }
      await addOpenedDocs(parsed, rawBytes);
      notify('ok', t(`${parsed.length}개 문서를 불러왔습니다.`, `Documents opened: ${parsed.length}`));
    } catch (err) {
      notify('error', (err as Error).message || t('드롭한 파일을 열지 못했습니다.', "Could not open the dropped file."));
    } finally {
      setBusy(false);
    }
  };

  const startCheck = () => {
    setSidebarOpen(false);
    flushSync(() => window.dispatchEvent(new Event('opendocs:flush-layout')));
    if (bridgeDoc.current) setCheckingDocId(bridgeDoc.current.id);
  };

  const triggerQuickLook = useCallback(async () => {
    const doc = bridgeDoc.current;
    if (!doc) return;
    try {
      if (doc.nativePath && !doc.dirty) {
        await quickLookPreviewOnMac({ path: doc.nativePath });
        return;
      }
      const { bytes } = await (await documentTools()).serializeDocumentToBytes(doc);
      await quickLookPreviewOnMac({ name: doc.name, bytes });
    } catch (err) {
      notify('error', (err as Error).message || t('Quick Look 미리보기를 열 수 없습니다.', 'Could not open Quick Look preview.'));
    }
  }, [notify]);

  const macHandlersRef = useRef({
    openFiles: handleOpenFiles,
    save: handleSave,
    quickLook: triggerQuickLook,
    openSelected,
    notify,
  });
  macHandlersRef.current = { openFiles: handleOpenFiles, save: handleSave, quickLook: triggerQuickLook, openSelected, notify };

  useEffect(() => {
    if (!macNativeAvailable()) return;
    let disposed = false;
    let unlisten: (() => void) | undefined;

    const handleService = async (payload: MacServiceAction) => {
      if (disposed || !payload?.paths?.length) return;
      if (payload.action === 'open') {
        void macHandlersRef.current.openSelected(payload.paths.map(selectNativeFile));
        return;
      }
      if (payload.action === 'convert-pdf' || payload.action === 'merge-pdf') {
        const loaded: BatchInputItem[] = [];
        for (const p of payload.paths) {
          try {
            const f = await selectNativeFile(p).read();
            loaded.push({
              id: `svc-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
              name: f.name,
              bytes: f.bytes,
              nativePath: f.nativePath ?? p,
            });
          } catch {
            // Skip unreadable items
          }
        }
        if (!disposed && loaded.length) {
          setBatchState({ open: true, operation: payload.action, files: loaded });
        }
      }
    };

    void takePendingMacServiceActions().then((list) => {
      for (const action of list) void handleService(action);
    });

    void subscribeMacNativeEvents({
      onMenuAction: (action) => {
        if (action === 'open') void macHandlersRef.current.openFiles();
        else if (action === 'save') void macHandlersRef.current.save();
        else if (action === 'save-as') void macHandlersRef.current.save({ forceSaveAs: true });
        else if (action === 'batch') setBatchState({ open: true, operation: 'convert-pdf', files: [] });
        else if (action === 'quicklook') void macHandlersRef.current.quickLook();
        else if (action === 'clear-recent') void clearMacRecentDocuments();
      },
      onServiceAction: (payload) => {
        void handleService(payload);
      },
    }).then((fn) => {
      if (disposed) fn();
      else unlisten = fn;
    });

    return () => {
      disposed = true;
      unlisten?.();
    };
  }, []);

  useEffect(() => {
    if (!macNativeAvailable()) return;
    const nativePaths = docs.map((d) => d.nativePath).filter((p): p is string => Boolean(p));
    if (nativePaths.length) void syncMacRecentMenu(nativePaths);
  }, [docs]);
  const startConflict = async () => {
    if (busy || !activeDoc) return;
    flushSync(() => window.dispatchEvent(new Event('opendocs:flush-layout')));
    const doc = bridgeDoc.current;
    if (!doc || doc.id !== activeDoc.id) return;
    if (!ios) { setConflict({ doc }); return; }
    // Files supplies an imported snapshot. A fresh picker gesture is required
    // to compare the current contents, never the original Inbox copy.
    try {
      setBusy(true);
      const files = await pickLocalFiles();
      if (!files.length) return;
      if (files.length !== 1 || files[0].name.normalize() !== doc.name.normalize())
        throw Error(t('처음 연 파일과 이름이 같은 원본 한 개를 선택하세요.', 'Select the original file with the same name.'));
      const { bytes } = await files[0].read();
      if (doc === bridgeDoc.current) setConflict({ doc, selected: bytes });
    } catch (error) {
      if ((error as Error).name !== 'AbortError') notify('error', (error as Error).message);
    } finally { setBusy(false); }
  };
  const reviewLocation = (target: Parameters<typeof jumpTo>[0], options?: { keepSubmissionOpen?: boolean }) => {
    const id = activeDoc?.id;
    if (!id) return;
    if (!options?.keepSubmissionOpen) setCheckingDocId(null);
    dismissComparison();
    if (proof.pin?.visible) proof.toggle();
    if (target.sheet) selectSpreadsheetSheet(target.sheet - 1);
    if (target.slide) selectPresentationSlide(target.slide - 1);
    requestAnimationFrame(() => { if (bridgeDoc.current?.id === id) jumpTo(target); });
  };
  useEffect(() => {
    if (checkingDocId && checkingDocId !== activeDoc?.id) setCheckingDocId(null);
    setConflict(current => current?.doc === activeDoc ? current : undefined);
    if (scanDoc && activeDoc?.id !== scanDoc) setScanDoc(undefined);
  }, [checkingDocId, activeDoc, scanDoc]);

  const proEntry = (home: boolean) => entitlement.edition !== 'open-source' && (
    <button
      type="button"
      data-testid={home ? 'mobile-pro-home-btn' : 'mobile-pro-open-btn'}
      aria-haspopup="dialog"
      onClick={() => {
        if (!home) setSidebarOpen(false);
        openPro();
      }}
      className="w-full min-h-11 flex items-center gap-2 px-3 py-2 rounded-lg border border-[var(--border)] bg-[var(--surface)] hover:bg-[var(--accent-soft)] text-sm font-semibold"
    >
      <Sparkles className="w-4 h-4 text-[var(--accent)]" aria-hidden="true" />
      <span>OpenDocs Pro</span>
      <span className="ml-auto text-xs font-medium text-[var(--accent)]">
        {entitlement.isUnlocked ? t('활성화됨', 'Active') : billing.pending ? t('승인 대기', 'Awaiting approval') : t('잠금 해제', 'Unlock')}
      </span>
    </button>
  );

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
            onClick={() => {
              setSidebarSide('left');
              setSidebarOpen((v) => (sidebarSide === 'left' ? !v : true));
            }}
            className="toolbar-icon-btn max-sm:w-11 max-sm:h-11"
            aria-expanded={sidebarOpen && sidebarSide === 'left'}
            aria-label={t("문서 목록 열기", "Open document menu")}
            title={t("문서 목록", "Documents")}
          >
            <Menu className="w-4 h-4" />
          </button>

          <button
            type="button"
            onClick={() => setActiveId(null)}
            className="inline-flex max-sm:min-h-11 max-sm:min-w-11 justify-center items-center gap-1.5 px-2 py-1 rounded-md hover:bg-[var(--surface-muted)] transition-colors shrink-0"
            aria-label={t("홈 화면", "Home")}
            title={t("홈 화면", "Home")}
          >
            <FileStack className="w-4 h-4 text-[var(--accent)]" />
            <span className={`text-sm font-semibold tracking-tight ${activeDoc ? 'hidden sm:inline' : ''}`}>
              OpenDocs
            </span>
          </button>

          {/* Desktop Tab Strip */}
          {docs.length > 0 && (
            <nav
              aria-label={t("열린 문서", "Open documents")}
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
                        title={t("저장되지 않은 변경사항", "Unsaved changes")}
                      />
                    )}
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        closeDoc(doc.id);
                      }}
                      className="p-0.5 rounded opacity-60 hover:opacity-100 hover:bg-black/10 dark:hover:bg-white/10"
                      aria-label={t(`${doc.name} 닫기`, `Close ${doc.name}`)}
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
            <div className="flex md:hidden items-center gap-1.5 min-w-0 overflow-hidden">
              <span className="max-sm:hidden"><FormatBadge format={activeDoc.format} compact /></span>
              <span className="max-sm:hidden text-xs font-medium truncate">{activeDoc.name}</span>
              {activeDoc.dirty && (autosaveStatus === 'saved'
                ? <CheckCircle2 role="img" aria-label={t("기기에 임시 저장됨", "Draft saved on this device")} className="size-3.5 shrink-0 text-[var(--accent)]" />
                : <span className="w-1.5 h-1.5 rounded-full bg-[var(--accent)] shrink-0" />)}
            </div>
          )}
        </div>

        {/* Right Actions */}
        <div className="flex items-center gap-1.5 shrink-0">
          <div className={activeDoc ? '' : 'wide-home hidden sm:block'}>
            <button type="button" onClick={handleOpenFiles} disabled={busy || opening}
              className="toolbar-btn max-sm:min-h-11" aria-label={t("로컬 파일 열기", "Open local file")} title={t("로컬 파일 열기 (Cmd/Ctrl+O)", "Open local file (Cmd/Ctrl+O)")}>
              <FolderOpen className="w-3.5 h-3.5" aria-hidden="true" />
              <span className="hidden sm:inline">{t("열기", "Open")}</span>
            </button>
          </div>
          <button
            type="button"
            data-testid="header-batch-btn"
            onClick={() => setBatchState({ open: true, operation: 'convert-pdf', files: [] })}
            disabled={busy || opening}
            className="toolbar-btn mobile-desktop-action hidden md:inline-flex"
            title={t('문서 일괄 PDF 변환·병합·압축·인쇄', 'Batch convert, merge, compress or print documents')}
          >
            <Layers className="w-3.5 h-3.5" aria-hidden="true" />
            <span className="hidden lg:inline">{t('일괄 처리', 'Batch')}</span>
          </button>
          {activeDoc && macNativeAvailable() && (
            <button
              type="button"
              data-testid="mac-quicklook-btn"
              onClick={() => void triggerQuickLook()}
              disabled={busy}
              className="toolbar-btn mobile-desktop-action hidden md:inline-flex"
              title={t('macOS Quick Look으로 미리보기', 'Preview with macOS Quick Look')}
            >
              <Eye className="w-3.5 h-3.5" aria-hidden="true" />
              <span className="hidden xl:inline">Quick Look</span>
            </button>
          )}

          {activeDoc && (
            <>
              {autosaveStatus === 'saved' && activeDoc.dirty && (
                <span className="hidden xl:inline text-[11px] text-[var(--text-secondary)] mr-1">
                  {t("임시 저장됨", "Draft saved")}
                </span>
              )}
              {lockAvailable && (
                <button type="button" data-testid="layout-lock" aria-pressed={layoutLocked}
                  aria-label={t("원본 고정", "Lock layout")} onClick={toggleLayoutLock} disabled={busy || (!layoutLocked && activeDoc.dirty)}
                  className={`toolbar-btn shrink-0 gap-1 disabled:opacity-50 ${layoutLocked?'active':''}`}
                  title={!layoutLocked && activeDoc.dirty?t('현재 편집을 저장한 뒤 다시 켤 수 있습니다.', "Save edits before locking the layout again."):layoutLocked?t('원본 고정 중 · 배치를 바꾸려면 고정을 해제하세요.', "Layout locked. Unlock to change the layout."):t('원본 고정 켜기', "Lock layout")}>
                  {layoutLocked?<LockKeyhole className="w-4 h-4"/>:<LockKeyholeOpen className="w-4 h-4"/>}
                  <span className="hidden md:inline">{layoutLocked?t('원본 고정', "Locked"):t('고정 해제됨', "Unlocked")}</span>
                </button>
              )}
              {canUseOriginalApp && layoutLocked && (
                <button type="button" data-testid="precise-edit" disabled={busy || (!!authoritative && !proof.current)}
                  aria-label={t("정밀 편집", "Precise edit")} title={t("인쇄 화면에서 수정한 부분만 바뀌는지 확인하며 편집", "Check the printed layout as you edit.")}
                  className="toolbar-btn shrink-0 gap-1 max-sm:min-h-11"
                  onClick={() => setPrecise({ doc: activeDoc, output: proof.current })}>
                  <ScanText className="w-4 h-4"/><span className="hidden xl:inline">{t("정밀 편집", "Precise edit")}</span>
                </button>
              )}
              <button
                type="button"
                data-testid="agent-drawer-toggle"
                onClick={() => setAgentOpen((v) => !v)}
                className={`toolbar-btn mobile-desktop-action ${agentOpen ? 'active' : ''}`}
                title={t("AI 에이전트 IR / JSON 패치 / MCP", "AI agent, JSON patches and MCP")}
              >
                <Bot className="w-3.5 h-3.5" />
                <span className="hidden md:inline">{t("에이전트", "Agent")}</span>
              </button>
              <div className="wide-convert hidden sm:block">
                <Suspense fallback={null}><ConvertMenu doc={activeDoc} disabled={busy} onSelect={(t) => void handleConvert(t)} /></Suspense>
              </div>
              {(canUseOriginalApp || compareEdits) && (
                <div className="hidden sm:block">
                  <button type="button" data-testid={compareEdits ? 'compare-edits' : 'original-render-btn'} className="toolbar-btn gap-1"
                    onClick={() => setPrintOpen(compareEdits ? 'compare' : 'application')}
                    title={compareEdits ? t('이 기기에서 마지막 저장본과 편집본 비교', "Compare the last saved file with your edits") : t('원본 앱에서 출력하거나 출력 파일 열기', "Print from the original app or open its output")}>
                    {compareEdits ? <><Columns2 size={16} /><span>{t("양식 비교", "Compare")}</span></> : <><FileOutput size={16} /><span className="hidden lg:inline">{t("원본 앱", "Original app")}</span></>}
                  </button>
                </div>
              )}
              {proof.pin && !proof.pin.visible && (
                <button type="button" data-testid="show-output" className="toolbar-btn gap-1 hidden sm:flex"
                  onClick={proof.toggle} title={t("고정한 출력 보기", "View pinned output")}>
                  <FileOutput size={15}/><span className="hidden lg:inline">{t("출력 보기", "Output")}</span>
                </button>
              )}
              <button type="button" className="toolbar-btn gap-1 hidden sm:flex" onClick={startCheck}
                disabled={busy || opening} aria-label={t('제출 전 검사', 'Check document')} title={t('제출 전 검사', 'Check document')} data-testid="submission-check">
                <ClipboardCheck size={16} /><span className="hidden xl:inline">{t('제출 전 검사', 'Check document')}</span>
              </button>
              <button
                type="button"
                data-testid="print-modal-btn"
                onClick={() => setPrintOpen(true)}
                className="toolbar-icon-btn mobile-desktop-action"
                title={t("인쇄 미리보기 및 설정 (Cmd/Ctrl+P)", "Print preview and settings (Cmd/Ctrl+P)")}
                aria-label={t("인쇄 또는 PDF 저장", "Print or save PDF")}
              >
                <Printer className="w-4 h-4" />
              </button>
              <button
                type="button"
                onClick={() => void handleSave()}
                disabled={busy}
                className="inline-flex items-center gap-1.5 h-11 sm:h-7 px-2.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white hover:opacity-92 disabled:opacity-50"
                title={t("저장 (Cmd/Ctrl+S)", "Save (Cmd/Ctrl+S)")}
              >
                <Save className="w-3.5 h-3.5" />
                <span>{ios && !(iosSource && activeDoc.dirty) ? t('파일에 저장', "Save to Files") : t('저장', "Save")}</span>
              </button>
              <button
                type="button"
                onClick={() => void handleSave({ forceSaveAs: true })}
                disabled={busy}
                className="toolbar-icon-btn mobile-desktop-action"
                title={ios ? t('사본 저장', "Save a copy") : t('다른 이름으로 저장 (Cmd/Ctrl+Shift+S)', "Save as (Cmd/Ctrl+Shift+S)")}
                aria-label={ios ? t('사본 저장', "Save a copy") : t('다른 이름으로 저장', "Save as")}
              >
                <SaveAll className="w-4 h-4" />
              </button>
            </>
          )}

          <button
            type="button"
            onClick={() => setDark((d) => !d)}
            className="toolbar-icon-btn disabled:opacity-50"
            title={dark ? t('라이트 모드', "Light mode") : t('다크 모드', "Dark mode")}
            aria-label={dark ? t('라이트 모드', "Light mode") : t('다크 모드', "Dark mode")}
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
            <aside
              className={`fixed lg:static inset-y-0 z-40 w-72 max-w-[calc(100%-2rem)] safe-top safe-bottom bg-[var(--surface)] flex flex-col shrink-0 shadow-lg lg:shadow-none ${
                sidebarSide === 'right'
                  ? 'right-0 border-l border-[var(--border)] lg:left-0 lg:right-auto lg:border-l-0 lg:border-r'
                  : 'left-0 border-r border-[var(--border)]'
              }`}
            >
              <div className="h-12 px-3 border-b border-[var(--border)] flex items-center justify-between lg:hidden">
                <span className="text-sm font-semibold">{t("워크스페이스", "Workspace")}</span>
                <button
                  type="button"
                  onClick={() => setSidebarOpen(false)}
                  className="toolbar-icon-btn"
                  aria-label={t("사이드바 닫기", "Close sidebar")}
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
                  <span>{t("홈", "Home")}</span>
                </button>
                <button
                  type="button"
                  onClick={handleOpenFiles}
                  className="toolbar-btn flex-1 justify-center"
                >
                  <FolderOpen className="w-3.5 h-3.5" />
                  <span>{t("열기", "Open")}</span>
                </button>
              </div>
              {entitlement.edition !== 'open-source' && (
                <div className="px-2.5 pt-2.5 shrink-0">{proEntry(false)}</div>
              )}
              {activeDoc && (
                <div className="compact-convert sm:hidden flex items-center gap-2 p-2.5 border-b border-[var(--border)]">
                  <Suspense fallback={null}><ConvertMenu doc={activeDoc} disabled={busy || opening} onSelect={(target) => {
                    setSidebarOpen(false);
                    void handleConvert(target);
                  }} /></Suspense>
                  <button type="button" className="toolbar-btn" onClick={() => { setSidebarOpen(false); setAgentOpen(true); }}>
                    <Bot className="w-4 h-4" aria-hidden="true" /> {t("에이전트", "Agent")}
                  </button>
                </div>
              )}

              <button type="button" className="toolbar-btn mx-2.5 my-1 min-h-10 gap-2 justify-start"
                onClick={() => { setSidebarOpen(false); setBatchState({ open: true, operation: 'convert-pdf', files: [] }); }} disabled={busy || opening}>
                <Layers size={16} />{t('일괄 처리 (PDF 변환·병합·압축)', 'Batch processing')}
              </button>
              {activeDoc && <button type="button" className="toolbar-btn mx-2.5 my-1 min-h-10 gap-2 justify-start" onClick={startCheck} disabled={busy || opening}>
                <ClipboardCheck size={16} />{t('제출 전 검사', 'Check document')}
              </button>}
              {activeDoc && (canUseOriginalApp || compareEdits) && (
                <button type="button" className="toolbar-btn mx-2.5 my-1 min-h-10 gap-2 justify-start"
                  onClick={() => { setSidebarOpen(false); setPrintOpen(compareEdits ? 'compare' : 'application'); }} disabled={busy || opening}>
                  <Columns2 size={16} />{compareEdits ? t('원본 대조 비교', 'Compare layouts') : t('원본 앱 비교·출력', 'Original app compare')}
                </button>
              )}
              <div className="flex-1 overflow-y-auto p-2.5 space-y-5">
                <div>
                  <div className="text-[11px] font-semibold uppercase tracking-wider text-[var(--text-secondary)] px-1.5 mb-1.5">
                    {t("열린 문서 (", "Open documents (")}{docs.length})
                  </div>
                  {docs.length === 0 ? (
                    <p className="text-xs text-[var(--text-secondary)] px-1.5">
                      {t("열려 있는 문서가 없습니다.", "No documents open.")}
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
                            aria-label={t("닫기", "Close")}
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
                    {t("빠른 새 문서", "New document")}
                  </div>
                  <div className="grid grid-cols-2 gap-1">
                    {(
                      [
                        ['docx', 'Word'],
                        ['hwpx', t('한글', "Hangul")],
                        ['xlsx', t('시트', "Sheet")],
                        ['pptx', t('슬라이드', "Slides")],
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
                      {t("최근 문서", "Recent documents")}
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
                          {rec.draft && <span className="shrink-0 text-[var(--accent)]">{t("복구", "Recover")}</span>}
                        </button>
                      ))}
                    </div>
                  </div>
                )}
              </div>
              <div className="p-2.5 border-t border-[var(--border)] space-y-1 shrink-0">
                <button type="button" onClick={() => { setSidebarOpen(false); setFontOpen(true); }}
                  className="w-full flex items-center gap-2 px-2 py-1.5 min-h-9 max-sm:min-h-11 rounded-md text-xs hover:bg-[var(--surface-muted)]">
                  <Type size={15} />{t("문서 글꼴", "Document fonts")}
                </button>
                <button
                  type="button"
                  onClick={() => setLicenseOpen(true)}
                  className="w-full flex items-center gap-2 px-2 py-1.5 rounded-md text-[11px] text-[var(--text-secondary)] hover:bg-[var(--surface-muted)]"
                >
                  <Scale className="w-3.5 h-3.5" />
                  <span>{t("오픈소스 라이선스 고지", "Open source licenses")}</span>
                </button>
              </div>
            </aside>
          </>
        )}

        {/* Active Editor Surface or Welcome Screen */}
        <main className={`flex-1 min-w-0 min-h-0 flex flex-col overflow-hidden ${proof.pin?.visible ? 'max-lg:invisible' : ''}`}>
          {activeDoc && externalChangedId === activeDoc.id && (
            <div className="flex items-center justify-between gap-3 px-4 py-2 text-xs bg-amber-50 dark:bg-amber-950/40 border-b border-amber-300 dark:border-amber-800 text-amber-950 dark:text-amber-200 shrink-0">
              <span>{t("다른 앱에서 파일을 변경했습니다.", "Another app changed this file.")}</span>
              <div className="flex flex-wrap items-center gap-1.5">
                <button type="button" className="px-2 py-2 font-semibold underline" disabled={busy} onClick={() => void startConflict()}>
                  {ios ? t('원본 선택 후 비교·병합', 'Select original to compare') : t('변경 비교·병합', 'Compare and merge')}</button>
                {!ios && <button
                  type="button"
                  onClick={() => void reloadExternalActiveDoc()}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-amber-600 text-white font-medium hover:bg-amber-700"
                >
                  <RefreshCw className="w-3 h-3" /> {t("변경 불러오기", "Reload")}
                </button>}
                <button
                  type="button"
                  onClick={() => setExternalChangedId(null)}
                  className="px-2 py-1 rounded hover:bg-black/5"
                >
                  {t("무시", "Ignore")}
                </button>
              </div>
            </div>
          )}
          {failedDraft && (
            <div role="alert" data-testid="draft-error" className="flex flex-wrap items-center gap-x-3 shrink-0 border-b border-amber-400 bg-amber-50 text-amber-950 px-3 py-1 text-xs">
              <p className="min-w-36 flex-1 py-1">{t("임시 저장 실패.", "Draft not saved.")} {failedDraft === activeDoc
                ? workspace.draftIssue(failedDraft) ?? t('이 탭을 닫기 전에 파일로 저장해 주세요.', "Save to a file before closing this tab.")
                : t('다른 탭에 저장되지 않은 내용이 있습니다.', "Another tab has unsaved changes.")}</p>
              {failedDraft === activeDoc ?
                <button className="min-h-10 font-semibold" onClick={() => void handleSave({ forceSaveAs: true })}>{t("다른 이름으로 저장", "Save as")}</button> :
                <button className="min-h-10 font-semibold" onClick={() => setActiveId(failedDraft.id)}>{t("해당 탭 열기", "Go to tab")}</button>}
              <button className="min-h-10 font-semibold" onClick={() => void flush(failedDraft)}>{t("재시도", "Retry")}</button>
              {failedDraft === activeDoc && <button className="min-h-10" onClick={() => {
                setClosing(failedDraft);
                discard.current?.showModal();
              }}>{t("변경 버리기", "Discard changes")}</button>}
            </div>
          )}
          {workspace.error && (
            <div role="alert" className="flex shrink-0 items-center gap-2 border-b border-amber-400 bg-amber-50 text-amber-950 px-3 text-xs">
              <p className="flex-1 py-2">{workspace.error}</p>
              <button className="size-11 grid place-items-center" aria-label={t("저장소 알림 닫기", "Dismiss storage notice")} onClick={() => workspace.setError('')}><X className="w-4 h-4" /></button>
            </div>
          )}
          {openError && activeDoc && (
            <div role="alert" className="flex shrink-0 items-center gap-2 border-b border-rose-300 dark:border-rose-800 bg-rose-50 dark:bg-rose-950 text-rose-900 dark:text-rose-100 px-3 py-1">
              <AlertTriangle className="w-4 h-4 shrink-0" aria-hidden="true" />
              <p className="flex-1 min-w-0 break-words text-sm">{openError}</p>
              <button type="button" className="size-11 shrink-0 grid place-items-center" aria-label={t("파일 열기 오류 닫기", "Dismiss file error")} onClick={() => setOpenError(undefined)}><X className="w-4 h-4" /></button>
            </div>
          )}
          {!activeDoc ? (
            <WelcomeView
              proAction={proEntry(true)}
              onPhotoOcr={isAppleScanAvailable() ? () => void openPhoto() : undefined}
              onOpenBatch={() => setBatchState({ open: true, operation: 'convert-pdf', files: [] })}
              recentDocs={recentDocs}
              picking={opening}
              busy={busy}
              openError={openError}
              onPickFiles={() => void handleOpenFiles()}
              onCreateSample={(kind) => void handleCreateSample(kind)}
              prefs={workspace.prefs}
              onPreferences={workspace.updatePreferences}
              onOpenRecent={(rec, version) => void handleOpenRecent(rec, version)}
              resumeCount={pendingTabs.length}
              onResume={() => void recoverTabs(pendingTabs, undefined, workspace.tabs.previous.active)}
              onDeleteRecent={workspace.remove}
            />
          ) : (
            <Suspense key={activeDoc.id}
              fallback={(
                <div className="flex flex-1 items-center justify-center gap-2 text-xs text-[var(--text-secondary)]">
                  <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                  <span>{t("편집기 불러오는 중…", "Loading editor…")}</span>
                </div>
              )}
            >
              {activeDoc.payload.kind === 'text' ? (
                <TextEditor
                  docId={activeDoc.id}
                  resumeEnabled={workspace.prefs.resume !== false}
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
                  resumeEnabled={workspace.prefs.resume !== false}
                  format={activeDoc.format}
                  model={activeDoc.payload.data}
                  dirty={activeDoc.dirty}
                  onFormModeChange={formMode=>setDocs(list=>list.map(d=>d.id===activeDoc.id && d.payload.kind==='rich'
                    ? {...d,payload:{kind:'rich',data:{...d.payload.data,formMode,layoutLocked:formMode || d.payload.data.layoutLocked}}} : d))}
                  onChange={(data) => updateActivePayload({ kind: 'rich', data })}
                  onExportFormat={(target) => void handleSave({ targetFormat: target })}
                  findOpen={findOpen}
                  onFindOpenChange={setFindOpen}
                />
              ) : activeDoc.payload.kind === 'spreadsheet' ? (
                <SpreadsheetEditor
                  docId={activeDoc.id}
                  resumeEnabled={workspace.prefs.resume !== false}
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
                  resumeEnabled={workspace.prefs.resume !== false}
                  model={activeDoc.payload.data}
                  dirty={activeDoc.dirty}
                  protectOriginal={activeDoc.protectOriginalOverwrite}
                  onChange={(data) => updateActivePayload({ kind: 'presentation', data })}
                  onSelectSlide={selectPresentationSlide}
                  findOpen={findOpen}
                  onFindOpenChange={setFindOpen}
                />
              ) : (
                <PdfEditor
                  startOcr={scanDoc === activeDoc.id}
                  requestAdvancedTools={resume => requestFeature('pdf_signature_and_extract', resume)}
                  docId={activeDoc.id}
                  resumeEnabled={workspace.prefs.resume !== false}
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
        {activeDoc && proof.pin?.visible && (
          <Suspense fallback={null}><OutputPane key={activeDoc.id} control={proof} onChoose={() => setPrintOpen('application')}
            onEdit={layoutLocked && !busy ? page => setPrecise({ doc: activeDoc, page, output: proof.current }) : undefined}
            onCompare={() => setPrintOpen('pair')} /></Suspense>
        )}
      </div>

      {/* Mobile Bottom Quick-Action Bar */}
      {activeDoc && (
        <nav
          data-testid="mobile-bottom-bar"
          aria-label={t("모바일 빠른 도구", "Quick tools")}
          className="quick-tools sm:hidden border-t border-[var(--border)] bg-[var(--surface)] safe-bottom safe-x shrink-0"
        >
          <button
            type="button"
            onClick={() => {
              if (proof.pin?.visible) proof.toggle();
              setFindOpen(v => !v);
            }}
            aria-pressed={findOpen}
            className={`mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] ${
              findOpen ? 'text-[var(--accent)] font-semibold' : 'text-[var(--text-secondary)]'
            }`}
            title={t("문서 내 검색", "Find in document")}
          >
            <Search className="w-4 h-4" />
            <span>{t("검색", "Find")}</span>
          </button>
          <button
            type="button"
            onClick={() => setPrintOpen(true)}
            className="mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] text-[var(--text-secondary)]"
            title={t("인쇄 및 PDF 저장", "Print or save PDF")}
          >
            <Printer className="w-4 h-4" />
            <span>{t("인쇄/PDF", "Print/PDF")}</span>
          </button>
          {(canUseOriginalApp || compareEdits) && (
            <button type="button" onClick={() => proof.pin ? proof.toggle() : setPrintOpen(compareEdits ? 'compare' : 'application')}
              className="mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] text-[var(--text-secondary)]">
              {compareEdits ? <Columns2 size={16} /> : <FileOutput size={16} />}
              <span>{proof.pin ? (proof.pin.visible ? t('편집으로', "Edit") : t('출력 보기', "Output")) : compareEdits ? t('양식 비교', "Compare") : t('원본 앱', "Original app")}</span>
            </button>
          )}
          <button
            type="button"
            onClick={() => void handleSave({ forceSaveAs: true })}
            disabled={busy}
            className="mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] text-[var(--text-secondary)] disabled:opacity-40"
            title={ios ? t('사본 저장', "Save a copy") : t('다른 이름으로 저장', "Save as")}
          >
            <SaveAll className="w-4 h-4" />
            <span>{ios ? t('사본 저장', "Save a copy") : t('다른 이름', "Save as")}</span>
          </button>
          <button
            type="button"
            onClick={() => {
              setSidebarSide('right');
              setSidebarOpen((v) => (sidebarSide === 'right' ? !v : true));
            }}
            className="mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] text-[var(--text-secondary)]"
            title={t("문서 목록 및 추가 도구", "Documents and more tools")}
            aria-expanded={sidebarOpen && sidebarSide === 'right'}
          >
            <Menu className="w-4 h-4" />
            <span>{t("더 보기", "More")}</span>
          </button>
        </nav>
      )}

      {iosSource && <dialog key={activeId} ref={saveChoice} aria-labelledby="ios-save-title" aria-describedby="ios-save-detail"
        className="m-auto w-[calc(100%-2rem)] max-w-sm rounded-xl bg-[var(--surface)] p-5 text-sm text-[var(--text-primary)] backdrop:bg-black/40">
        <h2 id="ios-save-title" className="font-semibold text-base">{t("어디에 저장할까요?", "Where should we save?")}</h2>
        <p id="ios-save-detail" className="my-3 break-words">{t("원본을 바꾸려면 파일 앱에서 ‘", "To update the original, select “")}{iosSource.name}{t("’을 다시 선택하세요. 열었을 때와 내용이 같을 때만 저장합니다.", "” again in Files. OpenDocs will only save if it has not changed since opening.")}</p>
        <button type="button" className="block min-h-11 w-full rounded-lg bg-[var(--accent)] text-white font-semibold"
          onClick={() => { saveChoice.current?.close(); void handleSave({ forceSaveAs: true }); }}>{t("사본 저장", "Save a copy")}</button>
        <button type="button" className="block min-h-11 w-full font-semibold"
          onClick={() => { saveChoice.current?.close(); void handleSave({ updateOriginal: true }); }}>{t("원본 선택 후 저장", "Select original and save")}</button>
        <button type="button" className="block min-h-11 w-full text-[var(--text-secondary)]"
          onClick={() => saveChoice.current?.close()}>{t("취소", "Cancel")}</button>
      </dialog>}

      <dialog ref={discard} aria-labelledby="discard-title" onClose={() => setClosing(undefined)}
        className="m-auto w-[calc(100%-2rem)] max-w-sm rounded-xl bg-[var(--surface)] p-5 text-sm text-[var(--text-primary)] backdrop:bg-black/40">
        <h2 className="font-semibold" id="discard-title">{t("저장하지 않고 닫을까요?", "Close without saving?")}</h2>
        <p className="mt-3 break-words">‘{closing?.name}{t("’의 마지막 저장 이후 변경사항은 복구할 수 없습니다.", "’ will lose all changes since the last save.")}</p>
        <div className="mt-4 flex justify-end gap-2">
          <button className="toolbar-btn min-h-11" onClick={() => discard.current?.close()}>{t("계속 편집", "Keep editing")}</button>
          <button className="min-h-11 px-3 rounded bg-rose-700 text-white" onClick={() => {
            if (closing) void closeDoc(closing.id, closing);
            discard.current?.close();
          }}>{t("저장하지 않고 닫기", "Close without saving")}</button>
        </div>
      </dialog>

      {copyRequest && copyRequest.id === activeDoc?.id && (
        <div className="fixed inset-0 z-[120] bg-black/35 flex items-center justify-center p-4">
          <div role="alertdialog" aria-modal="true" aria-labelledby="conversion-title" className="p-5 w-full max-w-md rounded-xl shadow-xl bg-[var(--surface)]">
            <h2 id="conversion-title" className="font-semibold">{t("변환 사본으로 저장할까요?", "Save a converted copy?")}</h2>
            <p className="text-sm my-3">{copyRequest.reason} {t("변환하면 일부 서식이나 개체가 사라질 수 있습니다. 원본 파일과 편집 중인 탭은 변경하지 않습니다.", "Conversion may remove formatting or objects. Your original file and this tab will stay unchanged.")}</p>
            <div className="flex justify-end gap-2">
              <button type="button" autoFocus className="toolbar-btn" onClick={()=>setCopyRequest(undefined)}>{t("취소", "Cancel")}</button>
              <button type="button" className="toolbar-btn" onClick={()=>{
                setCopyRequest(undefined); void handleSave({convertCopy:true,forceSaveAs:true});
              }}>{t("변환 사본 저장", "Save converted copy")}</button>
            </div>
          </div>
        </div>
      )}

      {conflict && conflict.doc === activeDoc && <Suspense fallback={null}>
        <ConflictDialog doc={conflict.doc} source={iosSource?.bytes ?? diskSources.current.get(conflict.doc.id)}
          selected={conflict.selected}
          close={() => setConflict(undefined)} open={(copy, source) => {
            if (bridgeDoc.current !== conflict.doc) return;
            setConflict(undefined);
            if (copy.dirty) {
              adoptDraft(copy, source, 0);
              rememberSource(copy, source);
            }
            void addOpenedDocs([copy], copy.dirty ? undefined : [source])
              .catch(() => notify('error', t('최근 문서 기록 실패', 'Failed to record recent document')));
          }} />
      </Suspense>}
      {activeDoc && keyboard.open && (
        <button
          type="button"
          data-testid="mobile-toolbar-expand-btn"
          aria-pressed={toolbarExpanded}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => setToolbarExpanded((v) => !v)}
          className="sm:hidden fixed right-2 bottom-2 z-50 px-2.5 py-1.5 rounded-full border border-[var(--border)] bg-[var(--surface)]/95 shadow text-xs font-medium text-[var(--text-primary)] backdrop-blur-xs"
        >
          {toolbarExpanded ? t('도구 접기', 'Hide tools') : t('도구 더 보기', 'Show tools')}
        </button>
      )}
      {checkingDocId && activeDoc && checkingDocId === activeDoc.id &&
        <Suspense fallback={<div role="status" className="fixed bottom-10 inset-x-0 text-center">{t('검사 도구를 여는 중…', 'Opening document check…')}</div>}>
          <SubmissionCheck
            doc={activeDoc}
            onClose={() => setCheckingDocId(null)}
            onJump={(target) => reviewLocation(target, { keepSubmissionOpen: true })}
            onCompareLayout={() => { setCheckingDocId(null); setPrintOpen('compare'); }}
          />
        </Suspense>}

      {/* Agent Inspector & Patch Drawer */}
      {activeDoc && agentOpen && (
        <Suspense fallback={null}><AgentDrawer
          open={agentOpen}
          doc={activeDoc}
          onClose={() => setAgentOpen(false)}
          onApplyDocument={(nextDoc, summary) => {
            setDocs((prev) => prev.map((d) => (d.id === activeDoc.id ? nextDoc : d)));
            notify('ok', summary);
          }}
        /></Suspense>
      )}

      {/* Print Preview & Settings Modal */}
      {precise && activeDoc === precise.doc && (!precise.output || precise.output === proof.current) && (
        <Suspense fallback={null}>
          <PreciseEditor doc={activeDoc} initialPage={precise.page ?? 0}
            output={precise.output}
            onClose={() => setPrecise(undefined)}
            onOpen={({ doc, source, output }) => {
              const copy = { ...doc, name: activeDoc.name.replace(/\.[^./]+$/, '') + t('-정밀편집.', "-precise.") + source.format,
                nativePath: undefined, nativeHandle: undefined };
              setPrecise(undefined);
              if (output) proof.attach(output, copy);
              void addOpenedDocs([copy], [source.bytes]).catch(() => notify('error', t('최근 문서에 사본을 기록하지 못했습니다.', "Could not add the copy to recent documents.")));
            }}/>
        </Suspense>
      )}
      {activeDoc && printOpen && (
        <Suspense fallback={null}><PrintModal
          key={activeDoc.id}
          open
          initialApplication={printOpen === 'application'}
          initialCompare={printOpen === 'compare'}
          paired={printOpen === 'pair'}
          pinned={proof.current}
          stale={!!authoritative && proof.stale}
          beforeOutput={proof.pin?.before}
          onPin={proof.attach}
          doc={activeDoc}
          onClose={() => setPrintOpen(false)}
        /></Suspense>
      )}

      {comparison?.id === activeId && !checkingDocId && !proModalOpen && !printOpen && !precise &&
        <SaveComparisonPanel comparison={comparison} onDismiss={dismissComparison} onJump={reviewLocation} />}

      {batchState.open && (
        <Suspense fallback={null}>
          <BatchModal
            open={batchState.open}
            initialOperation={batchState.operation}
            initialFiles={batchState.files}
            openDocs={docs}
            onClose={() => setBatchState((prev) => ({ ...prev, open: false }))}
            onNotify={notify}
          />
        </Suspense>
      )}

      {/* Third-Party Open Source Licenses Modal */}
      {fontOpen && <Suspense fallback={null}><DocumentFonts activeDoc={activeDoc} onClose={() => setFontOpen(false)} /></Suspense>}
      {licenseOpen && <LicenseModal onClose={() => setLicenseOpen(false)} />}

      {/* Drag Overlay */}
      {draggingOver && (
        <div className="fixed inset-0 z-50 bg-blue-950/35 backdrop-blur-[1px] flex items-center justify-center p-6 pointer-events-none">
          <div className="px-6 py-5 rounded-xl bg-[var(--surface)] border-2 border-dashed border-[var(--accent)] shadow-lg text-center">
            <p className="text-base font-semibold text-[var(--text-primary)]">
              {t("문서를 놓아서 바로 열기", "Drop documents to open them")}
            </p>
            <p className="mt-1 text-xs text-[var(--text-secondary)]">
              {t("DOCX · HWPX · HWP · XLSX · CSV · PPTX · PDF · Markdown · 코드", "DOCX · HWPX · HWP · XLSX · CSV · PPTX · PDF · Markdown · Code")}
            </p>
          </div>
        </div>
      )}

      {/* Mobile Store Pro Unlock Modal (hidden in open-source builds) */}
      {proModalOpen && entitlement.edition !== 'open-source' && (
        <ProModal
          entitlement={entitlement}
          billing={billing}
          onNotify={notify}
          onClose={closePro}
        />
      )}

      {/* Toast Notification */}
      {toast && (
        <div
          role="status"
          data-testid="toast"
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
