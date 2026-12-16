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
} from 'lucide-react';
import type { DocumentFormat, DocumentPayload, OpenDocument } from './types/document';
import {
  createSampleDocument,
  openDocumentFromBytes,
  serializeDocumentToBytes,
  type SampleTemplateKey,
} from './formats';
import { getFormatMeta, getExtension, replaceExtension, suggestEditedCopyName } from './formats/registry';
import { convertDocumentToTarget, type ConversionTarget } from './formats/convert';
import { createWorkbookBaseline, inspectXlsxPreservedFeatures } from './formats/xlsxInPlace';
import { extractPdfPagesTextBrowser } from './platform/pdfBrowser';
import {
  isIosTauriRuntime,
  updateIosOriginal,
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
import { readWorkspaceDoc, type RecentDoc } from './platform/storage';
import { useWorkspace } from './hooks/useWorkspace';
import {
  isProFeatureAllowed,
  resolveEntitlementState,
  syncMobileProEntitlement,
  type ProEntitlementState,
  type ProFeatureId,
} from './platform/pro';
import { initMobileBillingBridge } from './platform/mobileBillingBridge';
import { FormatBadge } from './components/FormatBadge';
import { WelcomeView } from './components/WelcomeView';
import { AgentDrawer } from './components/AgentDrawer';
import { ConvertMenu } from './components/ConvertMenu';
import { OutputPane } from './components/OutputPane';
import { useOutputPin } from './hooks/useOutputPin';
import { PrintModal } from './components/PrintModal';
import { supportsOriginalApp, type ApplicationOutput } from './platform/originalRender';
import { DocumentFonts } from './components/DocumentFonts';
import { LicenseModal, ProModal } from './components/AppModals';
import {
  applyPatchOps,
  diffDocuments,
  inspectDocument,
  readDocumentSlice,
  searchDocument,
  validateDocument,
  type AgentPatchOp,
} from './agent/engine';
const PreciseEditor = lazy(() => import('./components/PreciseEditor').then(m => ({ default: m.PreciseEditor })));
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
  const saving = useRef(false);
  const workspace = useWorkspace(docs, activeId, saving);
  const { record, flush, adoptDraft, live } = workspace;
  const recentDocs = workspace.prefs.hidden ? [] : workspace.recentDocs;
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [sidebarSide, setSidebarSide] = useState<'left' | 'right'>('left');
  const [dark, setDark] = useState(false);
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
  const diskSnapshots = useRef(new WeakMap<Uint8Array, Uint8Array>());
  const [busy, setBusy] = useState(false);
  const [opening, setOpening] = useState(false);
  const [openError, setOpenError] = useState<string>();
  const choosingFiles = useRef(false);
  const openQueue = useRef(Promise.resolve());
  const [findOpen, setFindOpen] = useState(false);
  const [agentOpen, setAgentOpen] = useState(false);
  const [printOpen, setPrintOpen] = useState<boolean | 'application' | 'compare' | 'pair'>(false);
  const [precise, setPrecise] = useState<{ doc: OpenDocument; output?: ApplicationOutput; page?: number }>();
  const [fontOpen, setFontOpen] = useState(false);
  useEffect(() => {
    const show = () => setFontOpen(true);
    window.addEventListener('opendocs:fonts', show);
    return () => window.removeEventListener('opendocs:fonts', show);
  }, []);
  const [licenseOpen, setLicenseOpen] = useState(false);
  const [entitlement, setEntitlement] = useState<ProEntitlementState>(() =>
    resolveEntitlementState(),
  );
  const [proModalOpen, setProModalOpen] = useState(false);
  const [externalChangedId, setExternalChangedId] = useState<string | null>(null);
  const mtimeByDocIdRef = useRef<Record<string, number>>({});

  const activeDoc = docs.find((d) => d.id === activeId) ?? null;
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
  }, [dark]);

  const requestFeature = useCallback((feature: ProFeatureId) => {
    if (isProFeatureAllowed(entitlement, feature)) return true;
    setProModalOpen(true);
    return false;
  }, [entitlement]);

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
            await record(d, {
              id: d.id,
              name: d.name,
              format: d.format,
              bytes: b,
              updatedAt: d.updatedAt,
              fileSize: b.byteLength,
            });
          }
        }
      }
    },
    [record],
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
    async (item: RecentDoc, version?: number) => {
      const existing = docs.find(d => d.id === item.id);
      if (existing && version === undefined) {
        setActiveId(existing.id);
        setSidebarOpen(false);
        return;
      }
      try {
        setBusy(true);
        const rec = await readWorkspaceDoc(item.id, version);
        const copy = version !== undefined;
        const doc = await openDocumentFromBytes(copy ? '복원본-' + rec.name : rec.name, rec.bytes, {
          id: copy ? undefined : rec.id, forceFormat: rec.format,
        });
        if (copy || rec.draft) {
          doc.dirty = true;
          if (!copy) adoptDraft(doc);
        }
        await addOpenedDocs([doc]);
        if (rec.convertedHangulCopy) {
          notify('ok', '이전 버전의 HWPX 사본입니다. 원본 HWP는 파일 열기로 선택하세요.');
        } else if (doc.dirty) notify('ok', '복구본을 열었습니다. 파일로 보관하려면 저장하세요.');
      } catch (err) {
        notify('error', (err as Error).message || '최근 문서를 불러오지 못했습니다.');
      } finally {
        setBusy(false);
      }
    },
    [docs, addOpenedDocs, adoptDraft, notify],
  );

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
    async (options?: { forceSaveAs?: boolean; targetFormat?: DocumentFormat; convertCopy?: boolean; updateOriginal?: boolean }) => {
      if (!activeDoc || saving.current) return;
      if (saveChoice.current?.open) return;
      if (iosSource && activeDoc.dirty && !options?.forceSaveAs && !options?.targetFormat &&
          !options?.convertCopy && !options?.updateOriginal) {
        saveChoice.current?.showModal();
        return;
      }
      if (options?.targetFormat && options.targetFormat !== activeDoc.format &&
          !requestFeature('cross_format_convert')) return;
      saving.current = true;
      let checkingForm = layoutLocked || (activeDoc.payload.kind === 'rich' && activeDoc.payload.data.formMode);
      try {
        setBusy(true);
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
            ? {bytes:(await convertDocumentToTarget(activeDoc,'hwpx')).bytes,actualFormat:'hwpx' as const}
            : await serializeDocumentToBytes(activeDoc,options?.targetFormat,{
                allowRebuild:options?.convertCopy, onFit: note=>{fitNotice=note;},
              });
        checkingForm = false;
        const richSaved = !unchangedOriginal && !protectOriginalDoc && payload.kind === 'rich'
          ? await openDocumentFromBytes(activeDoc.name,bytes,{forceFormat:actualFormat}) : undefined;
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
          throw Error('원본과 형식 또는 이름이 다릅니다. 사본으로 저장하세요.');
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
          expectedBytes: !protectOriginalDoc && actualFormat === activeDoc.format && original
            ? diskSnapshots.current.get(original) ?? original : undefined,
        });
        if (options?.updateOriginal) iosSources.current.set(activeDoc.id, { name: savedName, bytes });
        if (iosCopy && iosSource) {
          notify('ok', savedName + ' 사본을 내보냈습니다. 이 탭의 편집 내용은 유지됩니다.' + (fitNotice ? ' · ' + fitNotice : ''));
          return;
        }
        if (original && ((nativePath && nativePath === activeDoc.nativePath) ||
            (handle && handle === activeDoc.nativeHandle))) {
          diskSnapshots.current.set(original, bytes);
        }
        if (protectOriginalDoc) {
          notify('ok', savedName + (wrongHangulExtension && !options?.targetFormat
            ? ' 실제 파일 형식으로 사본 저장 완료' : ' 변환 사본 저장 완료'));
          return;
        }

        await record(activeDoc, {
          id: activeDoc.id,
          name: savedName,
          format: actualFormat,
          bytes,
          updatedAt: Date.now(),
          fileSize: bytes.byteLength,
        });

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
                      originalBaseline: createWorkbookBaseline(d.payload.data.sheets),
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
        if (nativePath) {
          const st = await statNativeFile(nativePath);
          if (st) mtimeByDocIdRef.current[activeDoc.id] = st.mtimeMs;
        }
        const result = options?.updateOriginal ? ' 원본에 저장했습니다.' : ios ? ' 파일 앱으로 내보냈습니다.' : ' 저장 완료';
        notify('ok', savedName + result + (fitNotice ? ' · ' + fitNotice : ''));
      } catch (err) {
        if ((err as DOMException)?.name === 'AbortError') return;
        // A failed preflight for superseded text must not contradict the
        // new layout result. Actual file-write errors are always reported.
        if (checkingForm && bridgeDoc.current?.payload !== activeDoc.payload) return;
        const message = (err as Error).message || '저장 중 오류가 발생했습니다.';
        if (!layoutLocked && !options?.convertCopy && message.includes('변환 사본')) {
          setCopyRequest({id:activeDoc.id,reason:message});
        } else notify('error',message);
      } finally {
        saving.current = false;
        setBusy(false);
      }
    },
    [activeDoc, notify, record, layoutLocked, requestFeature, ios, iosSource],
  );

  const handleConvert = useCallback(
    async (target: ConversionTarget) => {
      if (!activeDoc) return;
      if (target !== activeDoc.format && !requestFeature('cross_format_convert')) return;
      try {
        setBusy(true);
        const pdfExtractedPages =
          activeDoc.payload.kind === 'pdf' && target !== 'pdf'
            ? await extractPdfPagesTextBrowser(activeDoc.payload.data.sourceBytes)
            : undefined;
        if (target === 'pdf' && authoritative && !proof.current) {
          setPrintOpen('application');
          return;
        }
        const { bytes, extension, mimeType } = target === 'pdf' && proof.current
          ? { bytes: proof.current.pdf, extension: 'pdf', mimeType: 'application/pdf' }
          : await convertDocumentToTarget(activeDoc, target, { pdfExtractedPages });
        const targetName = replaceExtension(activeDoc.name, extension);
        const { savedName } = await saveBytesToDisk(targetName, bytes, {
          forceSaveAs: true,
          protectedPath: activeDoc.nativePath,
          protectedHandle: activeDoc.nativeHandle,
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
    [activeDoc, requestFeature, notify, authoritative, proof.current],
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
      if (activeDoc.dirty && !(await flush(activeDoc))) return;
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
      if (!live.current.includes(activeDoc)) return;
      const stored = await record(activeDoc, { id: activeDoc.id, name: reopened.name, format: reopened.format,
        updatedAt: Date.now(), bytes: loaded.bytes, fileSize: loaded.bytes.byteLength });
      if (activeDoc.dirty && !stored) return;
      setDocs(prev => prev.map(d => d === activeDoc ? reopened : d));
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
  }, [activeDoc, notify, flush, live, record]);

  // Expose live structured Agent Automation Bridge on window.__OPENDOCS_AGENT__
  useEffect(() => {
    const win = window as unknown as Record<string, unknown>;
    win.__OPENDOCS_AGENT__ = {
      version: '0.2.0',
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
      inspect: () => (bridgeDoc.current ? inspectDocument(bridgeDoc.current) : null),
      read: (format: 'markdown' | 'json' | 'text' = 'markdown') =>
        bridgeDoc.current ? readDocumentSlice(bridgeDoc.current, { format }) : null,
      search: (query: string) => (bridgeDoc.current ? searchDocument(bridgeDoc.current, query) : []),
      validate: () => (bridgeDoc.current ? validateDocument(bridgeDoc.current) : null),
      applyOps: (ops: AgentPatchOp[]) => {
        const current = bridgeDoc.current;
        if (!current) throw new Error('열린 문서가 없습니다.');
        const res = applyPatchOps(current, ops);
        // Multiple calls in one script can run before React commits its render.
        bridgeDoc.current = res.document;
        setDocs((prev) => prev.map((d) => (d.id === current.id ? res.document : d)));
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
            onClick={() => {
              setSidebarSide('left');
              setSidebarOpen((v) => (sidebarSide === 'left' ? !v : true));
            }}
            className="toolbar-icon-btn max-sm:w-11 max-sm:h-11"
            aria-expanded={sidebarOpen && sidebarSide === 'left'}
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
              {activeDoc.dirty && (autosaveStatus === 'saved'
                ? <CheckCircle2 role="img" aria-label="기기에 임시 저장됨" className="size-3.5 shrink-0 text-[var(--accent)]" />
                : <span className="w-1.5 h-1.5 rounded-full bg-[var(--accent)] shrink-0" />)}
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
              {lockAvailable && (
                <button type="button" data-testid="layout-lock" aria-pressed={layoutLocked}
                  aria-label="원본 고정" onClick={toggleLayoutLock} disabled={busy || (!layoutLocked && activeDoc.dirty)}
                  className={`toolbar-btn shrink-0 gap-1 disabled:opacity-50 ${layoutLocked?'active':''}`}
                  title={!layoutLocked && activeDoc.dirty?'현재 편집을 저장한 뒤 다시 켤 수 있습니다.':layoutLocked?'원본 고정 중 · 배치를 바꾸려면 고정을 해제하세요.':'원본 고정 켜기'}>
                  {layoutLocked?<LockKeyhole className="w-4 h-4"/>:<LockKeyholeOpen className="w-4 h-4"/>}
                  <span className="hidden md:inline">{layoutLocked?'원본 고정':'고정 해제됨'}</span>
                </button>
              )}
              {canUseOriginalApp && layoutLocked && (
                <button type="button" data-testid="precise-edit" disabled={busy || (!!authoritative && !proof.current)}
                  aria-label="정밀 편집" title="인쇄 화면에서 수정한 부분만 바뀌는지 확인하며 편집"
                  className="toolbar-btn shrink-0 gap-1 max-sm:min-h-11"
                  onClick={() => setPrecise({ doc: activeDoc, output: proof.current })}>
                  <ScanText className="w-4 h-4"/><span className="hidden xl:inline">정밀 편집</span>
                </button>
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
              {(canUseOriginalApp || compareEdits) && (
                <div className="hidden lg:block">
                  <button type="button" data-testid={compareEdits ? 'compare-edits' : 'original-render-btn'} className="toolbar-btn gap-1"
                    onClick={() => setPrintOpen(compareEdits ? 'compare' : 'application')}
                    title={compareEdits ? '이 기기에서 마지막 저장본과 편집본 비교' : '원본 앱에서 출력하거나 출력 파일 열기'}>
                    {compareEdits ? <><Columns2 size={16} />양식 비교</> : <><FileOutput size={16} />원본 앱</>}
                  </button>
                </div>
              )}
              {proof.pin && !proof.pin.visible && (
                <button type="button" data-testid="show-output" className="toolbar-btn gap-1 hidden sm:flex"
                  onClick={proof.toggle} title="고정한 출력 보기">
                  <FileOutput size={15}/><span className="hidden lg:inline">출력 보기</span>
                </button>
              )}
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
                <span>{ios && !(iosSource && activeDoc.dirty) ? '파일에 저장' : '저장'}</span>
              </button>
              <button
                type="button"
                onClick={() => void handleSave({ forceSaveAs: true })}
                disabled={busy}
                className="toolbar-icon-btn mobile-desktop-action"
                title={ios ? '사본 저장' : '다른 이름으로 저장 (Cmd/Ctrl+Shift+S)'}
                aria-label={ios ? '사본 저장' : '다른 이름으로 저장'}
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
            <aside
              className={`fixed lg:static inset-y-0 z-40 w-72 max-w-[calc(100%-2rem)] safe-top safe-bottom bg-[var(--surface)] flex flex-col shrink-0 shadow-lg lg:shadow-none ${
                sidebarSide === 'right'
                  ? 'right-0 border-l border-[var(--border)] lg:left-0 lg:right-auto lg:border-l-0 lg:border-r'
                  : 'left-0 border-r border-[var(--border)]'
              }`}
            >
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
                      최근 문서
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
                          {rec.draft && <span className="shrink-0 text-[var(--accent)]">복구</span>}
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
                <button type="button" onClick={() => { setSidebarOpen(false); setFontOpen(true); }}
                  className="w-full flex items-center gap-2 px-2 py-1.5 min-h-9 max-sm:min-h-11 rounded-md text-xs hover:bg-[var(--surface-muted)]">
                  <Type size={15} />문서 글꼴
                </button>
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
        <main className={`flex-1 min-w-0 min-h-0 flex flex-col overflow-hidden ${proof.pin?.visible ? 'max-lg:invisible' : ''}`}>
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
          {failedDraft && (
            <div role="alert" data-testid="draft-error" className="flex flex-wrap items-center gap-x-3 shrink-0 border-b border-amber-400 bg-amber-50 text-amber-950 px-3 py-1 text-xs">
              <p className="min-w-36 flex-1 py-1">임시 저장 실패. {failedDraft === activeDoc
                ? workspace.draftIssue(failedDraft) ?? '이 탭을 닫기 전에 파일로 저장해 주세요.'
                : '다른 탭에 저장되지 않은 내용이 있습니다.'}</p>
              {failedDraft === activeDoc ?
                <button className="min-h-10 font-semibold" onClick={() => void handleSave({ forceSaveAs: true })}>다른 이름으로 저장</button> :
                <button className="min-h-10 font-semibold" onClick={() => setActiveId(failedDraft.id)}>해당 탭 열기</button>}
              <button className="min-h-10 font-semibold" onClick={() => void flush(failedDraft)}>재시도</button>
              {failedDraft === activeDoc && <button className="min-h-10" onClick={() => {
                setClosing(failedDraft);
                discard.current?.showModal();
              }}>변경 버리기</button>}
            </div>
          )}
          {workspace.error && (
            <div role="alert" className="flex shrink-0 items-center gap-2 border-b border-amber-400 bg-amber-50 text-amber-950 px-3 text-xs">
              <p className="flex-1 py-2">{workspace.error}</p>
              <button className="size-11 grid place-items-center" aria-label="저장소 알림 닫기" onClick={() => workspace.setError('')}><X className="w-4 h-4" /></button>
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
              prefs={workspace.prefs}
              onPreferences={workspace.updatePreferences}
              onOpenRecent={(rec, version) => void handleOpenRecent(rec, version)}
              onDeleteRecent={workspace.remove}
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
                  onSelectSlide={selectPresentationSlide}
                  findOpen={findOpen}
                  onFindOpenChange={setFindOpen}
                />
              ) : (
                <PdfEditor
                  requestAdvancedTools={() => requestFeature('pdf_signature_and_extract')}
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
        {activeDoc && proof.pin?.visible && (
          <OutputPane key={activeDoc.id} control={proof} onChoose={() => setPrintOpen('application')}
            onEdit={layoutLocked && !busy ? page => setPrecise({ doc: activeDoc, page, output: proof.current }) : undefined}
            onCompare={() => setPrintOpen('pair')} />
        )}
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
            onClick={() => {
              if (proof.pin?.visible) proof.toggle();
              setFindOpen(v => !v);
            }}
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
          {(canUseOriginalApp || compareEdits) && (
            <button type="button" onClick={() => proof.pin ? proof.toggle() : setPrintOpen(compareEdits ? 'compare' : 'application')}
              className="mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] text-[var(--text-secondary)]">
              {compareEdits ? <Columns2 size={16} /> : <FileOutput size={16} />}
              <span>{proof.pin ? (proof.pin.visible ? '편집으로' : '출력 보기') : compareEdits ? '양식 비교' : '원본 앱'}</span>
            </button>
          )}
          <button
            type="button"
            onClick={() => void handleSave({ forceSaveAs: true })}
            disabled={busy}
            className="mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] text-[var(--text-secondary)] disabled:opacity-40"
            title={ios ? '사본 저장' : '다른 이름으로 저장'}
          >
            <SaveAll className="w-4 h-4" />
            <span>{ios ? '사본 저장' : '다른 이름'}</span>
          </button>
          <button
            type="button"
            onClick={() => {
              setSidebarSide('right');
              setSidebarOpen((v) => (sidebarSide === 'right' ? !v : true));
            }}
            className="mobile-action-btn flex-1 flex flex-col items-center justify-center gap-0.5 text-[11px] text-[var(--text-secondary)]"
            title="문서 목록 및 추가 도구"
            aria-expanded={sidebarOpen && sidebarSide === 'right'}
          >
            <Menu className="w-4 h-4" />
            <span>더 보기</span>
          </button>
        </nav>
      )}

      {iosSource && <dialog key={activeId} ref={saveChoice} aria-labelledby="ios-save-title" aria-describedby="ios-save-detail"
        className="m-auto w-[calc(100%-2rem)] max-w-sm rounded-xl bg-[var(--surface)] p-5 text-sm text-[var(--text-primary)] backdrop:bg-black/40">
        <h2 id="ios-save-title" className="font-semibold text-base">어디에 저장할까요?</h2>
        <p id="ios-save-detail" className="my-3 break-words">원본을 바꾸려면 파일 앱에서 ‘{iosSource.name}’을 다시 선택하세요. 열었을 때와 내용이 같을 때만 저장합니다.</p>
        <button type="button" className="block min-h-11 w-full rounded-lg bg-[var(--accent)] text-white font-semibold"
          onClick={() => { saveChoice.current?.close(); void handleSave({ forceSaveAs: true }); }}>사본 저장</button>
        <button type="button" className="block min-h-11 w-full font-semibold"
          onClick={() => { saveChoice.current?.close(); void handleSave({ updateOriginal: true }); }}>원본 선택 후 저장</button>
        <button type="button" className="block min-h-11 w-full text-[var(--text-secondary)]"
          onClick={() => saveChoice.current?.close()}>취소</button>
      </dialog>}

      <dialog ref={discard} aria-labelledby="discard-title" onClose={() => setClosing(undefined)}
        className="m-auto w-[calc(100%-2rem)] max-w-sm rounded-xl bg-[var(--surface)] p-5 text-sm text-[var(--text-primary)] backdrop:bg-black/40">
        <h2 className="font-semibold" id="discard-title">저장하지 않고 닫을까요?</h2>
        <p className="mt-3 break-words">‘{closing?.name}’의 마지막 저장 이후 변경사항은 복구할 수 없습니다.</p>
        <div className="mt-4 flex justify-end gap-2">
          <button className="toolbar-btn min-h-11" onClick={() => discard.current?.close()}>계속 편집</button>
          <button className="min-h-11 px-3 rounded bg-rose-700 text-white" onClick={() => {
            if (closing) void closeDoc(closing.id, closing);
            discard.current?.close();
          }}>저장하지 않고 닫기</button>
        </div>
      </dialog>

      {copyRequest && copyRequest.id === activeDoc?.id && (
        <div className="fixed inset-0 z-[120] bg-black/35 flex items-center justify-center p-4">
          <div role="alertdialog" aria-modal="true" aria-labelledby="conversion-title" className="p-5 w-full max-w-md rounded-xl shadow-xl bg-[var(--surface)]">
            <h2 id="conversion-title" className="font-semibold">변환 사본으로 저장할까요?</h2>
            <p className="text-sm my-3">{copyRequest.reason} 변환하면 일부 서식이나 개체가 사라질 수 있습니다. 원본 파일과 편집 중인 탭은 변경하지 않습니다.</p>
            <div className="flex justify-end gap-2">
              <button type="button" autoFocus className="toolbar-btn" onClick={()=>setCopyRequest(undefined)}>취소</button>
              <button type="button" className="toolbar-btn" onClick={()=>{
                setCopyRequest(undefined); void handleSave({convertCopy:true,forceSaveAs:true});
              }}>변환 사본 저장</button>
            </div>
          </div>
        </div>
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
      {precise && activeDoc === precise.doc && (!precise.output || precise.output === proof.current) && (
        <Suspense fallback={null}>
          <PreciseEditor doc={activeDoc} initialPage={precise.page ?? 0}
            output={precise.output}
            onClose={() => setPrecise(undefined)}
            onOpen={({ doc, source, output }) => {
              const copy = { ...doc, name: activeDoc.name.replace(/\.[^./]+$/, '') + '-정밀편집.' + source.format,
                nativePath: undefined, nativeHandle: undefined };
              setPrecise(undefined);
              if (output) proof.attach(output, copy);
              void addOpenedDocs([copy], [source.bytes]).catch(() => notify('error', '최근 문서에 사본을 기록하지 못했습니다.'));
            }}/>
        </Suspense>
      )}
      {activeDoc && printOpen && (
        <PrintModal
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
        />
      )}

      {/* Third-Party Open Source Licenses Modal */}
      {fontOpen && <DocumentFonts onClose={() => setFontOpen(false)} />}
      {licenseOpen && <LicenseModal onClose={() => setLicenseOpen(false)} />}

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
        <ProModal
          entitlement={entitlement}
          onUpdateEntitlement={setEntitlement}
          onNotify={notify}
          onClose={() => setProModalOpen(false)}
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
