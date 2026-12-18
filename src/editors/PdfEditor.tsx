import { findPdfHits, type PdfHit } from './pdf/pdfSearch';
import { ScanDialog } from './pdf/ScanDialog';
import { SignatureVault } from './pdf/SignatureVault';
import { isAppleScanAvailable } from '../platform/photoOcr';
import { t } from '../i18n';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { usePinchZoom } from '../hooks/usePinchZoom';
import { useElementSize } from '../hooks/useElementSize';
import { pdfResources } from '../platform/pdfResources';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { PDFDocument } from 'pdf-lib';
import {
  MousePointer2,
  Type,
  Highlighter,
  PenTool,
  StickyNote,
  Eraser,
  RotateCw,
  Trash2,
  FilePlus2,
  FileInput,
  ZoomIn,
  ZoomOut,
  ArrowUp,
  ArrowDown,
  Undo2,
  Redo2,
  Search,
  Stamp,
  Scissors,
  ShieldAlert,
  X,
  Upload,
} from 'lucide-react';
import type { PdfModel, PdfPageItem } from '../types/document';
import { PdfOriginalEditor } from './pdf/PdfOriginalEditor';
import { PdfRedactionPanel } from './pdf/PdfRedactionPanel';
import { originalPdfBytes } from '../formats/pdfOriginal';
import { serializePdf, splitPdfBytes } from '../formats/pdf';
import { type PiiCategory, type RedactionBox } from '../formats/pdfPii';
import { redactPdfBytes, scanPdfPiiBytes, type RedactionResult } from '../formats/pdfRedaction';
import { saveBytesToDisk } from '../platform/fileSystem';
import { pdfAcroFormCandidates, type FormCandidate } from '../platform/formCandidates';
import { listenJump } from '../platform/documentJump';
import { loadDocViewState, saveDocViewState } from '../platform/docViewState';
import { SmartFormGenericModal } from './SmartFormGenericModal';
import { parseOrderedPageNumbers } from '../platform/printPageRange';
import { useUndoHistory } from '../hooks/useHistory';
import { FindBar } from '../components/FindBar';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorkerUrl;

interface PdfEditorProps {
  requestAdvancedTools: (resume?: () => void) => boolean;
  docId: string;
  resumeEnabled?: boolean;
  docName?: string;
  nativePath?: string;
  startOcr?: boolean;
  model: PdfModel;
  onChange: (next: PdfModel) => void;
  findOpen: boolean;
  onFindOpenChange: (open: boolean) => void;
}

import { PdfPageThumbnail, PdfPageView, type PdfTool } from './pdf/PdfPageViews';

const ANNOT_COLORS = ['#DC2626', '#1D4ED8', '#059669', '#FACC15', '#18181B'];
const SIG_INK_COLORS = ['#18181B', '#1D4ED8', '#DC2626'];

export function PdfEditor({
  requestAdvancedTools,
  docId,
  resumeEnabled = true,
  docName,
  nativePath,
  startOcr,
  model,
  onChange,
  findOpen,
  onFindOpenChange,
}: PdfEditorProps) {
  const savedView = useMemo(() => (resumeEnabled ? loadDocViewState(docId) : undefined), [docId, resumeEnabled]);
  const history = useUndoHistory(model, onChange, docId);
  const [editingOriginal,setEditingOriginal] = useState(false);
  const [renderError,setRenderError] = useState('');
  const [pdfDoc, setPdfDoc] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [activePageId, setActivePageId] = useState<string>(() =>
    savedView?.activePageId && model.pages.some((p) => p.id === savedView.activePageId)
      ? savedView.activePageId
      : (model.pages[0]?.id ?? ''),
  );
  const [tool, setTool] = useState<PdfTool>('select');
  const [color, setColor] = useState('#DC2626');
  const [zoom, setZoom] = useState(() =>
    typeof savedView?.zoom === 'number' && savedView.zoom >= 0.5 && savedView.zoom <= 2.0 ? savedView.zoom : 1.0,
  );
  const [searchQuery, setSearchQuery] = useState('');
  const [selection, setSelection] = useState<{id: string; index: number}>();
  const [acroFields, setAcroFields] = useState<FormCandidate[]>([]);
  const [pageTexts, setPageTexts] = useState(new Map<string, {text: string}>());
  const batch = useRef(new Map<string, {text: string}>());
  const timer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined);
  const searching = findOpen && !!searchQuery.trim();
  const rememberText = useCallback((pageId: string, text: string) => {
    batch.current.set(pageId, {text});
    if (timer.current !== undefined) return;
    timer.current = setTimeout(() => {
      timer.current = undefined;
      const added = batch.current;
      batch.current = new Map();
      setPageTexts(prev => new Map([...prev, ...added]));
    }, 60);
  }, []);
  useEffect(() => {
    setPageTexts(new Map());
    setSelection(undefined);
    return () => {
      clearTimeout(timer.current);
      timer.current = undefined;
      batch.current.clear();
    };
  }, [searching, pdfDoc]);
  useEffect(() => {
    const ids = new Set(model.pages.map(p => p.id));
    setPageTexts(prev => [...prev.keys()].some(id => !ids.has(id))
      ? new Map([...prev].filter(([id]) => ids.has(id))) : prev);
  }, [model.pages]);
  const pendingPreview = useRef<{ model: PdfModel; bytes: Uint8Array } | null>(null);
  const [selectedAnnotId, setSelectedAnnotId] = useState<string | null>(() =>
    savedView?.selectedAnnotId && model.annotations.some((a) => a.id === savedView.selectedAnnotId)
      ? savedView.selectedAnnotId
      : null,
  );
  const [scanPage, setScanPage] = useState<number | null>(startOcr && isAppleScanAvailable() ? 0 : null);
  useEffect(() => {
    setScanPage(startOcr && isAppleScanAvailable() ? 0 : null);
  }, [docId, startOcr]);
  const [signatureModalOpen, setSignatureModalOpen] = useState(false);
  const [sigTab, setSigTab] = useState<'draw' | 'upload'>('draw');
  const [sigInkColor, setSigInkColor] = useState('#18181B');
  const [sigHasStroke, setSigHasStroke] = useState(false);
  const [sigUploadedUrl, setSigUploadedUrl] = useState<string | null>(null);
  const [extractModalOpen, setExtractModalOpen] = useState(false);
  const [extractSpec, setExtractSpec] = useState('1');
  const [extractError, setExtractError] = useState<string | null>(null);
  const [extractBusy, setExtractBusy] = useState(false);
  const [redactOpen, setRedactOpen] = useState(false);
  const [redactBusy, setRedactBusy] = useState(false);
  const [redactionBoxes, setRedactionBoxes] = useState<RedactionBox[]>([]);
  const [redactResult, setRedactResult] = useState<RedactionResult | null>(null);

  const sigCanvasRef = useRef<HTMLCanvasElement>(null);
  const sigDrawingRef = useRef(false);
  const mergeInputRef = useRef<HTMLInputElement>(null);
  const resultButton = useRef<HTMLButtonElement>(null);
  const scrollerRef = useRef<HTMLDivElement>(null);
  const contentRef = useRef<HTMLDivElement>(null);
  const { width: availableWidth } = useElementSize(scrollerRef);
  const fitWidth = availableWidth > 0 && availableWidth < 600 ? availableWidth : undefined;
  usePinchZoom({
    scrollerRef,
    contentRef,
    currentZoom: zoom,
    minZoom: 0.5,
    maxZoom: 2.0,
    onCommitZoom: setZoom,
  });

  useEffect(() => {
    let cancelled = false;
    let task: ReturnType<typeof pdfjsLib.getDocument> | undefined;
    setRenderError('');
    setPdfDoc(null);
    // Only the next preview of this exact model can use the validated bytes.
    // Undo, save and export must still resolve their own version of the PDF.
    const preview = pendingPreview.current;
    pendingPreview.current = null;
    const source = preview?.model === model ? Promise.resolve(preview.bytes) : originalPdfBytes(model);
    void source.then(async bytes => {
      if (cancelled) return;
      task = pdfjsLib.getDocument({ data: Uint8Array.from(bytes), ...pdfResources() });
      const loaded = await task.promise;
      if (!cancelled) setPdfDoc(loaded);
    }).catch(e => {
      if (!cancelled) setRenderError(e instanceof Error ? e.message : t('PDF를 표시할 수 없습니다.', 'Cannot display PDF.'));
    });
    return () => {
      cancelled = true;
      task?.destroy().catch(() => {});
    };
  }, [model.sourceBytes, model.replacements]);

  useEffect(() => {
    if (!model.pages.some((p) => p.id === activePageId) && model.pages[0]) {
      setActivePageId(model.pages[0].id);
    }
  }, [model.pages, activePageId]);

  const hitCache = useMemo(() => new WeakMap<{text: string}, PdfHit[]>(), [searchQuery]);
  const results = useMemo(() => {
    const pages = new Map<string, {page: number; text: string; hits: PdfHit[]; first: number}>();
    let count = 0;
    if (searching) model.pages.forEach(({id}, i) => {
      const entry = pageTexts.get(id);
      if (!entry) return;
      const hits = hitCache.get(entry) ?? findPdfHits(entry.text, searchQuery);
      hitCache.set(entry, hits);
      if (hits.length) pages.set(id, {page: i+1, text: entry.text, hits, first: count});
      count += hits.length;
    });
    return { pages, count };
  }, [model.pages, pageTexts, searchQuery, searching, hitCache]);
  const selected = selection && results.pages.get(selection.id)?.hits[selection.index] ? selection : undefined;
  const activeMatchIdx = selected ? results.pages.get(selected.id)!.first + selected.index : 0;
  const chooseMatch = (delta: number) => {
    const target = (activeMatchIdx + delta + results.count) % results.count;
    for (const [id, row] of results.pages) {
      if (target >= row.first && target < row.first + row.hits.length) {
        setSelection({id, index: target - row.first});
        break;
      }
    }
  };
  const jumpToPageId = useCallback((pageId: string) => {
    setActivePageId(pageId);
    const el = scrollerRef.current?.querySelector(`[data-pdf-page-id="${pageId}"]`);
    el?.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }, []);

  useEffect(() => {
    let cancelled = false;
    void pdfAcroFormCandidates(model.sourceBytes).then((fields) => {
      if (!cancelled) setAcroFields(fields);
    });
    return () => { cancelled = true; };
  }, [model.sourceBytes]);

  useEffect(() => {
    if (!resumeEnabled) return;
    saveDocViewState(docId, { zoom, activePageId, selectedAnnotId });
  }, [docId, resumeEnabled, zoom, activePageId, selectedAnnotId]);

  const scrollRestoredRef = useRef(false);
  useEffect(() => {
    if (!resumeEnabled || !pdfDoc || scrollRestoredRef.current) return;
    scrollRestoredRef.current = true;
    const scroller = scrollerRef.current;
    if (!scroller || !savedView) return;
    if (savedView.scrollTop !== undefined || savedView.scrollLeft !== undefined) {
      requestAnimationFrame(() => {
        if (savedView.scrollTop !== undefined) scroller.scrollTop = savedView.scrollTop;
        if (savedView.scrollLeft !== undefined) scroller.scrollLeft = savedView.scrollLeft;
      });
    }
  }, [resumeEnabled, pdfDoc, savedView]);

  useEffect(() => {
    if (!resumeEnabled) return;
    const scroller = scrollerRef.current;
    if (!scroller) return;
    let tmr: number | undefined;
    const onScroll = () => {
      window.clearTimeout(tmr);
      tmr = window.setTimeout(() => {
        saveDocViewState(docId, {
          scrollTop: Math.round(scroller.scrollTop),
          scrollLeft: Math.round(scroller.scrollLeft),
        });
      }, 150);
    };
    scroller.addEventListener('scroll', onScroll, { passive: true });
    return () => { window.clearTimeout(tmr); scroller.removeEventListener('scroll', onScroll); };
  }, [docId, resumeEnabled]);

  useEffect(() => listenJump(({ page, query }) => {
    if (page && Number.isInteger(page) && page >= 1 && page <= model.pages.length) {
      const target = model.pages[page - 1];
      if (target) jumpToPageId(target.id);
    }
    if (query?.trim()) {
      setSearchQuery(query.trim());
      onFindOpenChange(true);
    }
  }), [model.pages, jumpToPageId, onFindOpenChange]);

  const applyAcroFormUpdates = async (updates: Array<{ field: FormCandidate; value: string }>) => {
    const pdf = await PDFDocument.load(model.sourceBytes, { ignoreEncryption: true });
    const form = pdf.getForm();
    for (const { field, value } of updates) {
      if (!field.fieldName) continue;
      try {
        form.getTextField(field.fieldName).setText(value);
      } catch {
        // Ignore incompatible or read-only field
      }
    }
    const nextBytes = await pdf.save({ useObjectStreams: true });
    history.push({ ...model, sourceBytes: nextBytes });
  };

  useEffect(() => {
    if (!selected && results.pages.size) setSelection({id: results.pages.keys().next().value!, index: 0});
  }, [selected, results]);

  useEffect(() => {
    if (selected) setActivePageId(selected.id);
    resultButton.current?.scrollIntoView?.({block:'nearest', inline:'nearest'});
  }, [selected]);

  const activeIdx = Math.max(
    0,
    model.pages.findIndex((p) => p.id === activePageId),
  );

  useEffect(() => {
    if (scanPage !== null || !selectedAnnotId || signatureModalOpen || extractModalOpen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Delete' && e.key !== 'Backspace') return;
      const tag = (e.target as HTMLElement | null)?.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
      e.preventDefault();
      history.push({
        ...model,
        annotations: model.annotations.filter((a) => a.id !== selectedAnnotId),
      });
      setSelectedAnnotId(null);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [scanPage, selectedAnnotId, signatureModalOpen, extractModalOpen, model, history]);

  const insertSignatureAnnotation = (dataUrl: string) => {
    if (!requestAdvancedTools()) return;
    const targetPage = model.pages[activeIdx]?.id ?? model.pages[0]?.id;
    if (!targetPage) return;
    const id = `annot-sig-${Date.now().toString(36)}`;
    history.push({
      ...model,
      annotations: [
        ...model.annotations,
        {
          id,
          pageId: targetPage,
          type: 'signature',
          x: 0.68,
          y: 0.8,
          w: 0.24,
          h: 0.1,
          color: sigInkColor,
          imageDataUrl: dataUrl,
        },
      ],
    });
    setTool('select');
    setSelectedAnnotId(id);
    setSignatureModalOpen(false);
    setSigHasStroke(false);
    setSigUploadedUrl(null);
  };

  const clearSignatureCanvas = () => {
    const canvas = sigCanvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    ctx?.clearRect(0, 0, canvas.width, canvas.height);
    setSigHasStroke(false);
  };

  const handleExtractPages = async () => {
    if (!requestAdvancedTools()) return;
    try {
      setExtractBusy(true);
      setExtractError(null);
      const pageNums = parseOrderedPageNumbers(extractSpec, model.pages.length);
      const fullBytes = await serializePdf(model);
      const extracted = await splitPdfBytes(fullBytes, pageNums);
      const stem = (docName ?? 'document').replace(/\.[^.]+$/, '');
      await saveBytesToDisk(`${stem}-pages.pdf`, extracted, {
        forceSaveAs: true,
        mimeType: 'application/pdf',
      });
      setExtractModalOpen(false);
    } catch (err) {
      if ((err as Error).name !== 'AbortError') {
        setExtractError((err as Error).message || t('페이지 추출에 실패했습니다.', 'Could not extract pages.'));
      }
    } finally {
      setExtractBusy(false);
    }
  };

  const handleScanPii = async (categories: PiiCategory[], customTerms: string[]) => {
    setRedactBusy(true);
    setRedactResult(null);
    setRenderError('');
    try {
      const currentBytes = await serializePdf(model);
      const found = await scanPdfPiiBytes(currentBytes, { categories, customTerms });
      setRedactionBoxes(found);
      if (!found.length) setRenderError(t('선택한 개인정보 항목을 찾지 못했습니다.', 'No matching PII detected.'));
    } catch (e) {
      setRenderError(e instanceof Error ? e.message : t('개인정보 스캔에 실패했습니다.', 'Failed to scan PII.'));
    } finally {
      setRedactBusy(false);
    }
  };

  const runRedaction = async (applyToTab: boolean) => {
    if (!redactionBoxes.length) return;
    setRedactBusy(true);
    setRenderError('');
    try {
      const currentBytes = await serializePdf(model);
      const { pdfKoreanBytes } = await import('../platform/documentFonts');
      const unicodeFontBytes = await pdfKoreanBytes().catch(() => undefined);
      const result = await redactPdfBytes(currentBytes, redactionBoxes, {
        keepSearchableText: true,
        unicodeFontBytes,
      });
      setRedactResult(result);
      if (applyToTab && !model.layoutLocked) {
        const redactedSet = new Set(result.redactedPages);
        const keptAnnotations = model.annotations.filter((a) => {
          const pIdx = model.pages.findIndex(p => p.id === a.pageId);
          return pIdx < 0 || !redactedSet.has(pIdx + 1);
        });
        const newDoc = await PDFDocument.load(result.bytes, { ignoreEncryption: true });
        const nextPages: PdfPageItem[] = Array.from({ length: newDoc.getPageCount() }, (_, idx) => ({
          id: model.pages[idx]?.id ?? `pdf-page-${idx + 1}-${Date.now().toString(36)}`,
          sourceIndex: idx,
          rotation: 0,
        }));
        history.push({
          ...model,
          sourceBytes: result.bytes,
          replacements: undefined,
          pages: nextPages,
          annotations: keptAnnotations,
        });
        setRedactionBoxes([]);
        setTool('select');
      } else if (!applyToTab) {
        const stem = (docName ?? 'document').replace(/\.[^.]+$/, '');
        await saveBytesToDisk(`${stem}-redacted.pdf`, result.bytes, {
          forceSaveAs: true,
          mimeType: 'application/pdf',
        });
        setRedactionBoxes([]);
        setTool('select');
      }
    } catch (e) {
      if ((e as DOMException)?.name !== 'AbortError') {
        setRenderError(e instanceof Error ? e.message : t('영구 가리기에 실패했습니다.', 'Failed to redact PDF.'));
      }
    } finally {
      setRedactBusy(false);
    }
  };

  const rotateActivePage = () => {
    history.push({
      ...model,
      pages: model.pages.map((p, idx) =>
        idx === activeIdx ? { ...p, rotation: (p.rotation + 90) % 360 } : p,
      ),
    });
  };

  const moveActivePage = (dir: -1 | 1) => {
    const target = activeIdx + dir;
    if (target < 0 || target >= model.pages.length) return;
    const nextPages = [...model.pages];
    const [moved] = nextPages.splice(activeIdx, 1);
    nextPages.splice(target, 0, moved);
    history.push({ ...model, pages: nextPages });
  };

  const insertBlankPage = () => {
    const newPage: PdfPageItem = {
      id: `pdf-blank-${Date.now().toString(36)}`,
      sourceIndex: -1,
      rotation: 0,
    };
    const nextPages = [
      ...model.pages.slice(0, activeIdx + 1),
      newPage,
      ...model.pages.slice(activeIdx + 1),
    ];
    history.push({ ...model, pages: nextPages });
    setActivePageId(newPage.id);
  };

  const deleteActivePage = () => {
    if (model.pages.length <= 1) return;
    const removedId = model.pages[activeIdx]?.id;
    const nextPages = model.pages.filter((_, idx) => idx !== activeIdx);
    history.push({
      ...model,
      pages: nextPages,
      annotations: model.annotations.filter((a) => a.pageId !== removedId),
    });
  };

  const handleMergePdf = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const bytes = new Uint8Array(await file.arrayBuffer());
    const extPdf = await PDFDocument.load(bytes, { ignoreEncryption: true });
    const count = extPdf.getPageCount();
    const appended: PdfPageItem[] = Array.from({ length: count }, (_, idx) => ({
      id: `pdf-merged-${Date.now().toString(36)}-${idx}`,
      sourceIndex: idx,
      rotation: 0,
      externalPdfBytes: bytes,
    }));
    history.push({ ...model, pages: [...model.pages, ...appended] });
    e.target.value = '';
  };

  return (
    <div className="flex flex-col h-full min-h-0 relative">
      <FindBar
        open={findOpen}
        onClose={() => {
          onFindOpenChange(false);
          setSearchQuery('');
        }}
        query={searchQuery}
        onQueryChange={query => { setSelection(undefined); setSearchQuery(query); }}
        matchCount={results.count}
        activeMatchIndex={activeMatchIdx}
        onPrev={() => chooseMatch(-1)}
        onNext={() => chooseMatch(1)}
      />

      {scanPage !== null && <ScanDialog model={model} page={scanPage} name={docName} nativePath={nativePath}
        close={()=>setScanPage(null)} />}
      {/* PDF Toolbar */}
      <div className="editor-subbar flex items-center gap-1.5 px-3 py-1.5 border-b border-[var(--border)] bg-[var(--surface)] overflow-x-auto shrink-0">
        <button
          type="button"
          onClick={history.undo}
          disabled={!history.canUndo}
          className="toolbar-icon-btn disabled:opacity-35"
          title={t('실행 취소 (Cmd/Ctrl+Z)', 'Undo (Cmd/Ctrl+Z)')}
          aria-label={t('실행 취소', 'Undo')}
        >
          <Undo2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={history.redo}
          disabled={!history.canRedo}
          className="toolbar-icon-btn disabled:opacity-35"
          title={t('다시 실행 (Cmd/Ctrl+Shift+Z)', 'Redo (Cmd/Ctrl+Shift+Z)')}
          aria-label={t('다시 실행', 'Redo')}
        >
          <Redo2 className="w-4 h-4" />
        </button>

        {isAppleScanAvailable() && <button type="button" className="toolbar-btn shrink-0" data-testid="pdf-ocr"
          onClick={()=>setScanPage(activeIdx)}>{t(`OCR · ${activeIdx+1}쪽`,`OCR · Page ${activeIdx+1}`)}</button>}
        <button type="button" className="toolbar-btn shrink-0" data-testid="pdf-original-edit"
          aria-pressed={editingOriginal} onClick={()=>setEditingOriginal(!editingOriginal)}>
          {t('원본 편집', 'Edit original')}
        </button>
        <button type="button" className={`toolbar-btn shrink-0 gap-1 ${redactOpen ? 'active' : ''}`} data-testid="pdf-redact-toggle"
          aria-pressed={redactOpen} onClick={() => {
            const next = !redactOpen;
            setRedactOpen(next);
            if (!next && tool === 'redact') setTool('select');
          }}>
          <ShieldAlert className="w-3.5 h-3.5 text-rose-600" />
          <span className="hidden sm:inline">{t('개인정보 가리기', 'Redact PII')}</span>
        </button>
        <div className="toolbar-divider" />

        <div className="inline-flex rounded-md border border-[var(--border)] bg-[var(--surface-muted)] p-0.5 shrink-0">
          <button
            type="button"
            onClick={() => setTool('select')}
            className={`toolbar-seg ${tool === 'select' ? 'active' : ''}`}
            title={t('텍스트 선택 / 열람', 'Select text / Read')}
          >
            <MousePointer2 className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">{t('선택', 'Select')}</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('text')}
            className={`toolbar-seg ${tool === 'text' ? 'active' : ''}`}
            title={t('텍스트 추가', 'Add text')}
          >
            <Type className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">{t('텍스트', 'Text')}</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('whiteout')}
            className={`toolbar-seg ${tool === 'whiteout' ? 'active' : ''}`}
            title={t('기존 내용 지우기 / 덮어쓰기', 'Erase or cover content')}
          >
            <Eraser className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">{t('덮어쓰기', 'Cover')}</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('highlight')}
            className={`toolbar-seg ${tool === 'highlight' ? 'active' : ''}`}
            title={t('형광펜', 'Highlight')}
          >
            <Highlighter className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">{t('형광펜', 'Highlight')}</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('draw')}
            className={`toolbar-seg ${tool === 'draw' ? 'active' : ''}`}
            title={t('펜 그리기', 'Draw with pen')}
          >
            <PenTool className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">{t('펜', 'Pen')}</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('note')}
            className={`toolbar-seg ${tool === 'note' ? 'active' : ''}`}
            title={t('메모 추가', 'Add note')}
          >
            <StickyNote className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">{t('메모', 'Note')}</span>
          </button>
        </div>

        <div className="flex items-center gap-1 px-1 shrink-0">
          {ANNOT_COLORS.map((hex) => (
            <button
              key={hex}
              type="button"
              onClick={() => setColor(hex)}
              className={`w-4 h-4 rounded-full border ${
                color === hex ? 'ring-2 ring-[var(--accent)] border-white' : 'border-black/20'
              }`}
              style={{ backgroundColor: hex }}
              title={t(`주석 색상 ${hex}`, `Annotation color ${hex}`)}
            />
          ))}
        </div>

        <div className="toolbar-divider" />

        <button
          type="button"
          data-testid="pdf-signature-btn"
          onClick={() => {
            const open = () => {
              setSigHasStroke(false);
              setSigUploadedUrl(null);
              setSignatureModalOpen(true);
            };
            if (requestAdvancedTools(open)) open();
          }}
          className="toolbar-btn"
          title={t('손글씨 서명 또는 도장 이미지 삽입', 'Insert a handwritten signature or stamp image')}
        >
          <Stamp className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">{t('서명/도장', 'Sign / Stamp')}</span>
        </button>

        <div className="toolbar-divider" />

        <button type="button" disabled={!!model.layoutLocked} onClick={rotateActivePage} className="toolbar-icon-btn" title={t('90° 회전', 'Rotate 90°')}>
          <RotateCw className="w-4 h-4" />
        </button>
        <button type="button" disabled={!!model.layoutLocked} onClick={insertBlankPage} className="toolbar-btn" title={t('빈 페이지 삽입', 'Insert blank page')}>
          <FilePlus2 className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">{t('빈 페이지', 'Blank page')}</span>
        </button>
        <button
          type="button"
          disabled={!!model.layoutLocked} onClick={() => mergeInputRef.current?.click()}
          className="toolbar-btn"
          title={t('다른 PDF 병합', 'Merge another PDF')}
        >
          <FileInput className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">{t('PDF 병합', 'Merge PDF')}</span>
        </button>
        <button
          type="button"
          data-testid="pdf-extract-btn"
          onClick={() => {
            const open = () => {
              setExtractSpec(String(activeIdx + 1));
              setExtractError(null);
              setExtractModalOpen(true);
            };
            if (requestAdvancedTools(open)) open();
          }}
          className="toolbar-btn"
          title={t('원하는 페이지 범위만 새 PDF로 추출', 'Extract selected pages to a new PDF')}
        >
          <Scissors className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">{t('페이지 추출', 'Extract pages')}</span>
        </button>
        <input
          ref={mergeInputRef}
          type="file"
          accept=".pdf,application/pdf"
          className="hidden"
          onChange={handleMergePdf}
        />
        <button
          type="button"
          onClick={deleteActivePage}
          disabled={model.layoutLocked || model.pages.length <= 1}
          className="toolbar-icon-btn text-rose-600 disabled:opacity-35"
          title={t('현재 페이지 삭제', 'Delete current page')}
        >
          <Trash2 className="w-4 h-4" />
        </button>

        <div className="flex-1" />

        {acroFields.length > 0 && (
          <SmartFormGenericModal
            fields={acroFields}
            disabled={!!model.layoutLocked}
            onApply={applyAcroFormUpdates}
            onJump={(f) => {
              const target = f.page ? model.pages[f.page - 1] : undefined;
              if (target) jumpToPageId(target.id);
            }}
          />
        )}

        <button
          type="button"
          onClick={() => onFindOpenChange(!findOpen)}
          className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
          title={t('본문 검색 (Cmd/Ctrl+F)', 'Find text (Cmd/Ctrl+F)')}
          aria-label={t('본문 검색', 'Find text')}
        >
          <Search className="w-4 h-4" />
        </button>

        <div className="flex items-center gap-1 shrink-0 tabular-nums">
          <button
            type="button"
            onClick={() => setZoom((z) => Math.max(0.5, Math.round((z - 0.15) * 100) / 100))}
            className="toolbar-icon-btn"
            title={t('축소', 'Zoom out')}
          >
            <ZoomOut className="w-4 h-4" />
          </button>
          <button type="button" className="text-xs min-h-11 w-12 text-center" onClick={() => setZoom(1)}
            title={fitWidth ? t('쪽 너비에 맞추기', 'Fit page width') : t('기본 배율', 'Reset zoom')}>
            {fitWidth && zoom === 1 ? t('맞춤', 'Fit') : Math.round(zoom * 100) + '%'}
          </button>
          <button
            type="button"
            onClick={() => setZoom((z) => Math.min(2.0, Math.round((z + 0.15) * 100) / 100))}
            className="toolbar-icon-btn"
            title={t('확대', 'Zoom in')}
          >
            <ZoomIn className="w-4 h-4" />
          </button>
        </div>
      </div>

      {editingOriginal && (
        <PdfOriginalEditor key={activePageId} model={model} index={activeIdx} onApply={(next, bytes) => {
          pendingPreview.current = { model: next, bytes };
          history.push(next);
        }} />
      )}
      {redactOpen && (
        <PdfRedactionPanel
          boxes={redactionBoxes}
          busy={redactBusy}
          locked={Boolean(model.layoutLocked)}
          lastResult={redactResult}
          drawMode={tool === 'redact'}
          onToggleDrawMode={() => setTool(tool === 'redact' ? 'select' : 'redact')}
          onScan={(cats, terms) => void handleScanPii(cats, terms)}
          onJumpToBox={(box) => {
            const target = model.pages[box.pageIndex];
            if (target) jumpToPageId(target.id);
          }}
          onRemoveBox={(id) => setRedactionBoxes(prev => prev.filter(b => b.id !== id))}
          onClearBoxes={() => setRedactionBoxes([])}
          onApplyToDocument={() => void runRedaction(true)}
          onSaveRedactedCopy={() => void runRedaction(false)}
          onClose={() => { setRedactOpen(false); if (tool === 'redact') setTool('select'); }}
        />
      )}
      {renderError && <div role="alert" className="text-rose-600 text-xs px-3 py-1">{renderError}</div>}
      {/* Body: Page List + Viewer */}
      <div className="flex-1 min-h-0 flex flex-col-reverse md:flex-row overflow-hidden bg-[var(--canvas)]">
        {/* Page Manager Sidebar */}
        <aside className="pdf-page-strip md:w-44 border-t md:border-t-0 md:border-r border-[var(--border)] bg-[var(--surface)] p-2 flex md:flex-col gap-1.5 overflow-x-auto md:overflow-y-auto shrink-0">
          {searching && results.pages.size > 0 && (
            <nav aria-label={t('검색 결과', 'Search results')} className="flex md:flex-col gap-1 shrink-0">
              {[...results.pages].map(([id, row]) => {
                const current = selected?.id === id;
                const index = current ? selected.index : 0;
                const hit = row.hits[index];
                return <button key={id} type="button" aria-current={current || undefined}
                  ref={current ? resultButton : undefined}
                  className={`w-48 md:w-full text-left text-xs p-2 rounded-md [overflow-wrap:anywhere] ${current ? 'bg-amber-200 text-black' : 'bg-[var(--surface-muted)]'}`}
                  onClick={() => setSelection({id, index})}>
                  <strong>{t(`${row.page}쪽 · ${row.hits.length}건`, `Page ${row.page} · ${row.hits.length} matches`)}</strong>
                  <span className="block line-clamp-3">
                    {hit.start > 14 && '…'}{row.text.slice(Math.max(0,hit.start-14),hit.start)}
                    <mark>{row.text.slice(hit.start,hit.end)}</mark>{row.text.slice(hit.end,hit.end+16)}
                    {hit.end+16 < row.text.length && '…'}
                  </span>
                </button>;
              })}
            </nav>
          )}
          {model.pages.map((p, idx) => {
            const active = p.id === activePageId;
            const annotCount = model.annotations.filter((a) => a.pageId === p.id).length;
            const isSearchHit = results.pages.has(p.id);
            return (
              <div
                key={p.id}
                onClick={() => jumpToPageId(p.id)}
                className={`cursor-pointer rounded-md p-2 border text-xs flex flex-col gap-1.5 w-28 md:w-full shrink-0 ${
                  active
                    ? 'border-[var(--accent)] bg-blue-50/70 dark:bg-blue-950/30 text-[var(--accent)] font-semibold'
                    : isSearchHit
                      ? 'border-amber-400 bg-amber-50/70 dark:bg-amber-950/30 text-[var(--text-primary)]'
                      : 'border-[var(--border)] text-[var(--text-primary)] hover:bg-[var(--surface-muted)]'
                }`}
              >
                <PdfPageThumbnail pdfDoc={pdfDoc} pageItem={p} />
                <div className="flex items-center justify-between gap-1">
                  <span className="tabular-nums truncate">
                    {t(`${idx + 1}쪽`, `Page ${idx + 1}`)}{annotCount > 0 ? t(` · 주석 ${annotCount}`, ` · Annotations: ${annotCount}`) : ''}
                  </span>
                  {active && (
                    <span className="hidden md:inline-flex items-center gap-0.5 shrink-0">
                      <button
                        type="button"
                        disabled={model.layoutLocked || idx === 0}
                        onClick={(e) => {
                          e.stopPropagation();
                          moveActivePage(-1);
                        }}
                        className="p-0.5 disabled:opacity-30"
                        title={t('위로 이동', 'Move up')}
                      >
                        <ArrowUp className="w-3 h-3" />
                      </button>
                      <button
                        type="button"
                        disabled={model.layoutLocked || idx === model.pages.length - 1}
                        onClick={(e) => {
                          e.stopPropagation();
                          moveActivePage(1);
                        }}
                        className="p-0.5 disabled:opacity-30"
                        title={t('아래로 이동', 'Move down')}
                      >
                        <ArrowDown className="w-3 h-3" />
                      </button>
                    </span>
                  )}
                </div>
              </div>
            );
          })}
        </aside>

        {/* Scrollable PDF Pages */}
        <div
          ref={scrollerRef}
          style={{ touchAction: 'pan-x pan-y' }}
          className="flex-1 min-h-0 overflow-auto px-2 py-4 sm:p-8"
        >
          <div ref={contentRef} className="flex flex-col items-center gap-6 w-max min-w-full">
          {model.pages.map((pageItem, idx) => (
            <div key={pageItem.id} onClick={() => setActivePageId(pageItem.id)}>
              <PdfPageView
                pdfDoc={pdfDoc}
                pageItem={pageItem}
                pageNumber={idx + 1}
                zoom={zoom}
                fitWidth={fitWidth}
                tool={tool}
                color={color}
                searchQuery={searching ? searchQuery : ''}
                textIndexed={pageTexts.has(pageItem.id)}
                activeHit={selected?.id === pageItem.id ? selected : undefined}
                annotations={model.annotations.filter((a) => a.pageId === pageItem.id)}
                redactionBoxes={redactionBoxes.filter((b) => b.pageIndex === idx)}
                selectedAnnotId={selectedAnnotId}
                onSelectAnnotation={setSelectedAnnotId}
                onAddRedactionBox={(box) => setRedactionBoxes(prev => [...prev, { ...box, id: `redact-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}` }])}
                onRemoveRedactionBox={(id) => setRedactionBoxes(prev => prev.filter(b => b.id !== id))}
                onAddAnnotation={(annot) => {
                  history.push({ ...model, annotations: [...model.annotations, annot] });
                  setSelectedAnnotId(annot.id);
                }}
                onUpdateAnnotation={(id, patch) =>
                  onChange({
                    ...model,
                    annotations: model.annotations.map((a) =>
                      a.id === id ? { ...a, ...patch } : a,
                    ),
                  })
                }
                onMoveAnnotation={(id, x, y) =>
                  history.push({
                    ...model,
                    annotations: model.annotations.map((a) =>
                      a.id === id ? { ...a, x, y } : a,
                    ),
                  })
                }
                onResizeAnnotation={(id, w, h) =>
                  history.push({
                    ...model,
                    annotations: model.annotations.map((a) =>
                      a.id === id ? { ...a, w, h } : a,
                    ),
                  })
                }
                onDeleteAnnotation={(id) => {
                  history.push({
                    ...model,
                    annotations: model.annotations.filter((a) => a.id !== id),
                  });
                  if (selectedAnnotId === id) setSelectedAnnotId(null);
                }}
                onTextExtracted={rememberText}
              />
            </div>
          ))}
          </div>
        </div>
      </div>
      {/* Signature & Stamp Modal */}
      {signatureModalOpen && (
        <div
          role="dialog"
          aria-label={t('서명 및 도장 삽입', 'Insert signature or stamp')}
          className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4"
          onClick={() => setSignatureModalOpen(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-md rounded-xl border border-[var(--border)] bg-[var(--surface)] shadow-xl max-h-[90vh] overflow-auto"
          >
            <div className="flex items-center justify-between px-4 py-3 border-b border-[var(--border)]">
              <div className="flex items-center gap-2">
                <Stamp className="w-4 h-4 text-[var(--accent)]" />
                <h2 className="text-sm font-semibold">{t('서명 / 도장 삽입 (', 'Insert signature or stamp (page ')}{activeIdx + 1}{t('쪽)', ')')}</h2>
              </div>
              <button
                type="button"
                onClick={() => setSignatureModalOpen(false)}
                className="toolbar-icon-btn"
                aria-label={t('닫기', 'Close')}
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex border-b border-[var(--border)] text-xs font-medium">
              <button
                type="button"
                onClick={() => setSigTab('draw')}
                className={`flex-1 py-2 border-b-2 transition-colors ${
                  sigTab === 'draw'
                    ? 'border-[var(--accent)] text-[var(--accent)]'
                    : 'border-transparent text-[var(--text-secondary)]'
                }`}
              >
                {t('직접 서명 그리기', 'Draw signature')}
              </button>
              <button
                type="button"
                onClick={() => { setSigTab('upload'); setSigHasStroke(false); }}
                className={`flex-1 py-2 border-b-2 transition-colors ${
                  sigTab === 'upload'
                    ? 'border-[var(--accent)] text-[var(--accent)]'
                    : 'border-transparent text-[var(--text-secondary)]'
                }`}
              >
                {t('도장/이미지 업로드', 'Upload stamp or image')}
              </button>
            </div>

            <div className="p-4 space-y-3">
              {sigTab === 'draw' ? (
                <>
                  <div className="flex items-center justify-between text-xs">
                    <div className="flex items-center gap-1.5">
                      <span className="text-[var(--text-secondary)]">{t('펜 색', 'Pen color')}</span>
                      {SIG_INK_COLORS.map((hex) => (
                        <button
                          key={hex}
                          type="button"
                          onClick={() => setSigInkColor(hex)}
                          className={`w-4 h-4 rounded-full border ${
                            sigInkColor === hex
                              ? 'ring-2 ring-[var(--accent)] border-white'
                              : 'border-black/20'
                          }`}
                          style={{ backgroundColor: hex }}
                          aria-label={t(`서명 잉크 ${hex}`, `Signature ink ${hex}`)}
                        />
                      ))}
                    </div>
                    <button
                      type="button"
                      onClick={clearSignatureCanvas}
                      className="text-[var(--text-secondary)] hover:text-[var(--text-primary)] underline"
                    >
                      {t('지우기', 'Clear')}
                    </button>
                  </div>
                  <div className="rounded-lg border border-dashed border-[var(--border)] bg-white overflow-hidden">
                    <canvas
                      ref={sigCanvasRef}
                      width={400}
                      height={160}
                      onPointerDown={(e) => {
                        const canvas = sigCanvasRef.current;
                        if (!canvas) return;
                        const rect = canvas.getBoundingClientRect();
                        const ctx = canvas.getContext('2d');
                        if (!ctx) return;
                        (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
                        sigDrawingRef.current = true;
                        ctx.beginPath();
                        ctx.strokeStyle = sigInkColor;
                        ctx.lineWidth = 3;
                        ctx.lineCap = 'round';
                        ctx.lineJoin = 'round';
                        ctx.moveTo(
                          ((e.clientX - rect.left) / rect.width) * canvas.width,
                          ((e.clientY - rect.top) / rect.height) * canvas.height,
                        );
                      }}
                      onPointerMove={(e) => {
                        if (!sigDrawingRef.current) return;
                        const canvas = sigCanvasRef.current;
                        if (!canvas) return;
                        const rect = canvas.getBoundingClientRect();
                        const ctx = canvas.getContext('2d');
                        if (!ctx) return;
                        ctx.lineTo(
                          ((e.clientX - rect.left) / rect.width) * canvas.width,
                          ((e.clientY - rect.top) / rect.height) * canvas.height,
                        );
                        ctx.stroke();
                        setSigHasStroke(true);
                      }}
                      onPointerCancel={() => { sigDrawingRef.current = false; }}
                      onPointerUp={() => {
                        sigDrawingRef.current = false;
                      }}
                      className="w-full h-40 touch-none cursor-crosshair block"
                    />
                  </div>
                  <div className="flex justify-end gap-2">
                    <button
                      type="button"
                      onClick={() => setSignatureModalOpen(false)}
                      className="toolbar-btn"
                    >
                      {t('취소', 'Cancel')}
                    </button>
                    <button
                      type="button"
                      disabled={!sigHasStroke}
                      onClick={() => {
                        const url = sigCanvasRef.current?.toDataURL('image/png');
                        if (url) insertSignatureAnnotation(url);
                      }}
                      className="px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white disabled:opacity-40 hover:opacity-90"
                    >
                      {t('서명 삽입', 'Insert signature')}
                    </button>
                  </div>
                </>
              ) : (
                <>
                  <label className="flex flex-col items-center justify-center gap-2 p-5 rounded-lg border border-dashed border-[var(--border)] bg-[var(--surface-muted)] cursor-pointer hover:border-[var(--accent)] transition-colors">
                    <Upload className="w-5 h-5 text-[var(--text-secondary)]" />
                    <span className="text-xs text-[var(--text-secondary)]">
                      {t('PNG 또는 JPEG 서명/도장 이미지를 선택하세요', 'Choose a PNG or JPEG signature or stamp')}
                    </span>
                    <input
                      type="file"
                      accept="image/png,image/jpeg"
                      className="hidden"
                      onChange={(e) => {
                        const file = e.target.files?.[0];
                        if (!file) return;
                        const reader = new FileReader();
                        reader.onload = () => {
                          if (typeof reader.result === 'string') {
                            setSigUploadedUrl(reader.result);
                          }
                        };
                        reader.readAsDataURL(file);
                        e.target.value = '';
                      }}
                    />
                  </label>
                  {sigUploadedUrl && (
                    <div className="h-28 rounded-lg border border-[var(--border)] bg-white flex items-center justify-center p-2">
                      <img
                        src={sigUploadedUrl}
                        alt={t('업로드된 서명 미리보기', 'Signature preview')}
                        className="max-h-full max-w-full object-contain"
                      />
                    </div>
                  )}
                  <div className="flex justify-end gap-2">
                    <button
                      type="button"
                      onClick={() => setSignatureModalOpen(false)}
                      className="toolbar-btn"
                    >
                      {t('취소', 'Cancel')}
                    </button>
                    <button
                      type="button"
                      disabled={!sigUploadedUrl}
                      onClick={() => {
                        if (sigUploadedUrl) insertSignatureAnnotation(sigUploadedUrl);
                      }}
                      className="px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white disabled:opacity-40 hover:opacity-90"
                    >
                      {t('이미지 삽입', 'Insert image')}
                    </button>
                  </div>
                </>
              )}
              {isAppleScanAvailable() && <SignatureVault
                enabled={sigTab === 'draw' ? sigHasStroke : !!sigUploadedUrl}
                allowed={requestAdvancedTools}
                image={()=>sigTab === 'draw' ? sigCanvasRef.current?.toDataURL('image/png') ?? null : sigUploadedUrl}
                insert={insertSignatureAnnotation} />}
            </div>
          </div>
        </div>
      )}

      {/* Extract Pages Modal */}
      {extractModalOpen && (
        <div
          role="dialog"
          aria-label={t('페이지 추출', 'Extract pages')}
          className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4"
          onClick={() => setExtractModalOpen(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-sm rounded-xl border border-[var(--border)] bg-[var(--surface)] shadow-xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-4 py-3 border-b border-[var(--border)]">
              <div className="flex items-center gap-2">
                <Scissors className="w-4 h-4 text-[var(--accent)]" />
                <h2 className="text-sm font-semibold">{t(`페이지 추출 (전체 ${model.pages.length}쪽)`, `Extract pages (${model.pages.length} total)`)}</h2>
              </div>
              <button
                type="button"
                onClick={() => setExtractModalOpen(false)}
                className="toolbar-icon-btn"
                aria-label={t('닫기', 'Close')}
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3">
              <div>
                <label className="block text-xs font-medium mb-1">{t('추출할 페이지 범위', 'Pages to extract')}</label>
                <input
                  type="text"
                  value={extractSpec}
                  onChange={(e) => setExtractSpec(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') void handleExtractPages();
                  }}
                  placeholder={t('예: 1-2, 4', 'e.g. 1-2, 4')}
                  className="w-full h-8 px-2.5 text-sm font-mono rounded-md border border-[var(--border)] bg-[var(--surface-muted)] outline-none focus:border-[var(--accent)]"
                />
                <p className="text-[11px] text-[var(--text-secondary)] mt-1">
                  {t('현재 주석과 회전 상태를 반영한 새 PDF 파일로 저장합니다.', 'Saves a new PDF with current annotations and rotations.')}
                </p>
              </div>
              {extractError && (
                <p className="text-xs text-rose-600 font-medium">{extractError}</p>
              )}
              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setExtractModalOpen(false)}
                  className="toolbar-btn"
                >
                  {t('취소', 'Cancel')}
                </button>
                <button
                  type="button"
                  disabled={extractBusy}
                  onClick={() => void handleExtractPages()}
                  className="px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white disabled:opacity-40 hover:opacity-90"
                >
                  {extractBusy ? t('추출 중…', 'Extracting…') : t('추출 저장', 'Save pages')}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
