import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { usePinchZoom } from '../hooks/usePinchZoom';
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
  X,
  Upload,
} from 'lucide-react';
import type { PdfModel, PdfPageItem } from '../types/document';
import { PdfOriginalEditor } from './pdf/PdfOriginalEditor';
import { originalPdfBytes } from '../formats/pdfOriginal';
import { serializePdf, splitPdfBytes } from '../formats/pdf';
import { saveBytesToDisk } from '../platform/fileSystem';
import { parseOrderedPageNumbers } from '../platform/printPageRange';
import { useUndoHistory } from '../hooks/useHistory';
import { FindBar } from '../components/FindBar';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorkerUrl;

interface PdfEditorProps {
  requestAdvancedTools: () => boolean;
  docId: string;
  docName?: string;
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
  docName,
  model,
  onChange,
  findOpen,
  onFindOpenChange,
}: PdfEditorProps) {
  const history = useUndoHistory(model, onChange, docId);
  const [editingOriginal,setEditingOriginal] = useState(false);
  const [renderError,setRenderError] = useState('');
  const [pdfDoc, setPdfDoc] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [activePageId, setActivePageId] = useState<string>(model.pages[0]?.id ?? '');
  const [tool, setTool] = useState<PdfTool>('select');
  const [color, setColor] = useState('#DC2626');
  const [zoom, setZoom] = useState(1.0);
  const [searchQuery, setSearchQuery] = useState('');
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);
  const [pageTexts, setPageTexts] = useState<Record<string, string>>({});
  const rememberText = useCallback((pageId: string, fullText: string) => {
    setPageTexts(prev => prev[pageId] === fullText ? prev : { ...prev, [pageId]: fullText });
  }, []);
  const pendingPreview = useRef<{ model: PdfModel; bytes: Uint8Array } | null>(null);
  const [selectedAnnotId, setSelectedAnnotId] = useState<string | null>(null);
  const [signatureModalOpen, setSignatureModalOpen] = useState(false);
  const [sigTab, setSigTab] = useState<'draw' | 'upload'>('draw');
  const [sigInkColor, setSigInkColor] = useState('#18181B');
  const [sigHasStroke, setSigHasStroke] = useState(false);
  const [sigUploadedUrl, setSigUploadedUrl] = useState<string | null>(null);
  const [extractModalOpen, setExtractModalOpen] = useState(false);
  const [extractSpec, setExtractSpec] = useState('1');
  const [extractError, setExtractError] = useState<string | null>(null);
  const [extractBusy, setExtractBusy] = useState(false);

  const sigCanvasRef = useRef<HTMLCanvasElement>(null);
  const sigDrawingRef = useRef(false);
  const mergeInputRef = useRef<HTMLInputElement>(null);
  const scrollerRef = useRef<HTMLDivElement>(null);
  const contentRef = useRef<HTMLDivElement>(null);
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
    setPageTexts({});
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
      if (!cancelled) setRenderError(e instanceof Error ? e.message : 'PDF를 표시할 수 없습니다.');
    });
    return () => {
      cancelled = true;
      task?.destroy().catch(() => {});
    };
  }, [model.sourceBytes, model.replacements, model.layoutLocked]);

  useEffect(() => {
    if (!model.pages.some((p) => p.id === activePageId) && model.pages[0]) {
      setActivePageId(model.pages[0].id);
    }
  }, [model.pages, activePageId]);

  const matchedPageIds = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return [];
    return model.pages
      .filter((p) => (pageTexts[p.id] ?? '').toLowerCase().includes(q))
      .map((p) => p.id);
  }, [model.pages, pageTexts, searchQuery]);

  const jumpToPageId = (pageId: string) => {
    setActivePageId(pageId);
    const el = scrollerRef.current?.querySelector(`[data-pdf-page-id="${pageId}"]`);
    el?.scrollIntoView({ behavior: 'smooth', block: 'center' });
  };

  useEffect(() => {
    setActiveMatchIdx(0);
    if (matchedPageIds[0]) jumpToPageId(matchedPageIds[0]);
  }, [searchQuery, matchedPageIds.length]);

  const activeIdx = Math.max(
    0,
    model.pages.findIndex((p) => p.id === activePageId),
  );

  useEffect(() => {
    if (!selectedAnnotId || signatureModalOpen || extractModalOpen) return;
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
  }, [selectedAnnotId, signatureModalOpen, extractModalOpen, model, history]);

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
        setExtractError((err as Error).message || '페이지 추출에 실패했습니다.');
      }
    } finally {
      setExtractBusy(false);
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
        onQueryChange={setSearchQuery}
        matchCount={matchedPageIds.length}
        activeMatchIndex={activeMatchIdx}
        onPrev={() => {
          if (matchedPageIds.length === 0) return;
          const next = (activeMatchIdx - 1 + matchedPageIds.length) % matchedPageIds.length;
          setActiveMatchIdx(next);
          jumpToPageId(matchedPageIds[next]);
        }}
        onNext={() => {
          if (matchedPageIds.length === 0) return;
          const next = (activeMatchIdx + 1) % matchedPageIds.length;
          setActiveMatchIdx(next);
          jumpToPageId(matchedPageIds[next]);
        }}
      />

      {/* PDF Toolbar */}
      <div className="editor-subbar flex items-center gap-1.5 px-3 py-1.5 border-b border-[var(--border)] bg-[var(--surface)] overflow-x-auto shrink-0">
        <button
          type="button"
          onClick={history.undo}
          disabled={!history.canUndo}
          className="toolbar-icon-btn disabled:opacity-35"
          title="실행 취소 (Cmd/Ctrl+Z)"
          aria-label="실행 취소"
        >
          <Undo2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={history.redo}
          disabled={!history.canRedo}
          className="toolbar-icon-btn disabled:opacity-35"
          title="다시 실행 (Cmd/Ctrl+Shift+Z)"
          aria-label="다시 실행"
        >
          <Redo2 className="w-4 h-4" />
        </button>

        <button type="button" className="toolbar-btn shrink-0" data-testid="pdf-original-edit"
          aria-pressed={editingOriginal} onClick={()=>setEditingOriginal(!editingOriginal)}>
          원본 편집
        </button>
        <div className="toolbar-divider" />

        <div className="inline-flex rounded-md border border-[var(--border)] bg-[var(--surface-muted)] p-0.5 shrink-0">
          <button
            type="button"
            onClick={() => setTool('select')}
            className={`toolbar-seg ${tool === 'select' ? 'active' : ''}`}
            title="텍스트 선택 / 열람"
          >
            <MousePointer2 className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">선택</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('text')}
            className={`toolbar-seg ${tool === 'text' ? 'active' : ''}`}
            title="텍스트 추가"
          >
            <Type className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">텍스트</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('whiteout')}
            className={`toolbar-seg ${tool === 'whiteout' ? 'active' : ''}`}
            title="기존 내용 지우기 / 덮어쓰기"
          >
            <Eraser className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">덮어쓰기</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('highlight')}
            className={`toolbar-seg ${tool === 'highlight' ? 'active' : ''}`}
            title="형광펜"
          >
            <Highlighter className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">형광펜</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('draw')}
            className={`toolbar-seg ${tool === 'draw' ? 'active' : ''}`}
            title="펜 그리기"
          >
            <PenTool className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">펜</span>
          </button>
          <button
            type="button"
            onClick={() => setTool('note')}
            className={`toolbar-seg ${tool === 'note' ? 'active' : ''}`}
            title="메모 추가"
          >
            <StickyNote className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">메모</span>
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
              title={`주석 색상 ${hex}`}
            />
          ))}
        </div>

        <div className="toolbar-divider" />

        <button
          type="button"
          data-testid="pdf-signature-btn"
          onClick={() => {
            if (!requestAdvancedTools()) return;
            setSigHasStroke(false);
            setSigUploadedUrl(null);
            setSignatureModalOpen(true);
          }}
          className="toolbar-btn"
          title="손글씨 서명 또는 도장 이미지 삽입"
        >
          <Stamp className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">서명/도장</span>
        </button>

        <div className="toolbar-divider" />

        <button type="button" disabled={!!model.layoutLocked} onClick={rotateActivePage} className="toolbar-icon-btn" title="90° 회전">
          <RotateCw className="w-4 h-4" />
        </button>
        <button type="button" disabled={!!model.layoutLocked} onClick={insertBlankPage} className="toolbar-btn" title="빈 페이지 삽입">
          <FilePlus2 className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">빈 페이지</span>
        </button>
        <button
          type="button"
          disabled={!!model.layoutLocked} onClick={() => mergeInputRef.current?.click()}
          className="toolbar-btn"
          title="다른 PDF 병합"
        >
          <FileInput className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">PDF 병합</span>
        </button>
        <button
          type="button"
          data-testid="pdf-extract-btn"
          onClick={() => {
            if (!requestAdvancedTools()) return;
            setExtractSpec(String(activeIdx + 1));
            setExtractError(null);
            setExtractModalOpen(true);
          }}
          className="toolbar-btn"
          title="원하는 페이지 범위만 새 PDF로 추출"
        >
          <Scissors className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">페이지 추출</span>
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
          title="현재 페이지 삭제"
        >
          <Trash2 className="w-4 h-4" />
        </button>

        <div className="flex-1" />

        <button
          type="button"
          onClick={() => onFindOpenChange(!findOpen)}
          className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
          title="본문 검색 (Cmd/Ctrl+F)"
          aria-label="본문 검색"
        >
          <Search className="w-4 h-4" />
        </button>

        <div className="flex items-center gap-1 shrink-0 tabular-nums">
          <button
            type="button"
            onClick={() => setZoom((z) => Math.max(0.5, Math.round((z - 0.15) * 100) / 100))}
            className="toolbar-icon-btn"
            title="축소"
          >
            <ZoomOut className="w-4 h-4" />
          </button>
          <span className="text-xs font-mono w-11 text-center">{Math.round(zoom * 100)}%</span>
          <button
            type="button"
            onClick={() => setZoom((z) => Math.min(2.0, Math.round((z + 0.15) * 100) / 100))}
            className="toolbar-icon-btn"
            title="확대"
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
      {renderError && <div role="alert" className="text-rose-600 text-xs px-3 py-1">{renderError}</div>}
      {/* Body: Page List + Viewer */}
      <div className="flex-1 min-h-0 flex flex-col-reverse md:flex-row overflow-hidden bg-[var(--canvas)]">
        {/* Page Manager Sidebar */}
        <aside className="md:w-44 border-t md:border-t-0 md:border-r border-[var(--border)] bg-[var(--surface)] p-2 flex md:flex-col gap-1.5 overflow-x-auto md:overflow-y-auto shrink-0">
          {model.pages.map((p, idx) => {
            const active = p.id === activePageId;
            const annotCount = model.annotations.filter((a) => a.pageId === p.id).length;
            const isSearchHit = matchedPageIds.includes(p.id);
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
                    {idx + 1}쪽{annotCount > 0 ? ` · 주석 ${annotCount}` : ''}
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
                        title="위로 이동"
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
                        title="아래로 이동"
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
          className="flex-1 min-h-0 overflow-auto p-4 sm:p-8"
        >
          <div ref={contentRef} className="flex flex-col items-center gap-6 w-max min-w-full">
          {model.pages.map((pageItem, idx) => (
            <div key={pageItem.id} onClick={() => setActivePageId(pageItem.id)}>
              <PdfPageView
                pdfDoc={pdfDoc}
                pageItem={pageItem}
                pageNumber={idx + 1}
                zoom={zoom}
                tool={tool}
                color={color}
                searchQuery={searchQuery}
                annotations={model.annotations.filter((a) => a.pageId === pageItem.id)}
                selectedAnnotId={selectedAnnotId}
                onSelectAnnotation={setSelectedAnnotId}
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
          aria-label="서명 및 도장 삽입"
          className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4"
          onClick={() => setSignatureModalOpen(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-md rounded-xl border border-[var(--border)] bg-[var(--surface)] shadow-xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-4 py-3 border-b border-[var(--border)]">
              <div className="flex items-center gap-2">
                <Stamp className="w-4 h-4 text-[var(--accent)]" />
                <h2 className="text-sm font-semibold">서명 / 도장 삽입 ({activeIdx + 1}쪽)</h2>
              </div>
              <button
                type="button"
                onClick={() => setSignatureModalOpen(false)}
                className="toolbar-icon-btn"
                aria-label="닫기"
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
                직접 서명 그리기
              </button>
              <button
                type="button"
                onClick={() => setSigTab('upload')}
                className={`flex-1 py-2 border-b-2 transition-colors ${
                  sigTab === 'upload'
                    ? 'border-[var(--accent)] text-[var(--accent)]'
                    : 'border-transparent text-[var(--text-secondary)]'
                }`}
              >
                도장/이미지 업로드
              </button>
            </div>

            <div className="p-4 space-y-3">
              {sigTab === 'draw' ? (
                <>
                  <div className="flex items-center justify-between text-xs">
                    <div className="flex items-center gap-1.5">
                      <span className="text-[var(--text-secondary)]">펜 색</span>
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
                          aria-label={`서명 잉크 ${hex}`}
                        />
                      ))}
                    </div>
                    <button
                      type="button"
                      onClick={clearSignatureCanvas}
                      className="text-[var(--text-secondary)] hover:text-[var(--text-primary)] underline"
                    >
                      지우기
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
                        setSigHasStroke(true);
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
                      }}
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
                      취소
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
                      서명 삽입
                    </button>
                  </div>
                </>
              ) : (
                <>
                  <label className="flex flex-col items-center justify-center gap-2 p-5 rounded-lg border border-dashed border-[var(--border)] bg-[var(--surface-muted)] cursor-pointer hover:border-[var(--accent)] transition-colors">
                    <Upload className="w-5 h-5 text-[var(--text-secondary)]" />
                    <span className="text-xs text-[var(--text-secondary)]">
                      PNG 또는 JPEG 서명/도장 이미지를 선택하세요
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
                        alt="업로드된 서명 미리보기"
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
                      취소
                    </button>
                    <button
                      type="button"
                      disabled={!sigUploadedUrl}
                      onClick={() => {
                        if (sigUploadedUrl) insertSignatureAnnotation(sigUploadedUrl);
                      }}
                      className="px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white disabled:opacity-40 hover:opacity-90"
                    >
                      이미지 삽입
                    </button>
                  </div>
                </>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Extract Pages Modal */}
      {extractModalOpen && (
        <div
          role="dialog"
          aria-label="페이지 추출"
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
                <h2 className="text-sm font-semibold">페이지 추출 (전체 {model.pages.length}쪽)</h2>
              </div>
              <button
                type="button"
                onClick={() => setExtractModalOpen(false)}
                className="toolbar-icon-btn"
                aria-label="닫기"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3">
              <div>
                <label className="block text-xs font-medium mb-1">추출할 페이지 범위</label>
                <input
                  type="text"
                  value={extractSpec}
                  onChange={(e) => setExtractSpec(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') void handleExtractPages();
                  }}
                  placeholder="예: 1-2, 4"
                  className="w-full h-8 px-2.5 text-sm font-mono rounded-md border border-[var(--border)] bg-[var(--surface-muted)] outline-none focus:border-[var(--accent)]"
                />
                <p className="text-[11px] text-[var(--text-secondary)] mt-1">
                  현재 주석과 회전 상태를 반영한 새 PDF 파일로 저장합니다.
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
                  취소
                </button>
                <button
                  type="button"
                  disabled={extractBusy}
                  onClick={() => void handleExtractPages()}
                  className="px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white disabled:opacity-40 hover:opacity-90"
                >
                  {extractBusy ? '추출 중…' : '추출 저장'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
