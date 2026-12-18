import { t } from '../i18n';
import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Plus,
  Copy,
  CopyPlus,
  Trash2,
  Type,
  Square,
  Circle,
  Table as TableIcon,
  ImagePlus,
  Play,
  X,
  ChevronLeft,
  ChevronRight,
  Bold,
  Italic,
  AlignLeft,
  AlignCenter,
  AlignRight,
  AlignHorizontalJustifyStart,
  AlignHorizontalJustifyCenter,
  AlignHorizontalJustifyEnd,
  AlignVerticalJustifyCenter,
  BringToFront,
  SendToBack,
  ArrowUp,
  ArrowDown,
  Undo2,
  Redo2,
  Search,
  AlertTriangle,
  Eye,
  Edit3,
  StickyNote,
} from 'lucide-react';
import type { PresentationModel, SlideData, SlideElement } from '../types/document';
import { planPresentationEdits } from '../formats/pptx';
import { listenJump } from '../platform/documentJump';
import { loadDocViewState, saveDocViewState } from '../platform/docViewState';
import { useUndoHistory } from '../hooks/useHistory';
import { FindBar } from '../components/FindBar';
import { PptxWysiwygOverlay } from '../components/PptxWysiwygOverlay';

interface PresentationEditorProps {
  docId: string;
  resumeEnabled?: boolean;
  model: PresentationModel;
  dirty?: boolean;
  protectOriginal?: boolean;
  onChange: (next: PresentationModel) => void;
  onSelectSlide?: (index: number) => void;
  findOpen: boolean;
  onFindOpenChange: (open: boolean) => void;
}

const SLIDE_BG_PRESETS = ['#FFFFFF', '#F8FAFC', '#FEFCE8', '#EFF6FF', '#0F172A'];
const ELEMENT_COLORS = ['#0F172A', '#1D4ED8', '#059669', '#D97706', '#DC2626', '#FFFFFF'];

export function PresentationEditor({
  docId,
  resumeEnabled = true,
  model,
  dirty,
  protectOriginal,
  onChange,
  onSelectSlide,
  findOpen,
  onFindOpenChange,
}: PresentationEditorProps) {
  const savedView = useMemo(() => (resumeEnabled ? loadDocViewState(docId) : undefined), [docId, resumeEnabled]);
  const selectSlide = (idx: number) => {
    if (onSelectSlide) onSelectSlide(idx);
    else onChange({ ...model, activeSlideIndex: idx });
  };
  const [layoutDocId, setLayoutDocId] = useState<string | null>(() => {
    if (model.originalBytes) {
      if (savedView?.viewMode === 'edit') return null;
      return docId;
    }
    return null;
  });
  const layoutActive = layoutDocId === docId && Boolean(model.originalBytes);
  const history = useUndoHistory(
    model,
    (next) => {
      const updated = { ...next, layoutLocked: model.layoutLocked, originalBytes: model.originalBytes, originalSlides: model.originalSlides,
        slideTextEdits: next.originalBytes === model.originalBytes ? next.slideTextEdits : undefined,
        originalAspectRatio: model.originalAspectRatio, preservedFeatures: model.preservedFeatures };
      if (!model.layoutLocked || planPresentationEdits(updated)) onChange(updated);
    },
    docId,
    true,
  );
  const slideIdx = Math.min(model.activeSlideIndex, Math.max(0, model.slides.length - 1));
  const slide = model.slides[slideIdx];
  const [selectedElId, setSelectedElId] = useState<string | null>(() => savedView?.selectedElId ?? null);
  const [editingShapeId, setEditingShapeId] = useState<string | null>(null);
  const [presenting, setPresenting] = useState(false);
  const [notesOpen, setNotesOpen] = useState(() => Boolean(savedView?.notesOpen));
  const [searchQuery, setSearchQuery] = useState('');
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);
  const [snapGuides, setSnapGuides] = useState<{ v?: number; h?: number } | null>(null);
  const canvasRef = useRef<HTMLDivElement>(null);
  const imgInputRef = useRef<HTMLInputElement>(null);
  const shapeTextareaRef = useRef<HTMLTextAreaElement>(null);

  const searchMatches = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return [];
    const hits: number[] = [];
    model.slides.forEach((s, idx) => {
      const inNotes = s.notes.toLowerCase().includes(q);
      const inEls = s.elements.some(
        (el) =>
          (el.text ?? '').toLowerCase().includes(q) ||
          (el.tableRows ?? []).some((row) => row.some((cell) => cell.toLowerCase().includes(q))),
      );
      if (inNotes || inEls) hits.push(idx);
    });
    return hits;
  }, [model.slides, searchQuery]);

  useEffect(() => {
    setActiveMatchIdx(0);
    if (searchMatches.length > 0) {
      selectSlide(searchMatches[0]);
    }
  }, [searchQuery, searchMatches.length]);

  const dragRef = useRef<{
    elId: string;
    mode: 'move' | 'resize';
    startX: number;
    startY: number;
    origX: number;
    origY: number;
    origW: number;
    origH: number;
  } | null>(null);

  useEffect(() => {
    if (findOpen) setLayoutDocId(null);
  }, [findOpen]);

  const initialSlideRestored = useRef(false);
  useEffect(() => {
    if (!resumeEnabled || initialSlideRestored.current) return;
    initialSlideRestored.current = true;
    if (savedView?.slide !== undefined && savedView.slide >= 0 && savedView.slide < model.slides.length && savedView.slide !== slideIdx) {
      selectSlide(savedView.slide);
    }
  }, [resumeEnabled, savedView, model.slides.length, slideIdx]);

  useEffect(() => {
    if (!resumeEnabled) return;
    saveDocViewState(docId, {
      viewMode: layoutActive ? 'layout' : 'edit',
      slide: slideIdx,
      selectedElId,
      notesOpen,
    });
  }, [docId, resumeEnabled, layoutActive, slideIdx, selectedElId, notesOpen]);

  useEffect(() => listenJump(({ slide: targetSlide, query }) => {
    if (targetSlide && targetSlide >= 1 && targetSlide <= model.slides.length) {
      selectSlide(targetSlide - 1);
    }
    if (query?.trim()) {
      const q = query.trim().toLowerCase();
      setLayoutDocId(null);
      setSearchQuery(query.trim());
      onFindOpenChange(true);
      const slideIdxTarget = targetSlide ? targetSlide - 1 : slideIdx;
      const targetSlideObj = model.slides[slideIdxTarget];
      const matchEl = targetSlideObj?.elements.find((el) =>
        (el.text ?? '').toLowerCase().includes(q)
        || (el.tableRows ?? []).some((r) => r.some((c) => c.toLowerCase().includes(q))),
      );
      if (matchEl) setSelectedElId(matchEl.id);
    }
  }), [model.slides, slideIdx, onFindOpenChange]);

  useEffect(() => {
    setEditingShapeId(null);
  }, [slideIdx]);

  useEffect(() => {
    if (editingShapeId) {
      shapeTextareaRef.current?.focus();
    }
  }, [editingShapeId]);

  useEffect(() => {
    if (!presenting) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setPresenting(false);
      else if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown') {
        e.preventDefault();
        selectSlide(Math.min(model.slides.length - 1, slideIdx + 1));
      } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
        e.preventDefault();
        selectSlide(Math.max(0, slideIdx - 1));
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [presenting, slideIdx, model, onChange, onSelectSlide]);

  if (!slide) return null;

  const selectedEl = slide.elements.find((e) => e.id === selectedElId) ?? null;

  const updateSlide = (updater: (s: SlideData) => SlideData, recordHistory = true) => {
    const nextSlides = model.slides.map((s, i) => (i === slideIdx ? updater(s) : s));
    const nextModel = { ...model, slides: nextSlides, inPlaceLayoutPatched: false };
    if (recordHistory || model.layoutLocked) history.push(nextModel);
    else onChange(nextModel);
  };

  const updateElement = (elId: string, patch: Partial<SlideElement>, recordHistory = false) => {
    updateSlide(
      (s) => ({
        ...s,
        elements: s.elements.map((el) => (el.id === elId ? { ...el, ...patch } : el)),
      }),
      recordHistory,
    );
  };

  const addSlide = () => {
    const newSlide: SlideData = {
      id: `slide-${Date.now().toString(36)}`,
      background: '#FFFFFF',
      elements: [
        {
          id: `el-${Date.now().toString(36)}-t`,
          type: 'text',
          x: 8,
          y: 12,
          w: 84,
          h: 16,
          text: '제목을 입력하세요',
          fontSize: 30,
          bold: true,
          align: 'left',
          color: '#0F172A',
        },
        {
          id: `el-${Date.now().toString(36)}-b`,
          type: 'text',
          x: 8,
          y: 34,
          w: 84,
          h: 48,
          text: '본문 내용을 입력하세요',
          fontSize: 18,
          align: 'left',
          color: '#334155',
        },
      ],
      notes: '',
    };
    const nextSlides = [
      ...model.slides.slice(0, slideIdx + 1),
      newSlide,
      ...model.slides.slice(slideIdx + 1),
    ];
    history.push({ ...model, slides: nextSlides, activeSlideIndex: slideIdx + 1, inPlaceLayoutPatched: false });
    setSelectedElId(null);
  };

  const duplicateSlide = () => {
    const copy: SlideData = {
      ...slide,
      id: `slide-${Date.now().toString(36)}`,
      elements: slide.elements.map((el, i) => ({
        ...el,
        id: `el-${Date.now().toString(36)}-${i}`,
      })),
    };
    const nextSlides = [
      ...model.slides.slice(0, slideIdx + 1),
      copy,
      ...model.slides.slice(slideIdx + 1),
    ];
    history.push({ ...model, slides: nextSlides, activeSlideIndex: slideIdx + 1, inPlaceLayoutPatched: false });
  };

  const deleteSlide = () => {
    if (model.slides.length <= 1) return;
    const nextSlides = model.slides.filter((_, i) => i !== slideIdx);
    history.push({
      ...model,
      slides: nextSlides,
      activeSlideIndex: Math.max(0, slideIdx - 1),
      inPlaceLayoutPatched: false,
    });
    setSelectedElId(null);
  };

  const moveSlide = (dir: -1 | 1) => {
    const target = slideIdx + dir;
    if (target < 0 || target >= model.slides.length) return;
    const nextSlides = [...model.slides];
    const [removed] = nextSlides.splice(slideIdx, 1);
    nextSlides.splice(target, 0, removed);
    history.push({ ...model, slides: nextSlides, activeSlideIndex: target, inPlaceLayoutPatched: false });
  };

  const addTextBox = () => {
    const id = `el-${Date.now().toString(36)}`;
    updateSlide((s) => ({
      ...s,
      elements: [
        ...s.elements,
        {
          id,
          type: 'text',
          x: 14,
          y: 36,
          w: 60,
          h: 18,
          text: '새 텍스트 상자',
          fontSize: 20,
          color: '#0F172A',
          align: 'left',
        },
      ],
    }));
    setSelectedElId(id);
  };

  const addShape = (shapeKind: 'roundRect' | 'ellipse') => {
    const id = `el-${Date.now().toString(36)}`;
    updateSlide((s) => ({
      ...s,
      elements: [
        ...s.elements,
        {
          id,
          type: 'shape',
          shapeKind,
          x: 34,
          y: 34,
          w: 24,
          h: 24,
          text: '',
          fontSize: 16,
          align: 'center',
          color: '#0F172A',
          fill: '#DBEAFE',
          borderColor: '#1D4ED8',
        },
      ],
    }));
    setSelectedElId(id);
  };

  const addTable = () => {
    const id = `el-${Date.now().toString(36)}`;
    updateSlide((s) => ({
      ...s,
      elements: [
        ...s.elements,
        {
          id,
          type: 'table',
          x: 10,
          y: 34,
          w: 80,
          h: 34,
          tableRows: [
            ['항목', '내용', '비고'],
            ['항목 1', '설명 입력', '진행'],
            ['항목 2', '설명 입력', '완료'],
          ],
        },
      ],
    }));
    setSelectedElId(id);
  };

  const handleImagePick = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        const id = `el-${Date.now().toString(36)}`;
        updateSlide((s) => ({
          ...s,
          elements: [
            ...s.elements,
            {
              id,
              type: 'image',
              x: 20,
              y: 20,
              w: 44,
              h: 44,
              imageDataUrl: reader.result as string,
            },
          ],
        }));
        setSelectedElId(id);
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const deleteSelectedElement = () => {
    if (!selectedElId) return;
    updateSlide((s) => ({
      ...s,
      elements: s.elements.filter((el) => el.id !== selectedElId),
    }));
    setSelectedElId(null);
    setEditingShapeId(null);
  };

  const duplicateSelectedElement = () => {
    if (!selectedEl) return;
    const newId = `el-${Date.now().toString(36)}-dup`;
    const clone: SlideElement = {
      ...selectedEl,
      id: newId,
      x: Math.min(90, selectedEl.x + 3),
      y: Math.min(90, selectedEl.y + 3),
      tableRows: selectedEl.tableRows?.map((r) => [...r]),
    };
    updateSlide((s) => ({
      ...s,
      elements: [...s.elements, clone],
    }));
    setSelectedElId(newId);
  };

  const moveElementLayer = (dir: -1 | 1) => {
    if (!selectedElId) return;
    updateSlide((s) => {
      const idx = s.elements.findIndex((el) => el.id === selectedElId);
      if (idx < 0) return s;
      const target = idx + dir;
      if (target < 0 || target >= s.elements.length) return s;
      const next = [...s.elements];
      const [moved] = next.splice(idx, 1);
      next.splice(target, 0, moved);
      return { ...s, elements: next };
    });
  };

  useEffect(() => {
    if (!presenting) return;
    const onEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        setPresenting(false);
      }
    };
    window.addEventListener('keydown', onEsc);
    return () => window.removeEventListener('keydown', onEsc);
  }, [presenting]);

  useEffect(() => {
    if (layoutActive || presenting || !selectedEl || model.layoutLocked) return;
    const onKey = (e: KeyboardEvent) => {
      const targetEl = e.target as HTMLElement | null;
      const targetTag = targetEl?.tagName;
      if (
        targetTag === 'INPUT' ||
        targetTag === 'TEXTAREA' ||
        targetTag === 'SELECT' ||
        targetEl?.isContentEditable
      ) {
        return;
      }
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'd') {
        e.preventDefault();
        duplicateSelectedElement();
        return;
      }
      if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        deleteSelectedElement();
        return;
      }
      if (
        e.key === 'ArrowLeft' ||
        e.key === 'ArrowRight' ||
        e.key === 'ArrowUp' ||
        e.key === 'ArrowDown'
      ) {
        e.preventDefault();
        const step = e.shiftKey ? 5 : 1;
        const dx = e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0;
        const dy = e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0;
        const maxX = Math.max(0, 100 - selectedEl.w);
        const maxY = Math.max(0, 100 - selectedEl.h);
        updateElement(
          selectedEl.id,
          {
            x: Math.max(0, Math.min(maxX, Math.round((selectedEl.x + dx) * 100) / 100)),
            y: Math.max(0, Math.min(maxY, Math.round((selectedEl.y + dy) * 100) / 100)),
          },
          true,
        );
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  });

  const startPointerDrag = (
    e: React.PointerEvent,
    el: SlideElement,
    mode: 'move' | 'resize',
  ) => {
    e.stopPropagation();
    setSelectedElId(el.id);
    if (model.layoutLocked) return;
    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    dragRef.current = {
      elId: el.id,
      mode,
      startX: e.clientX,
      startY: e.clientY,
      origX: el.x,
      origY: el.y,
      origW: el.w,
      origH: el.h,
    };
  };

  const onCanvasPointerMove = (e: React.PointerEvent) => {
    if (model.layoutLocked) return;
    const drag = dragRef.current;
    const rect = canvasRef.current?.getBoundingClientRect();
    if (!drag || !rect) return;
    const dxPct = ((e.clientX - drag.startX) / rect.width) * 100;
    const dyPct = ((e.clientY - drag.startY) / rect.height) * 100;

    if (drag.mode === 'move') {
      const SNAP_THRESHOLD = 1.2;
      const vCandidates: number[] = [50];
      const hCandidates: number[] = [50];
      for (const other of slide.elements) {
        if (other.id === drag.elId) continue;
        vCandidates.push(other.x, other.x + other.w / 2, other.x + other.w);
        hCandidates.push(other.y, other.y + other.h / 2, other.y + other.h);
      }

      const snapAxis = (pos: number, size: number, candidates: number[]) => {
        const anchors = [pos, pos + size / 2, pos + size];
        let bestDelta = Infinity;
        let guide: number | undefined;
        for (const anchor of anchors) {
          for (const cand of candidates) {
            const delta = cand - anchor;
            if (Math.abs(delta) <= SNAP_THRESHOLD && Math.abs(delta) < Math.abs(bestDelta)) {
              bestDelta = delta;
              guide = cand;
            }
          }
        }
        return {
          pos:
            guide !== undefined
              ? Math.max(0, Math.min(94, Math.round((pos + bestDelta) * 100) / 100))
              : pos,
          guide,
        };
      };

      const rawX = Math.max(0, Math.min(94, drag.origX + dxPct));
      const rawY = Math.max(0, Math.min(94, drag.origY + dyPct));
      const snappedX = snapAxis(rawX, drag.origW, vCandidates);
      const snappedY = snapAxis(rawY, drag.origH, hCandidates);
      setSnapGuides(
        snappedX.guide !== undefined || snappedY.guide !== undefined
          ? { v: snappedX.guide, h: snappedY.guide }
          : null,
      );
      updateElement(drag.elId, {
        x: snappedX.pos,
        y: snappedY.pos,
      });
    } else {
      setSnapGuides(null);
      updateElement(drag.elId, {
        w: Math.max(8, Math.min(100 - drag.origX, drag.origW + dxPct)),
        h: Math.max(6, Math.min(100 - drag.origY, drag.origH + dyPct)),
      });
    }
  };

  const onCanvasPointerUp = () => {
    dragRef.current = null;
    setSnapGuides(null);
  };

  const aspectClass = model.aspectRatio === '4:3' ? 'aspect-[4/3]' : 'aspect-video';
  const slideshowModal = presenting && (
    <div className="fixed inset-0 z-50 bg-zinc-950 flex flex-col items-center justify-center p-4">
      <div className="absolute top-4 right-4 flex items-center gap-2 z-20">
        <span className="text-xs text-zinc-300 font-mono tabular-nums px-2 py-1 rounded bg-white/10">
          {slideIdx + 1} / {model.slides.length}
        </span>
        <button
          type="button"
          onClick={() => setPresenting(false)}
          className="p-2 rounded-full bg-white/15 text-white hover:bg-white/25"
          aria-label={t('발표 종료', 'End presentation')}
        >
          <X className="w-5 h-5" />
        </button>
      </div>

      <div
        className={`relative w-full max-w-[1280px] ${aspectClass} rounded-md overflow-hidden shadow-2xl`}
        style={{ backgroundColor: slide.background }}
      >
        {slide.elements.map((el) => (
          <div
            key={el.id}
            style={{
              position: 'absolute',
              left: `${el.x}%`,
              top: `${el.y}%`,
              width: `${el.w}%`,
              height: `${el.h}%`,
            }}
          >
            {el.type === 'shape' && (
              <div
                className="w-full h-full flex items-center justify-center p-2.5 overflow-hidden"
                style={{
                  backgroundColor: el.fill,
                  border: el.borderColor ? `1.5px solid ${el.borderColor}` : undefined,
                  borderRadius:
                    el.shapeKind === 'ellipse'
                      ? '9999px'
                      : el.shapeKind === 'roundRect'
                        ? '12px'
                        : '0px',
                }}
              >
                {el.text && (
                  <div
                    className="w-full whitespace-pre-wrap leading-snug"
                    style={{
                      fontSize: `${(el.fontSize ?? 16) * 1.15}px`,
                      fontWeight: el.bold ? 700 : 400,
                      fontStyle: el.italic ? 'italic' : 'normal',
                      textAlign: el.align ?? 'center',
                      color: el.color ?? '#0F172A',
                    }}
                  >
                    {el.text}
                  </div>
                )}
              </div>
            )}
            {el.type === 'image' && el.imageDataUrl && (
              <img src={el.imageDataUrl} alt="" className="w-full h-full object-contain" />
            )}
            {el.type === 'text' && (
              <div
                className="w-full h-full whitespace-pre-wrap p-2 leading-snug"
                style={{
                  fontSize: `${(el.fontSize ?? 18) * 1.15}px`,
                  fontWeight: el.bold ? 700 : 400,
                  fontStyle: el.italic ? 'italic' : 'normal',
                  textAlign: el.align ?? 'left',
                  color: el.color ?? '#0F172A',
                }}
              >
                {el.text}
              </div>
            )}
            {el.type === 'table' && el.tableRows && (
              <table className="w-full h-full border-collapse text-sm bg-white text-zinc-900">
                <tbody>
                  {el.tableRows.map((row, rIdx) => (
                    <tr key={rIdx} className={rIdx === 0 ? 'bg-slate-100 font-semibold' : ''}>
                      {row.map((cell, cIdx) => (
                        <td key={cIdx} className="border border-slate-300 px-2 py-1.5">
                          {cell}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        ))}
      </div>

      <div className="mt-5 flex items-center gap-3">
        <button
          type="button"
          disabled={slideIdx === 0}
          onClick={() => selectSlide(Math.max(0, slideIdx - 1))}
          className="inline-flex items-center gap-1 px-4 py-2 rounded-md bg-white/10 text-white text-sm disabled:opacity-30 hover:bg-white/20"
        >
          <ChevronLeft className="w-4 h-4" /> {t('이전', 'Previous')}
        </button>
        <button
          type="button"
          disabled={slideIdx === model.slides.length - 1}
          onClick={() => selectSlide(Math.min(model.slides.length - 1, slideIdx + 1))}
          className="inline-flex items-center gap-1 px-4 py-2 rounded-md bg-white/10 text-white text-sm disabled:opacity-30 hover:bg-white/20"
        >
          {t('다음', 'Next')} <ChevronRight className="w-4 h-4" />
        </button>
      </div>
    </div>
  );

  const switchToEdit = () => setLayoutDocId(null);
  const switchToLayout = () => {
    setLayoutDocId(docId);
    setSelectedElId(null);
    setEditingShapeId(null);
    setSearchQuery('');
    onFindOpenChange(false);
  };
  const modeSwitcher = !layoutActive && model.originalBytes ? (
    <button
      type="button"
      aria-pressed={false}
      data-testid="pptx-mode-layout"
      className="toolbar-btn shrink-0"
      onClick={switchToLayout}
      title={t('원본 양식으로 돌아가기', 'Return to original layout')}
    >
      <Eye className="w-3.5 h-3.5" /> {t('← 원본 양식', '← Original layout')}
    </button>
  ) : null;

  const updateOriginalNotes = (notes: string) => {
    const nextSlides = model.slides.map((s, idx) => (idx === slideIdx ? { ...s, notes } : s));
    const nextModel: PresentationModel = {
      ...model,
      slides: nextSlides,
      inPlaceLayoutPatched: false,
    };
    history.push(nextModel);
  };

  if (layoutActive && model.originalBytes) {
    return (
      <div
        className="flex flex-col h-full min-h-0 relative"
        onKeyDown={(event) => {
          const target = event.target as HTMLElement | null;
          const tag = target?.tagName;
          if (tag === 'INPUT' || tag === 'TEXTAREA') return;
          if ((event.metaKey || event.ctrlKey) && !event.altKey) {
            const key = event.key.toLowerCase();
            if (key === 'z' || key === 'y') {
              event.preventDefault();
              event.stopPropagation();
              if (key === 'y' || event.shiftKey) history.redo();
              else history.undo();
            }
          }
        }}
      >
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

          <div className="toolbar-divider" />
          <span className="inline-flex items-center px-2 py-0.5 rounded bg-emerald-50 dark:bg-emerald-950/50 text-emerald-700 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-800 text-[11px] font-medium shrink-0">
            {planPresentationEdits(model) ? t('원본 양식 편집', 'Edit original layout') : t('변환 사본 필요', 'Converted copy required')}
          </span>

          <div className="flex-1" />

          <button
            type="button"
            data-testid="pptx-notes-toggle"
            onClick={() => setNotesOpen((v) => !v)}
            className={`toolbar-btn shrink-0 ${notesOpen ? 'active' : ''}`}
            title={t('발표자 노트', 'Speaker notes')}
          >
            <StickyNote className="w-3.5 h-3.5" />
            <span>{t('노트', 'Notes')}</span>
          </button>
          <button
            type="button"
            onClick={() => {
              setLayoutDocId(null);
              onFindOpenChange(true);
            }}
            className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
            title={t('슬라이드 검색 (Cmd/Ctrl+F)', 'Find slides (Cmd/Ctrl+F)')}
            aria-label={t('슬라이드 검색', 'Find slides')}
          >
            <Search className="w-4 h-4" />
          </button>
          <button
            type="button"
            aria-pressed={false}
            data-testid="pptx-mode-edit"
            onClick={switchToEdit}
            className="toolbar-btn shrink-0"
            title={t('도형·표·이미지 추가 및 레이아웃 구조 편집', 'Add shapes, tables and images or edit layout')}
          >
            <Edit3 className="w-3.5 h-3.5" />
            <span>{t('구조 편집', 'Edit structure')}</span>
          </button>
          <button
            type="button"
            onClick={() => setPresenting(true)}
            className="inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white hover:opacity-90 shrink-0"
          >
            <Play className="w-3.5 h-3.5" />
            <span>{t('발표', 'Present')}</span>
          </button>
        </div>

        <PptxWysiwygOverlay
          key={docId}
          model={model}
          dirty={Boolean(dirty)}
          onChange={history.push}
          onSelectSlide={selectSlide}
          onSwitchToEdit={switchToEdit}
        />

        {notesOpen && (
          <div className="border-t border-[var(--border)] bg-[var(--surface)] px-3 py-2 shrink-0">
            <div className="text-[11px] font-medium text-[var(--text-secondary)] mb-1">
              {t('슬라이드', 'Slide')} {slideIdx + 1} {t('발표자 노트', 'Speaker notes')}
            </div>
            <textarea
              aria-label={t('발표자 노트', 'Speaker notes')}
              value={slide?.notes ?? ''}
              onChange={(e) => updateOriginalNotes(e.target.value)}
              rows={2}
              placeholder={t('이 슬라이드의 발표자 메모를 입력하세요…', 'Enter speaker notes for this slide…')}
              className="w-full text-xs resize-none rounded border border-[var(--border)] bg-[var(--surface-muted)] px-2.5 py-1.5 text-[var(--text-primary)] outline-none focus:border-[var(--accent)]"
            />
          </div>
        )}

        {slideshowModal}
      </div>
    );
  }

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
        matchCount={searchMatches.length}
        activeMatchIndex={activeMatchIdx}
        onPrev={() => {
          if (searchMatches.length === 0) return;
          const next = (activeMatchIdx - 1 + searchMatches.length) % searchMatches.length;
          setActiveMatchIdx(next);
          selectSlide(searchMatches[next]);
        }}
        onNext={() => {
          if (searchMatches.length === 0) return;
          const next = (activeMatchIdx + 1) % searchMatches.length;
          setActiveMatchIdx(next);
          selectSlide(searchMatches[next]);
        }}
      />

      {/* Slide Toolbar */}
      <div className="editor-subbar flex items-center gap-1.5 px-3 py-1.5 border-b border-[var(--border)] bg-[var(--surface)] overflow-x-auto shrink-0">
        {modeSwitcher}
        {modeSwitcher && <div className="toolbar-divider" />}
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

        <div className="toolbar-divider" />

        {model.layoutLocked && (
          <span role="status" className="text-xs text-[var(--text-secondary)]">
            {t('도형이나 표, 슬라이드 배치를 바꾸려면 원본 고정을 해제하세요.', 'Unlock the original layout to change shapes, tables or slide positions.')}
          </span>
        )}
        <fieldset disabled={model.layoutLocked} className="contents disabled:hidden">
        <button type="button" onClick={addSlide} className="toolbar-btn">
          <Plus className="w-3.5 h-3.5" />
          <span>{t('슬라이드', 'Slide')}</span>
        </button>
        <button type="button" onClick={duplicateSlide} className="toolbar-icon-btn" title={t('복제', 'Duplicate')}>
          <Copy className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={deleteSlide}
          disabled={model.slides.length <= 1}
          className="toolbar-icon-btn text-rose-600 disabled:opacity-35"
          title={t('슬라이드 삭제', 'Delete slide')}
        >
          <Trash2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => moveSlide(-1)}
          disabled={slideIdx === 0}
          className="toolbar-icon-btn disabled:opacity-35"
          title={t('슬라이드 앞으로 이동', 'Move slide earlier')}
          aria-label={t('슬라이드 앞으로 이동', 'Move slide earlier')}
        >
          <ArrowUp className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => moveSlide(1)}
          disabled={slideIdx === model.slides.length - 1}
          className="toolbar-icon-btn disabled:opacity-35"
          title={t('슬라이드 뒤로 이동', 'Move slide later')}
          aria-label={t('슬라이드 뒤로 이동', 'Move slide later')}
        >
          <ArrowDown className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        <button type="button" onClick={addTextBox} className="toolbar-btn">
          <Type className="w-3.5 h-3.5" />
          <span>{t('텍스트', 'Text')}</span>
        </button>
        <button
          type="button"
          onClick={() => addShape('roundRect')}
          className="toolbar-icon-btn"
          title={t('사각형 추가', 'Add rectangle')}
        >
          <Square className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => addShape('ellipse')}
          className="toolbar-icon-btn"
          title={t('원 추가', 'Add circle')}
        >
          <Circle className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={addTable}
          className="toolbar-icon-btn"
          title={t('표 추가', 'Add table')}
        >
          <TableIcon className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => imgInputRef.current?.click()}
          className="toolbar-icon-btn"
          title={t('이미지 추가', 'Add image')}
        >
          <ImagePlus className="w-4 h-4" />
        </button>
        <input
          ref={imgInputRef}
          type="file"
          accept="image/png,image/jpeg,image/gif,image/webp"
          className="hidden"
          onChange={handleImagePick}
        />

        <div className="toolbar-divider" />

        {/* Selected element controls */}
        {selectedEl ? (
          <div className="flex items-center gap-1 shrink-0">
            {(selectedEl.type === 'text' || selectedEl.type === 'shape') && (
              <>
                <input
                  type="number"
                  min={10}
                  max={72}
                  value={selectedEl.fontSize ?? (selectedEl.type === 'shape' ? 16 : 18)}
                  onChange={(e) =>
                    updateElement(
                      selectedEl.id,
                      { fontSize: Number(e.target.value) || 16 },
                      true,
                    )
                  }
                  className="w-13 h-7 px-1.5 text-xs font-mono rounded border border-[var(--border)] bg-[var(--surface)]"
                  title={t('글자 크기', 'Font size')}
                />
                <button
                  type="button"
                  onClick={() => updateElement(selectedEl.id, { bold: !selectedEl.bold }, true)}
                  className={`toolbar-icon-btn ${selectedEl.bold ? 'active' : ''}`}
                  title={t('굵게', 'Bold')}
                >
                  <Bold className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={() => updateElement(selectedEl.id, { italic: !selectedEl.italic }, true)}
                  className={`toolbar-icon-btn ${selectedEl.italic ? 'active' : ''}`}
                  title={t('기울임', 'Italic')}
                >
                  <Italic className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={() => updateElement(selectedEl.id, { align: 'left' }, true)}
                  className={`toolbar-icon-btn ${selectedEl.align === 'left' ? 'active' : ''}`}
                  title={t('텍스트 왼쪽 정렬', 'Align text left')}
                >
                  <AlignLeft className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={() => updateElement(selectedEl.id, { align: 'center' }, true)}
                  className={`toolbar-icon-btn ${selectedEl.align === 'center' ? 'active' : ''}`}
                  title={t('텍스트 가운데 정렬', 'Center text')}
                >
                  <AlignCenter className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={() => updateElement(selectedEl.id, { align: 'right' }, true)}
                  className={`toolbar-icon-btn ${selectedEl.align === 'right' ? 'active' : ''}`}
                  title={t('텍스트 오른쪽 정렬', 'Align text right')}
                >
                  <AlignRight className="w-4 h-4" />
                </button>
                <div className="toolbar-divider" />
              </>
            )}

            {selectedEl.type === 'table' && selectedEl.tableRows && (
              <>
                <button
                  type="button"
                  data-testid="pptx-table-add-row"
                  onClick={() => {
                    const cols = Math.max(1, selectedEl.tableRows![0]?.length ?? 1);
                    const nextRows = [
                      ...selectedEl.tableRows!,
                      Array.from({ length: cols }, () => ''),
                    ];
                    updateElement(selectedEl.id, { tableRows: nextRows }, true);
                  }}
                  className="toolbar-btn text-[11px]"
                  title={t('행 추가', 'Add row')}
                >
                  {t('+행', '+Row')}
                </button>
                <button
                  type="button"
                  data-testid="pptx-table-del-row"
                  disabled={selectedEl.tableRows.length <= 1}
                  onClick={() => {
                    if (selectedEl.tableRows!.length <= 1) return;
                    updateElement(
                      selectedEl.id,
                      { tableRows: selectedEl.tableRows!.slice(0, -1) },
                      true,
                    );
                  }}
                  className="toolbar-btn text-[11px] disabled:opacity-35"
                  title={t('마지막 행 삭제', 'Remove last row')}
                >
                  {t('-행', '−Row')}
                </button>
                <button
                  type="button"
                  data-testid="pptx-table-add-col"
                  onClick={() => {
                    const nextRows = selectedEl.tableRows!.map((r, ri) => [
                      ...r,
                      ri === 0 ? `열 ${r.length + 1}` : '',
                    ]);
                    updateElement(selectedEl.id, { tableRows: nextRows }, true);
                  }}
                  className="toolbar-btn text-[11px]"
                  title={t('열 추가', 'Add column')}
                >
                  {t('+열', '+Col')}
                </button>
                <button
                  type="button"
                  data-testid="pptx-table-del-col"
                  disabled={(selectedEl.tableRows[0]?.length ?? 0) <= 1}
                  onClick={() => {
                    if ((selectedEl.tableRows![0]?.length ?? 0) <= 1) return;
                    updateElement(
                      selectedEl.id,
                      { tableRows: selectedEl.tableRows!.map((r) => r.slice(0, -1)) },
                      true,
                    );
                  }}
                  className="toolbar-btn text-[11px] disabled:opacity-35"
                  title={t('마지막 열 삭제', 'Remove last column')}
                >
                  {t('-열', '−Col')}
                </button>
                <div className="toolbar-divider" />
              </>
            )}

            <div className="flex items-center gap-1 px-1">
              {ELEMENT_COLORS.map((hex) => (
                <button
                  key={hex}
                  type="button"
                  onClick={() =>
                    updateElement(
                      selectedEl.id,
                      selectedEl.type === 'shape' ? { fill: hex } : { color: hex },
                      true,
                    )
                  }
                  className="w-4 h-4 rounded-full border border-black/20 shrink-0"
                  style={{ backgroundColor: hex }}
                  title={t(`색상 ${hex}`, `Color ${hex}`)}
                />
              ))}
            </div>

            <div className="toolbar-divider" />

            <button
              type="button"
              onClick={() => updateElement(selectedEl.id, { x: 4 }, true)}
              className="toolbar-icon-btn"
              title={t('캔버스 왼쪽 맞춤', 'Align left on canvas')}
            >
              <AlignHorizontalJustifyStart className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() =>
                updateElement(selectedEl.id, { x: Math.max(0, (100 - selectedEl.w) / 2) }, true)
              }
              className="toolbar-icon-btn"
              title={t('캔버스 가로 가운데', 'Center horizontally')}
            >
              <AlignHorizontalJustifyCenter className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() =>
                updateElement(selectedEl.id, { x: Math.max(0, 96 - selectedEl.w) }, true)
              }
              className="toolbar-icon-btn"
              title={t('캔버스 오른쪽 맞춤', 'Align right on canvas')}
            >
              <AlignHorizontalJustifyEnd className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() =>
                updateElement(selectedEl.id, { y: Math.max(0, (100 - selectedEl.h) / 2) }, true)
              }
              className="toolbar-icon-btn"
              title={t('캔버스 세로 가운데', 'Center vertically')}
            >
              <AlignVerticalJustifyCenter className="w-4 h-4" />
            </button>

            <div className="toolbar-divider" />

            <button
              type="button"
              onClick={() => moveElementLayer(1)}
              className="toolbar-icon-btn"
              title={t('앞으로 가져오기', 'Bring forward')}
            >
              <BringToFront className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => moveElementLayer(-1)}
              className="toolbar-icon-btn"
              title={t('뒤로 보내기', 'Send backward')}
            >
              <SendToBack className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={duplicateSelectedElement}
              className="toolbar-icon-btn"
              title={t('요소 복제 (Cmd/Ctrl+D)', 'Duplicate element (Cmd/Ctrl+D)')}
              aria-label={t('요소 복제', 'Duplicate element')}
            >
              <CopyPlus className="w-4 h-4" />
            </button>

            <button
              type="button"
              onClick={deleteSelectedElement}
              className="toolbar-btn text-rose-600"
              title={t('선택 요소 삭제', 'Delete selection')}
            >
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          </div>
        ) : (
          <div className="flex items-center gap-1 text-xs text-[var(--text-secondary)] shrink-0">
            <span className="hidden sm:inline">{t('배경', 'Background')}</span>
            {SLIDE_BG_PRESETS.map((hex) => (
              <button
                key={hex}
                type="button"
                onClick={() => updateSlide((s) => ({ ...s, background: hex }))}
                className={`w-4 h-4 rounded border ${
                  slide.background.toUpperCase() === hex
                    ? 'ring-2 ring-[var(--accent)] border-white'
                    : 'border-black/20'
                }`}
                style={{ backgroundColor: hex }}
                title={t(`슬라이드 배경 ${hex}`, `Slide background ${hex}`)}
              />
            ))}
          </div>
        )}

        </fieldset>
        <div className="flex-1" />

        <button
          type="button"
          onClick={() => onFindOpenChange(!findOpen)}
          className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
          title={t('슬라이드 검색 (Cmd/Ctrl+F)', 'Find slides (Cmd/Ctrl+F)')}
          aria-label={t('슬라이드 검색', 'Find slides')}
        >
          <Search className="w-4 h-4" />
        </button>

        <button
          type="button"
          onClick={() => setPresenting(true)}
          className="inline-flex items-center gap-1.5 h-7 px-2.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white hover:opacity-90 shrink-0"
        >
          <Play className="w-3.5 h-3.5" />
          <span>{t('발표', 'Present')}</span>
        </button>
      </div>

      {/* Format-loss warning banner for model-rebuild saves on formatted PPTX */}
      {dirty && (model.originalBytes || protectOriginal) && !planPresentationEdits(model) && (
        <div
          role="alert"
          className="flex items-start gap-2 px-4 py-2 text-xs bg-amber-50 dark:bg-amber-950/40 border-b border-amber-300 dark:border-amber-800 text-amber-950 dark:text-amber-200 shrink-0"
        >
          <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
          <span>
            {(model.preservedFeatures?.length ?? 0) > 0 && <>
              <strong>{model.preservedFeatures?.join(', ')}</strong> {t('서식이 달라질 수 있습니다.', 'Formatting may change.')}{' '}
            </>}
            {t('이 변경은 변환 사본으로 저장해 주세요.', 'Save this change as a converted copy.')}
          </span>
        </div>
      )}

      {/* Main Split: Slide Rail + Stage */}
      <div className="flex-1 min-h-0 flex flex-col-reverse md:flex-row overflow-hidden bg-[var(--canvas)]">
        {/* Slide Thumbnail Rail */}
        <aside className="md:w-48 lg:w-56 border-t md:border-t-0 md:border-r border-[var(--border)] bg-[var(--surface)] overflow-x-auto md:overflow-y-auto p-2 flex md:flex-col gap-2 shrink-0">
          {model.slides.map((s, idx) => {
            const active = idx === slideIdx;
            return (
              <div
                key={s.id}
                onClick={() => {
                  selectSlide(idx);
                  setSelectedElId(null);
                }}
                className={`group cursor-pointer rounded-md p-1.5 border transition-colors shrink-0 w-32 md:w-full ${
                  active
                    ? 'border-[var(--accent)] bg-blue-50/70 dark:bg-blue-950/30'
                    : 'border-[var(--border)] hover:border-[var(--text-secondary)]/40'
                }`}
              >
                <div className="flex items-center justify-between text-[10px] text-[var(--text-secondary)] mb-1 px-0.5 tabular-nums">
                  <span className="font-semibold">{idx + 1}</span>
                  {active && !model.layoutLocked && (
                    <span className="hidden md:inline-flex items-center gap-0.5">
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          moveSlide(-1);
                        }}
                        disabled={idx === 0}
                        className="p-0.5 hover:text-[var(--text-primary)] disabled:opacity-30"
                        title={t('위로', 'Move up')}
                      >
                        <ArrowUp className="w-3 h-3" />
                      </button>
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          moveSlide(1);
                        }}
                        disabled={idx === model.slides.length - 1}
                        className="p-0.5 hover:text-[var(--text-primary)] disabled:opacity-30"
                        title={t('아래로', 'Move down')}
                      >
                        <ArrowDown className="w-3 h-3" />
                      </button>
                    </span>
                  )}
                </div>
                <div
                  className={`relative w-full ${aspectClass} rounded-xs overflow-hidden border border-black/10`}
                  style={{ backgroundColor: s.background }}
                >
                  {s.elements.map((el) => (
                    <div
                      key={el.id}
                      style={{
                        position: 'absolute',
                        left: `${el.x}%`,
                        top: `${el.y}%`,
                        width: `${el.w}%`,
                        height: `${el.h}%`,
                        backgroundColor: el.type === 'shape' ? el.fill : undefined,
                        borderRadius: el.shapeKind === 'ellipse' ? '9999px' : '2px',
                        color: el.color,
                        fontSize: '5px',
                        lineHeight: 1.2,
                        overflow: 'hidden',
                        fontWeight: el.bold ? 700 : 400,
                      }}
                    >
                      {el.type === 'text' && el.text}
                      {el.type === 'shape' && el.text && (
                        <div className="w-full h-full flex items-center justify-center p-0.5 text-center truncate">
                          {el.text}
                        </div>
                      )}
                      {el.type === 'image' && el.imageDataUrl && (
                        <img
                          src={el.imageDataUrl}
                          alt=""
                          className="w-full h-full object-contain"
                        />
                      )}
                    </div>
                  ))}
                </div>
              </div>
            );
          })}
        </aside>

        {/* Slide Stage + Speaker Notes */}
        <div className="flex-1 min-h-0 flex flex-col overflow-hidden">
          <div
            className="flex-1 min-h-0 overflow-auto flex items-center justify-center p-4 sm:p-8"
            onClick={() => {
              setSelectedElId(null);
              setEditingShapeId(null);
            }}
          >
            <div
              data-paper-preview=""
              ref={canvasRef}
              onPointerMove={onCanvasPointerMove}
              onPointerUp={onCanvasPointerUp}
              className={`relative w-full max-w-[920px] ${aspectClass} rounded-md border border-black/15 shadow-sm overflow-hidden select-none`}
              style={{ backgroundColor: slide.background }}
            >
              {slide.elements.map((el) => {
                const isSelected = el.id === selectedElId;
                return (
                  <div
                    key={el.id}
                    data-slide-element-id={el.id}
                    data-testid="slide-element"
                    onClick={(e) => {
                      e.stopPropagation();
                      setSelectedElId(el.id);
                    }}
                    onPointerDown={(e) => {
                      const tag = (e.target as HTMLElement).tagName;
                      if (tag === 'TEXTAREA' || tag === 'INPUT') return;
                      startPointerDrag(e, el, 'move');
                    }}
                    style={{
                      position: 'absolute',
                      left: `${el.x}%`,
                      top: `${el.y}%`,
                      width: `${el.w}%`,
                      height: `${el.h}%`,
                    }}
                    className={`group ${model.layoutLocked ? 'cursor-default' : 'cursor-move'} ${
                      isSelected ? 'ring-2 ring-[var(--accent)] z-10' : 'hover:ring-1 hover:ring-blue-400/60'
                    }`}
                  >
                    {el.type === 'shape' && (
                      <div
                        onDoubleClick={(e) => {
                          e.stopPropagation();
                          setSelectedElId(el.id);
                          setEditingShapeId(el.id);
                        }}
                        className="w-full h-full flex items-center justify-center p-2 overflow-hidden"
                        style={{
                          backgroundColor: el.fill ?? '#DBEAFE',
                          border: el.borderColor ? `1.5px solid ${el.borderColor}` : undefined,
                          borderRadius:
                            el.shapeKind === 'ellipse'
                              ? '9999px'
                              : el.shapeKind === 'roundRect'
                                ? '10px'
                                : '0px',
                        }}
                      >
                        {editingShapeId === el.id ? (
                          <textarea
                            ref={shapeTextareaRef}
                            value={el.text ?? ''}
                            onChange={(e) => updateElement(el.id, { text: e.target.value })}
                            onBlur={() => setEditingShapeId(null)}
                            onKeyDown={(e) => {
                              if (e.key === 'Escape') {
                                e.stopPropagation();
                                setEditingShapeId(null);
                              }
                            }}
                            onPointerDown={(e) => e.stopPropagation()}
                            placeholder={t('도형 텍스트…', 'Shape text…')}
                            style={{
                              fontSize: `${el.fontSize ?? 16}px`,
                              fontWeight: el.bold ? 700 : 400,
                              fontStyle: el.italic ? 'italic' : 'normal',
                              textAlign: el.align ?? 'center',
                              color: el.color ?? '#0F172A',
                            }}
                            className="w-full h-full resize-none bg-transparent outline-none leading-snug"
                          />
                        ) : (
                          <span
                            style={{
                              fontSize: `${el.fontSize ?? 16}px`,
                              fontWeight: el.bold ? 700 : 400,
                              fontStyle: el.italic ? 'italic' : 'normal',
                              textAlign: el.align ?? 'center',
                              color: el.color ?? '#0F172A',
                            }}
                            className="w-full whitespace-pre-wrap break-words leading-snug pointer-events-none"
                          >
                            {el.text || (isSelected ? t('더블클릭해 텍스트 입력', 'Double-click to enter text') : '')}
                          </span>
                        )}
                      </div>
                    )}

                    {el.type === 'image' && el.imageDataUrl && (
                      <img
                        src={el.imageDataUrl}
                        alt={t('슬라이드 이미지', 'Slide image')}
                        draggable={false}
                        className="w-full h-full object-contain pointer-events-none"
                      />
                    )}

                    {el.type === 'text' && (
                      <textarea
                        value={el.text ?? ''}
                        onChange={(e) => updateElement(el.id, { text: e.target.value })}
                        onFocus={() => setSelectedElId(el.id)}
                        style={{
                          fontSize: `${el.fontSize ?? 18}px`,
                          fontWeight: el.bold ? 700 : 400,
                          fontStyle: el.italic ? 'italic' : 'normal',
                          textAlign: el.align ?? 'left',
                          color: el.color ?? '#0F172A',
                          backgroundColor: el.fill ?? 'transparent',
                        }}
                        className="w-full h-full resize-none bg-transparent outline-none p-1.5 leading-snug"
                      />
                    )}

                    {el.type === 'table' && el.tableRows && (
                      <div className="w-full h-full overflow-auto bg-white rounded-xs border border-slate-300 shadow-2xs">
                        <table className="w-full h-full border-collapse text-xs text-zinc-900">
                          <tbody>
                            {el.tableRows.map((row, rIdx) => (
                              <tr key={rIdx} className={rIdx === 0 ? 'bg-slate-100 font-semibold' : ''}>
                                {row.map((cell, cIdx) => (
                                  <td key={cIdx} className="border border-slate-300 p-1">
                                    <input
                                      type="text"
                                      value={cell}
                                      onFocus={() => setSelectedElId(el.id)}
                                      onChange={(e) => {
                                        const nextRows = el.tableRows!.map((r, ri) =>
                                          ri === rIdx
                                            ? r.map((v, ci) => (ci === cIdx ? e.target.value : v))
                                            : r,
                                        );
                                        updateElement(el.id, { tableRows: nextRows });
                                      }}
                                      className="w-full bg-transparent outline-none text-xs"
                                    />
                                  </td>
                                ))}
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    )}

                    {isSelected && !model.layoutLocked && (
                      <div
                        onPointerDown={(e) => startPointerDrag(e, el, 'resize')}
                        className="absolute -right-1.5 -bottom-1.5 w-3.5 h-3.5 rounded-full bg-[var(--accent)] border-2 border-white cursor-nwse-resize"
                        title={t('크기 조절', 'Resize')}
                      />
                    )}
                  </div>
                );
              })}
              {snapGuides?.v !== undefined && (
                <div
                  data-testid="slide-snap-guide"
                  className="pointer-events-none absolute top-0 bottom-0 border-l border-dashed border-rose-500 z-30"
                  style={{ left: `${snapGuides.v}%` }}
                />
              )}
              {snapGuides?.h !== undefined && (
                <div
                  data-testid="slide-snap-guide"
                  className="pointer-events-none absolute left-0 right-0 border-t border-dashed border-rose-500 z-30"
                  style={{ top: `${snapGuides.h}%` }}
                />
              )}
            </div>
          </div>

          {/* Speaker Notes */}
          <div className="border-t border-[var(--border)] bg-[var(--surface)] px-4 py-2 shrink-0">
            <div className="flex items-center justify-between mb-1">
              <span className="text-[11px] font-medium text-[var(--text-secondary)]">
                {t('발표자 노트 (슬라이드', 'Speaker notes (slide ')} {slideIdx + 1} / {model.slides.length})
              </span>
            </div>
            <textarea
              value={slide.notes}
              onChange={(e) => updateSlide((s) => ({ ...s, notes: e.target.value }))}
              rows={2}
              placeholder={t('이 슬라이드의 발표자 메모를 입력하세요…', 'Enter speaker notes for this slide…')}
              className="w-full text-xs resize-none rounded border border-[var(--border)] bg-[var(--surface-muted)] px-2.5 py-1.5 text-[var(--text-primary)] outline-none focus:border-[var(--accent)]"
            />
          </div>
        </div>
      </div>

      {/* Fullscreen Presentation Mode Overlay */}
      {slideshowModal}
    </div>
  );
}
