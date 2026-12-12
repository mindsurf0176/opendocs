import { useRef, useState } from 'react';
import type { PresentationModel } from '../../types/document';
import { createDirtyBlockTracker } from '../index';
import type { DirtyBlockTracker } from '../index';
import { UnifiedSlideCanvas } from '../slide/UnifiedSlideCanvas';
import type { EngineSlide } from '../slide/slideEngine';
import { engineSlideToPresentationSlide, presentationSlideToEngineSlide } from './slideAdapter';

export interface UnifiedSlideEditorBridgeProps {
  model: PresentationModel;
  onChange: (nextModel: PresentationModel) => void;
  tracker?: DirtyBlockTracker;
  width?: number;
  height?: number;
  readOnly?: boolean;
}

/** The canvas owns snap guides, pointer resize/drag, and live CJK/IME wrapping. */
export function UnifiedSlideEditorBridge({ model, onChange, tracker, width, height, readOnly = false }: UnifiedSlideEditorBridgeProps) {
  const [localTracker] = useState(createDirtyBlockTracker);
  const dirtyTracker = tracker ?? localTracker;
  const latest = useRef(model);
  latest.current = model;
  const [selection, setSelection] = useState<{ slideId: string; elementId: string } | null>(null);
  const index = Math.max(0, Math.min(model.activeSlideIndex, model.slides.length - 1));
  const slide = model.slides[index];
  const engineSlide = slide ? presentationSlideToEngineSlide(slide, model.aspectRatio) : null;
  const selectedTable = slide?.elements.find(element =>
    element.type === 'table' && selection?.slideId === slide.id && element.id === selection.elementId);

  function changeSlide(next: EngineSlide) {
    if (readOnly || !slide) return;
    const current = latest.current;
    const baseSlide = current.slides[index];
    if (!baseSlide || baseSlide.id !== slide.id) return;
    const updated = engineSlideToPresentationSlide(baseSlide, next.elements, current.aspectRatio, dirtyTracker);
    if (updated === baseSlide) return;
    const nextModel = { ...current, inPlaceLayoutPatched: false,
      slides: current.slides.map((item, i) => i === index ? updated : item) };
    latest.current = nextModel; onChange(nextModel);
  }

  function navigate(offset: number) {
    const current = latest.current;
    const nextIndex = Math.max(0, Math.min(current.slides.length - 1, index + offset));
    if (!current.slides.length || nextIndex === index) return;
    setSelection(null);
    const next = { ...current, activeSlideIndex: nextIndex };
    latest.current = next; onChange(next);
  }

  return <div className="unified-slide-editor-bridge">
    <nav aria-label="슬라이드 탐색">
      <button type="button" disabled={!slide || index === 0} onClick={() => navigate(-1)}>이전 슬라이드</button>
      <span aria-live="polite">{slide ? index + 1 : 0} / {model.slides.length}</span>
      <button type="button" disabled={!slide || index >= model.slides.length - 1} onClick={() => navigate(1)}>다음 슬라이드</button>
    </nav>
    {slide && engineSlide ? <UnifiedSlideCanvas key={slide.id} slide={engineSlide} width={width} height={height}
      readOnly={readOnly} onChange={changeSlide}
      onSelectionChange={elementId => setSelection(elementId ? { slideId: slide.id, elementId } : null)} />
      : <p>슬라이드가 없습니다.</p>}
    {selectedTable && <fieldset>
      <legend>선택한 표 편집</legend>
      {(selectedTable.tableRows ?? []).map((row, r) => <div key={r}>
        {row.map((cell, c) => <textarea key={c} aria-label={`표 ${r + 1}행 ${c + 1}열`} value={cell} readOnly={readOnly}
          onChange={event => {
            if (readOnly) return;
            const current = latest.current.slides[index];
            if (!current || current.id !== slide?.id) return;
            const next = presentationSlideToEngineSlide(current, latest.current.aspectRatio);
            const table = next.elements.find(element => element.id === selectedTable.id);
            if (!table?.rows?.[r]) return;
            table.rows[r][c] = event.target.value;
            changeSlide(next);
          }} />)}
      </div>)}
    </fieldset>}
  </div>;
}
