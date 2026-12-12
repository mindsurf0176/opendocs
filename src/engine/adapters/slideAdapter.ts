import type { PresentationModel, SlideData, SlideElement as PresentationElement } from '../../types/document';
import type { DirtyBlockTracker } from '../index';
import type { EngineSlide, SlideElement } from '../slide/slideEngine';
import type { EngineTextStyle } from '../types';

export type SlideAspectRatio = PresentationModel['aspectRatio'];
/** Alignment is retained here because the current canvas text style has no align field. */
export type PresentationEngineElement = SlideElement & {
  style?: Partial<EngineTextStyle> & { align?: PresentationElement['align'] };
};

function dimensions(aspectRatio: SlideAspectRatio) {
  return { width: 960, height: aspectRatio === '4:3' ? 720 : 540 };
}

function toEngine(element: PresentationElement, width: number, height: number): PresentationEngineElement {
  return {
    id: element.id, kind: element.type === 'image' ? 'shape' : element.type,
    x: element.x * width / 100, y: element.y * height / 100,
    w: element.w * width / 100, h: element.h * height / 100,
    shape: element.type === 'shape' ? (element.shapeKind === 'ellipse' ? 'ellipse' : 'rect') : undefined,
    text: element.text, fill: element.fill, stroke: element.borderColor,
    style: {
      fontSize: element.fontSize ?? (element.type === 'text' ? 18 : 16),
      bold: element.bold, italic: element.italic, color: element.color,
      align: element.align ?? (element.type === 'shape' ? 'center' : 'left'),
    },
    rows: element.tableRows?.map(row => [...row]),
  };
}

/** Images have no engine counterpart; reverse conversion retains them verbatim. */
export function presentationSlideToEngineSlide(slide: SlideData, aspectRatio: SlideAspectRatio): EngineSlide & { elements: PresentationEngineElement[] } {
  const size = dimensions(aspectRatio);
  return { ...size, background: slide.background, elements: slide.elements
    .filter(element => element.type !== 'image').map(element => toEngine(element, size.width, size.height)) };
}

function sameRows(a?: string[][], b?: string[][]) {
  return a === b || (!!a && !!b && a.length === b.length && a.every((row, r) =>
    row.length === b[r].length && row.every((cell, c) => cell === b[r][c])));
}

/** Patch only edited properties, retaining original objects and unsupported metadata. */
export function engineSlideToPresentationSlide(
  baseSlide: SlideData,
  engineElements: readonly SlideElement[],
  aspectRatio: SlideAspectRatio,
  tracker?: DirtyBlockTracker,
): SlideData {
  const { width, height } = dimensions(aspectRatio);
  const byId = new Map(engineElements.map(element => [element.id, element as PresentationEngineElement]));
  const knownIds = new Set(baseSlide.elements.map(element => element.id));
  let changed = false;
  const elements: PresentationElement[] = [];
  for (const original of baseSlide.elements) {
    if (original.type === 'image') { elements.push(original); continue; }
    const edited = byId.get(original.id);
    if (!edited) { changed = true; tracker?.markDirty(`${baseSlide.id}:${original.id}`); continue; }
    const before = toEngine(original, width, height);
    const patch: Partial<PresentationElement> = {};
    for (const key of ['x', 'y', 'w', 'h'] as const) {
      if (edited[key] !== before[key]) patch[key] = edited[key] / (key === 'x' || key === 'w' ? width : height) * 100;
    }
    for (const key of ['text', 'fill'] as const) {
      if (edited[key] !== before[key]) patch[key] = edited[key];
    }
    if (edited.stroke !== before.stroke) patch.borderColor = edited.stroke;
    for (const key of ['fontSize', 'bold', 'italic', 'color', 'align'] as const) {
      if (edited.style?.[key] !== before.style?.[key]) Object.assign(patch, { [key]: edited.style?.[key] });
    }
    if (edited.shape !== before.shape) patch.shapeKind = edited.shape;
    if (!sameRows(edited.rows, before.rows)) patch.tableRows = edited.rows?.map(row => [...row]);
    if (Object.keys(patch).length) {
      elements.push({ ...original, ...patch }); changed = true;
      tracker?.markDirty(`${baseSlide.id}:${original.id}`);
    } else elements.push(original);
  }
  for (const edited of engineElements) {
    if (knownIds.has(edited.id)) continue;
    const style = (edited as PresentationEngineElement).style;
    elements.push({
      id: edited.id, type: edited.kind,
      x: edited.x / width * 100, y: edited.y / height * 100,
      w: edited.w / width * 100, h: edited.h / height * 100,
      text: edited.text, fill: edited.fill, borderColor: edited.stroke, shapeKind: edited.shape,
      fontSize: style?.fontSize, bold: style?.bold, italic: style?.italic,
      color: style?.color, align: style?.align, tableRows: edited.rows?.map(row => [...row]),
    });
    changed = true; tracker?.markDirty(`${baseSlide.id}:${edited.id}`);
  }
  return changed ? { ...baseSlide, elements } : baseSlide;
}
