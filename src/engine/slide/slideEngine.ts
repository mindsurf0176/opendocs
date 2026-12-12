import type { EngineRect, EngineTextStyle, TextMeasureFn } from '../types';

export interface SlideElement extends EngineRect {
  id: string;
  kind: 'shape' | 'text' | 'table' | 'image';
  shape?: 'rect' | 'roundRect' | 'ellipse';
  text?: string;
  style?: Partial<EngineTextStyle> & { align?: 'left' | 'center' | 'right' };
  imageDataUrl?: string;
  fill?: string;
  stroke?: string;
  /** Clockwise rotation in degrees about element center. */
  rotation?: number;
  rows?: string[][];
  padding?: number;
}
export interface EngineSlide { width: number; height: number; background?: string; elements: SlideElement[] }
export type ResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
export interface SnapGuide { axis: 'x' | 'y'; position: number; delta: number; source: 'slide' | 'element' }
export const defaultSlideTextStyle: EngineTextStyle = { fontFamily: 'sans-serif', fontSize: 20, color: '#18181b' };

/** Last element is topmost. Rotation and ellipse geometry are respected. */
export function pointToElement(elements: readonly SlideElement[], x: number, y: number): SlideElement | null {
  for (let i = elements.length - 1; i >= 0; i--) {
    const e = elements[i], cx = e.x + e.w / 2, cy = e.y + e.h / 2;
    const angle = -(e.rotation ?? 0) * Math.PI / 180;
    const dx = (x - cx) * Math.cos(angle) - (y - cy) * Math.sin(angle);
    const dy = (x - cx) * Math.sin(angle) + (y - cy) * Math.cos(angle);
    if (e.w <= 0 || e.h <= 0) continue;
    if (e.shape === 'ellipse' ? (dx / (e.w / 2)) ** 2 + (dy / (e.h / 2)) ** 2 <= 1 : Math.abs(dx) <= e.w / 2 && Math.abs(dy) <= e.h / 2) return e;
  }
  return null;
}
/** The nearest guide on each axis wins; applying delta snaps the moving element. */
export function computeSnapGuides(element: EngineRect & { id?: string }, siblings: readonly SlideElement[], slideWidth: number, slideHeight: number, threshold = 6): SnapGuide[] {
  const guides: SnapGuide[] = [];
  for (const axis of ['x', 'y'] as const) {
    const origin = element[axis], extent = axis === 'x' ? element.w : element.h;
    const points = [origin, origin + extent / 2, origin + extent];
    const targets: { position: number; source: SnapGuide['source'] }[] = [{ position: (axis === 'x' ? slideWidth : slideHeight) / 2, source: 'slide' }];
    for (const s of siblings) {
      if (element.id !== undefined && s.id === element.id) continue;
      const start = s[axis], length = axis === 'x' ? s.w : s.h;
      for (const position of [start, start + length / 2, start + length]) targets.push({ position, source: 'element' });
    }
    let best: SnapGuide | undefined;
    for (const target of targets) for (const point of points) {
      const delta = target.position - point;
      if (Math.abs(delta) <= threshold && (!best || Math.abs(delta) < Math.abs(best.delta))) best = { axis, ...target, delta };
    }
    if (best) guides.push(best);
  }
  return guides;
}
/** Resize in slide axes, preserving opposite edges; optionally clamp to slide bounds. */
export function resizeElement<T extends EngineRect>(element: T, handle: ResizeHandle, dx: number, dy: number, bounds?: { width: number; height: number }, minSize = 12): T {
  const maxW = Math.max(0, bounds?.width ?? Infinity), maxH = Math.max(0, bounds?.height ?? Infinity);
  const minW = Math.min(Math.max(0, minSize), maxW), minH = Math.min(Math.max(0, minSize), maxH);
  let left = Math.max(0, Math.min(maxW - minW, element.x)), top = Math.max(0, Math.min(maxH - minH, element.y));
  let right = Math.max(left + minW, Math.min(maxW, element.x + element.w)), bottom = Math.max(top + minH, Math.min(maxH, element.y + element.h));
  if (handle.includes('w')) left = Math.max(0, Math.min(right - minW, left + dx));
  if (handle.includes('e')) right = Math.min(maxW, Math.max(left + minW, right + dx));
  if (handle.includes('n')) top = Math.max(0, Math.min(bottom - minH, top + dy));
  if (handle.includes('s')) bottom = Math.min(maxH, Math.max(top + minH, bottom + dy));
  return { ...element, x: left, y: top, w: right - left, h: bottom - top };
}
/** Preserves explicit newlines and whitespace, wraps ASCII words and CJK graphemes. */
export function wrapSlideText(text: string, width: number, measure: TextMeasureFn, style: EngineTextStyle = defaultSlideTextStyle): string[] {
  const segmenter = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
  const lines: string[] = [];
  for (const paragraph of text.replace(/\r\n?/g, '\n').split('\n')) {
    let line = '';
    const tokens: string[] = [];
    for (const { segment } of segmenter.segment(paragraph)) {
      if (/^[\x21-\x7e]+$/.test(segment) && tokens.length && /^[\x21-\x7e]+$/.test(tokens[tokens.length - 1])) tokens[tokens.length - 1] += segment;
      else tokens.push(segment);
    }
    for (const token of tokens) {
      if (line && measure(line + token, style) > Math.max(0, width)) { lines.push(line); line = ''; }
      for (const { segment } of segmenter.segment(token)) {
        if (line && measure(line + segment, style) > Math.max(0, width)) { lines.push(line); line = ''; }
        line += segment;
      }
    }
    lines.push(line);
  }
  return lines;
}
