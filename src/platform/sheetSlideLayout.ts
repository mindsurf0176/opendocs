import { comparableFont, officeOptions } from './documentFonts';
import JSZip from 'jszip';
import type { NodeCanvasFactory } from '@silurus/ooxml/node';
import type { PptxTextRunInfo } from '@silurus/ooxml/pptx';
import { fitSlideRuns, pptxTextAddress, readSlideLayout, slidePathsInOrder, type SlideFitTarget } from '../formats/pptxAnchors';
import { fitXlsxCells, type CellFitTarget } from '../formats/xlsxInPlace';
import { compareSpreadsheetLayout } from './xlsxLayoutCheck';

const nodeHost = import.meta.env.SSR || import.meta.env.MODE === 'test';
const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
const compact = (text: string) => text.replace(/\s/g, '');
type Canvas = HTMLCanvasElement;

async function nodeCanvas() {
  if (nodeHost) return (await import('./formLayout')).loadNodeCanvas();
}

function createCanvas(factory?: NodeCanvasFactory): Canvas {
  return factory ? factory.createCanvas(1, 1) as unknown as Canvas : document.createElement('canvas');
}

async function openDeck(bytes: Uint8Array, factory?: NodeCanvasFactory) {
  const zip = await JSZip.loadAsync(bytes);
  const paths = await slidePathsInOrder(zip);
  const canvas = createCanvas(factory);
  const widthFor = (w: number, h: number) => {
    if (!(w > 0 && h > 0)) throw new Error('슬라이드 크기 오류');
    return Math.max(1, Math.floor(1280 * Math.min(1, w / h)));
  };
  if (nodeHost && factory) {
    const { openPptxPresentation, installOffscreenCanvasShim, installImageBitmapShim } = await (await import('./formLayout')).loadNodeOffice();
    const { renderSlide } = await import('@silurus/ooxml/pptx');
    const deck = await openPptxPresentation(Uint8Array.from(bytes));
    const slides = deck.slides();
    const { slideWidth: w, slideHeight: h, slideCount: count } = deck;
    return {
      zip, paths, canvas, w, h, count,
      async paint(index: number) {
        const { value: slide } = await slides.next();
        if (!slide || slide.parseError || slide.index !== index) throw new Error('슬라이드 해석 오류');
        const runs: PptxTextRunInfo[] = [];
        const release = installOffscreenCanvasShim(factory);
        const releaseImages = installImageBitmapShim(factory);
        try {
          await renderSlide(canvas, slide, w, h, {
            width: widthFor(w, h), dpr: 1, skipMediaControls: true,
            fetchImage: (path, mime) => deck.getImage(path, mime), fetchMedia: path => deck.getMedia(path),
          }, run => runs.push(run));
          return runs;
        } finally {
          releaseImages();
          release();
        }
      },
      close: () => {
        canvas.width = 0;
        canvas.height = 0;
        deck.close();
      },
    };
  }
  const { PptxPresentation, fontResolver } = await import('@silurus/ooxml/pptx');
  const deck = await PptxPresentation.load(Uint8Array.from(bytes).buffer, officeOptions(fontResolver));
  const { slideWidth: w, slideHeight: h, slideCount: count } = deck;
  return {
    zip, paths, canvas, w, h, count,
    async paint(index: number) {
      const runs: PptxTextRunInfo[] = [];
      await deck.renderSlide(canvas, index, {
        width: widthFor(w, h), dpr: 1, skipMediaControls: true, onTextRun: run => runs.push({ ...run, font: comparableFont(run.font) }),
      });
      if (deck.partFailures.length) throw new Error('일부 슬라이드 렌더링 오류');
      return runs;
    },
    close: () => {
      canvas.width = 0;
      canvas.height = 0;
      deck.destroy();
    },
  };
}

type Deck = Awaited<ReturnType<typeof openDeck>>;
const runKey = (run: PptxTextRunInfo) => run.origin === 'slide'
  ? pptxTextAddress(run.shapeId, run.tableCell?.row, run.tableCell?.column) : null;

function withinShape(run: PptxTextRunInfo) {
  const { inShapeX: x, inShapeY: y, w, h, shapeW, shapeH } = run;
  return x >= -1 && y >= -1 && x + w <= shapeW + 1 && y + h <= shapeH + 1;
}

function compareRunBounds(before: PptxTextRunInfo[], after: PptxTextRunInfo[]) {
  const container = (r: PptxTextRunInfo) =>
    [r.shapeX, r.shapeY, r.shapeW, r.shapeH, r.rotation, r.shapeFlipH, r.shapeFlipV, r.elementIndex];
  return !before.length || !after.length || same(container(before[0]), container(after[0]));
}

// Erase the old and new glyphs on both canvases, keeping borders, pictures,
// neighbouring table cells and the untouched background in the comparison.
function eraseRun(ctx: CanvasRenderingContext2D, run: PptxTextRunInfo) {
  ctx.save();
  ctx.translate(run.shapeX + run.shapeW / 2, run.shapeY + run.shapeH / 2);
  ctx.rotate((run.rotation + (run.textBodyRotation ?? 0)) * Math.PI / 180);
  ctx.scale(run.shapeFlipH ? -1 : 1, run.shapeFlipV ? -1 : 1);
  const pad = Math.ceil(run.fontSize * 0.2);
  ctx.clearRect(Math.floor(run.inShapeX - run.shapeW / 2) - pad, Math.floor(run.inShapeY - run.shapeH / 2) - pad,
    Math.ceil(run.w) + pad * 2 + 1, Math.ceil(run.h) + pad * 2 + 1);
  ctx.restore();
}

async function compareSlide(a: Deck, b: Deck, index: number, targets?: SlideFitTarget[]) {
  const left = await readSlideLayout(a.zip, a.paths[index]);
  const right = await readSlideLayout(b.zip, b.paths[index]);
  if (!same(left.geometry, right.geometry)) return '도형이나 표의 원래 위치 또는 크기가 달라집니다.';
  const before = await a.paint(index);
  const after = await b.paint(index);
  const changed = new Set<string>();
  let overflow: string | null = null;
  for (const [key, text] of right.texts) {
    const prior = left.texts.get(key);
    if (same(prior, text)) continue;
    if (text.length !== 1 || prior?.length !== 1) return `${key}의 원본 위치를 확인할 수 없습니다.`;
    changed.add(key);
    const oldRuns = before.filter(r => runKey(r) === key);
    const newRuns = after.filter(r => runKey(r) === key);
    if (!compareRunBounds(oldRuns, newRuns)) return `${key}의 위치 또는 크기가 달라집니다.`;
    if (newRuns.some(r => r.text.trim() && !withinShape(r)) ||
        !compact(newRuns.map(r => r.text).join('')).includes(compact(text[0]))) {
      const issue = `${key}의 내용이 원래 칸을 벗어나거나 잘립니다. 내용을 줄여 주세요.`;
      const area = newRuns.reduce((sum, r) => sum + r.w * r.h, 0);
      if (!targets || !newRuns.length || area > newRuns[0].shapeW * newRuns[0].shapeH * 2 ||
          newRuns.some(r => r.rotation || r.textBodyRotation)) return issue;
      targets.push({ path: b.paths[index], key, before: prior[0], after: text[0] });
      overflow ??= issue;
    }
  }
  if (overflow) return overflow;
  const edited = (r: PptxTextRunInfo) => changed.has(runKey(r) ?? '');
  if (!same(before.filter(r => !edited(r)), after.filter(r => !edited(r)))) {
    return '수정하지 않은 글자나 표 셀의 배치가 달라집니다.';
  }
  const mask = [...before.filter(edited), ...after.filter(edited)];
  const pixels = (canvas: Canvas) => {
    const ctx = canvas.getContext('2d')!;
    ctx.resetTransform();
    for (const run of mask) eraseRun(ctx, run);
    return new Uint32Array(ctx.getImageData(0, 0, canvas.width, canvas.height).data.buffer);
  };
  const src = pixels(a.canvas);
  const dst = pixels(b.canvas);
  if (src.length !== dst.length || src.some((pixel, i) => pixel !== dst[i])) return '수정하지 않은 영역의 표시가 달라집니다.';
  return null;
}

async function compareSlides(original: Uint8Array, edited: Uint8Array, targets?: SlideFitTarget[]) {
  const factory = await nodeCanvas();
  const a = await openDeck(original, factory);
  let b: Deck | undefined;
  try {
    b = await openDeck(edited, factory);
    if (!same(a.paths, b.paths) || a.count !== b.count || a.count !== a.paths.length || !a.count || a.w !== b.w || a.h !== b.h) {
      return '슬라이드 수나 순서, 용지 크기가 달라집니다.';
    }
    let problem: string | null = null;
    for (let index = 0; index < a.count; index++) {
      const size = targets?.length;
      const issue = await compareSlide(a, b, index, targets);
      if (issue) {
        problem ??= `${index + 1}번 슬라이드 · ${issue}`;
        if (size === targets?.length) return problem;
      }
    }
    return problem;
  } finally {
    await Promise.all([a.close(), b?.close()]);
  }
}

async function verify(format: string, check: () => Promise<string | null>) {
  try {
    const issue = await check();
    return issue && `원본 고정 · ${issue}`;
  } catch (error) {
    const message = error instanceof Error ? error.message : '';
    return `원본 고정 · ${format}의 배치를 확인할 수 없어 저장을 중단했습니다. ${message}`.trim();
  }
}

/** Fitting is provisional. Only the bytes of a fully rechecked candidate
 * can leave this function. The edit model and original bytes stay untouched. */
export async function fitOfficeLayout(format: 'pptx' | 'xlsx', original: Uint8Array, edited: Uint8Array):
    Promise<{ bytes: Uint8Array; note?: string }> {
  if (format === 'xlsx') {
    const targets: CellFitTarget[] = [];
    const issue = await verify('XLSX', async () => compareSpreadsheetLayout(original, edited, await nodeCanvas(), targets));
    if (!issue) return { bytes: edited };
    if (targets.length) {
      const fitted = await fitXlsxCells(edited, targets);
      if (fitted && !await verify('XLSX', async () =>
        compareSpreadsheetLayout(original, fitted.bytes, await nodeCanvas(), undefined, fitted.styles))) {
        return { bytes: fitted.bytes, note: '입력한 셀에만 너비 맞춤 적용' };
      }
    }
    throw new Error(issue);
  }
  const targets: SlideFitTarget[] = [];
  const issue = await verify('PPTX', () => compareSlides(original, edited, targets));
  if (!issue) return { bytes: edited };
  if (targets.length) {
    for (const scale of [1, 0.95, 0.9, 0.8]) {
      const bytes = await fitSlideRuns(edited, targets, scale);
      if (!bytes) break;
      if (!await verifyPptxLayout(original, bytes)) {
        return { bytes, note: scale === 1 ? '입력한 글자 자간 맞춤' : '입력한 글자 크기·자간 맞춤' };
      }
    }
  }
  throw new Error(issue);
}

export function verifyPptxLayout(original: Uint8Array, edited: Uint8Array) {
  return verify('PPTX', () => compareSlides(original, edited));
}

export function verifyXlsxLayout(original: Uint8Array, edited: Uint8Array) {
  return verify('XLSX', async () => compareSpreadsheetLayout(original, edited, await nodeCanvas()));
}
