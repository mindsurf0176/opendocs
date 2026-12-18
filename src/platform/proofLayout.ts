import { t } from '../i18n';
import { comparableFont } from './documentFonts';
import { comparisonGrid } from './layoutComparison';
import { openPrintLayout, type FixedPrintSource } from './printExport';
import { checkpoint, digest, type Warn } from './proofPackage';
import type { FileSnapshot, ProofTarget, SaveChange } from './saveComparison';
import type { PrintTextRun } from './officeLayout';
import { colIndexToLetter } from '../formats/spreadsheet';

type Page = {
  size: string; image?: string; tiles: Int32Array; text: string; positions: string; fonts: string; risks: string[];
  target: ProofTarget; partial: boolean;
};
export type PageResult = { page: number; regions?: string; ratio?: number; target: ProofTarget; size: string; changes: SaveChange[]; partial: boolean };
export type LayoutProof = { count?: number; pages: Map<number, Page>; printed: Set<string> };

// Hash the full raster separately. This small grid is only a visual locator,
// so neither the original nor saved page bitmap survives the current page.
function tileMap(pixels: ImageData) {
  const { width, height, data } = pixels;
  const tiles = new Int32Array(32 * 32);
  const words = new Uint32Array(data.buffer, data.byteOffset, data.byteLength / 4);
  for (let y = 0; y < height; y++) {
    const row = 32 * Math.floor(32 * y / height);
    for (let x = 0; x < width; x++) {
      const tile = row + Math.floor(32 * x / width);
      tiles[tile] = Math.imul(tiles[tile] ^ words[y * width + x], 16777619);
    }
  }
  return tiles;
}

const point = (n: number) => Math.round(n * 1000) / 1000;
function position(run: PrintTextRun) {
  const { x, y, width, height, angle, docx } = run;
  return [x,y,width,height,angle ?? 0].map(point).join(',') + (docx?.clusterBoxes?.map(b =>
    ' ' + b.start + '-' + b.end + '@' + point(b.x) + '+' + point(b.width)).join('') ?? '');
}

function outside(r: PrintTextRun, c: { x: number; y: number; width: number; height: number }) {
  return r.x < c.x - .25 || r.y < c.y - .25 || r.x + r.width > c.x + c.width + .25 || r.y + r.height > c.y + c.height + .25;
}

export async function inspectLayout(file: FileSnapshot, signal: AbortSignal, date: number, warn: Warn,
  progress: (message: string) => void, sheets: string[]): Promise<LayoutProof> {
  const proof: LayoutProof = { pages: new Map(), printed: new Set() };
  const { format, bytes } = file;
  if (!['docx','pptx','pdf','hwp','hwpx','xlsx'].includes(format) || typeof CanvasRenderingContext2D === 'undefined') {
    warn(t('이 형식 또는 환경에서 인쇄 배치 미확인', 'Print layout unavailable for this format or environment'));
    return proof;
  }
  const layout = await openPrintLayout(file.name, { format, bytes } as FixedPrintSource, true, signal, undefined, date);
  const canvas = document.createElement('canvas');
  let budget = 4_000_000;
  try {
    proof.count = layout.count;
    if (!layout.count) warn(t('인쇄할 쪽을 찾지 못했습니다.', 'No printable pages found.'));
    for (let index = 0; index < Math.min(layout.count, 300); index++) {
      await checkpoint(signal);
      const page = index + 1;
      const sheet = sheets.indexOf(layout.sheetName?.(index) ?? '');
      const target = { page, slide: format === 'pptx' ? page : undefined, sheet: sheet >= 0 ? sheet + 1 : undefined };
      progress(t('조판 ', 'Layout ') + page + '/' + layout.count);
      try {
        const size = layout.pageSize(index);
        const { widthPt: width, heightPt: height } = size;
        const grid = comparisonGrid(size, size);
        await layout.render(canvas, index, Math.max(1, Math.floor(width * grid.scale)), 1);
        signal.throwIfAborted();
        const ctx = canvas.getContext('2d');
        if (!ctx || !canvas.width || !canvas.height || canvas.width * canvas.height > 2_000_000) throw Error();
        const pixels = ctx.getImageData(0, 0, canvas.width, canvas.height);
        const image = crypto.subtle ? await digest(new Uint8Array(pixels.data.buffer)) : undefined;
        const runs = await layout.textRuns?.(index);
        const result: Page = { size: point(width) + ' × ' + point(height) + ' pt', image, tiles: tileMap(pixels), text: '', positions: '', fonts: '',
          risks: [], target, partial: !image || !runs?.length || !!layout.hasMissingParts?.() };
        if (!image) warn(t('화면 해시 미확인', 'Rendered image hash unavailable'), target);
        if (layout.hasMissingParts?.()) warn(t('엔진에서 일부 요소 누락', 'Renderer reported missing parts'), target);
        if (!runs?.length) warn(t('글자 위치 미확인 · 빈 쪽 또는 이미지 가능', 'No text positions · possibly blank or image-only'), target);
        for (const run of runs ?? []) {
          const { text, sheetCell: cell } = run;
          const address = cell && colIndexToLetter(cell.col) + (cell.row + 1);
          if (cell) proof.printed.add(cell.sheet + '!' + address);
          const pos = position(run);
          const font = comparableFont(run.fontFamily ?? '') + ' ' + (run.fontSize ?? '');
          budget -= text.length + pos.length + font.length + 3;
          if (budget < 0) { result.partial = true; break; }
          result.text += text;
          result.positions += pos + '\n';
          if (font.trim() && !result.fonts.endsWith(font + '\n')) result.fonts += font + '\n';
          if (!text.trim()) continue;
          const where = address ? { ...target, cell: address } : target;
          const risk = (message: string) => {
            const detail = message + ' · ' + text.slice(0, 55);
            if (result.risks.length < 40) result.risks.push(detail);
            warn(detail, where);
          };
          if (run.angle || run.unverifiedGeometry || ![run.x,run.y,run.width,run.height].every(Number.isFinite) || run.width <= 0 || run.height <= 0) {
            result.partial = true;
            risk(t('회전·경계 미확인', 'Rotation/bounds unverified'));
          } else if (outside(run, { x: 0, y: 0, width, height }) || (run.cell && outside(run, run.cell))) {
            risk(t('용지·셀 경계 초과, 잘림 위험', 'Beyond page/cell bounds, clipping risk'));
          }
          if (/\uFFFD|\u25A1|^#{3,}$/.test(text)) risk(t('글리프 누락·표시 잘림 확인', 'Check missing glyphs or truncated display'));
          if (/OpenDocs (Gothic|Myeongjo|Caladea|Carlito)/.test(font)) warn(t('대체 글꼴 스택 · ', 'Fallback stack · ') + font.slice(0, 100), target);
        }
        proof.pages.set(page, result);
        if (budget < 0) break;
      } catch {
        signal.throwIfAborted();
        warn(t('쪽 렌더링 실패 · 미확인', 'Page rendering failed · unverified'), target);
      } finally {
        canvas.width = canvas.height = 0;
      }
    }
    if (proof.pages.size !== layout.count) warn(t('조판 일부 미확인 · 검사 쪽 ', 'Layout incomplete · inspected pages ') + proof.pages.size + '/' + layout.count);
  } finally {
    layout.destroy();
  }
  return proof;
}

export function comparePages(a: LayoutProof | undefined, b: LayoutProof) {
  const pages: PageResult[] = [];
  for (const page of new Set([...(a?.pages.keys() ?? []), ...b.pages.keys()])) {
    const old = a?.pages.get(page), next = b.pages.get(page);
    const { target, size } = (next ?? old)!;
    const changes: SaveChange[] = [];
    let regions = '';
    const add = (label: string, before?: string, after?: string) => {
      if (before !== after) changes.push({ location: label, before, after, target });
    };
    if (old && next) {
      add(t('용지', 'Paper'), old.size, next.size);
      if (old.image && next.image && old.image !== next.image) {
        add(t('화면 변화 · SHA-256 앞 12자', 'Rendered change · SHA-256 prefix'), old.image.slice(0,12), next.image.slice(0,12));
        if (old.size === next.size) next.tiles.forEach((hash, i) => {
          if (hash !== old.tiles[i]) regions += 'M' + (i % 32) + ' ' + Math.floor(i / 32) + 'h1v1h-1z';
        });
      }
      if (old.text && next.text || !old.partial && !next.partial) {
        add(t('쪽 내 글자', 'Page text'), old.text, next.text);
        add(t('글자 위치 · x,y,너비,높이(pt),각도(rad)', 'Text · x,y,width,height (pt),angle (rad)'), old.positions, next.positions);
        add(t('표시 글꼴', 'Rendered font'), old.fonts, next.fonts);
      } else if (old.text && !next.text) add(t('글자 누락 여부 확인', 'Check for missing text'), old.text, undefined);
      add(t('잘림·표시 위험', 'Clipping/display risk'), old.risks.join('\n'), next.risks.join('\n'));
    } else if (a?.count !== undefined && b.count !== undefined && page > Math.min(a.count, b.count)) {
      add(t('쪽 추가·누락', 'Page added/missing'), old?.size, next?.size);
    }
    const [w,h] = size.split(' × ').map(parseFloat);
    pages.push({ page, target, size, changes, regions, ratio: w / h, partial: !!(old?.partial || next?.partial || !next || !old) });
  }
  return pages;
}
