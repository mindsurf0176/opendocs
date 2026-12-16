import type { EditRegion } from './layoutComparison';
import type { OfficeLayout, PrintTextRun } from './officeLayout';
import { inspectTextInkTile, textInkProbes, textInkWarnings } from './preciseTextInk';

export const LOCAL_DPI = 300;
export const LOCAL_TILE = 512;
// 80 MB of RGBA pixels: one backing canvas, retained original tiles and one
// edited tile readback. Renderer-owned caches are outside this budget.
export const LOCAL_PIXEL_BUDGET = 20_000_000;
export const LOCAL_CHECK_LIMITATION = '픽셀 비교와 글자 경계 검사는 글리프 내부 잘림, 겹침, 가림 또는 잘못된 대체 글꼴을 완전히 판별하지 못합니다. 저장 전 출력 화면을 확인하세요.';
const scale = LOCAL_DPI / 72;

export function localPlan(size: ReturnType<OfficeLayout['pageSize']>, displayScale: number, box: EditRegion) {
  const width = Math.ceil(size.widthPt * scale);
  const renderScale = width / size.widthPt;
  const height = Math.ceil(size.heightPt * renderScale);
  if (![width, height, displayScale].every(Number.isFinite) || displayScale <= 0 || width < 1 || height < 1 ||
      width + 1 > 16384 || height + 1 > 16384 || (width + 1) * (height + 1) + 2 * LOCAL_TILE ** 2 > LOCAL_PIXEL_BUDGET)
    throw Error('300 dpi 정밀 검사 메모리 한도를 초과합니다. 이 용지는 안전하게 검사할 수 없습니다.');
  if (![box.left, box.top, box.right, box.bottom].every(Number.isFinite) ||
      box.left < 0 || box.top < 0 || box.right < box.left || box.bottom < box.top ||
      box.left / displayScale >= size.widthPt || box.top / displayScale >= size.heightPt)
    throw Error('수정 범위를 다시 지정하세요.');
  // Rhwp pageSize rounds CSS pixels to one decimal; its native canvas uses
  // unrounded geometry and can ceil to one extra pixel. Reserve that pixel
  // before rendering, and compare it too when the halo reaches the page edge.
  // The low-resolution mask denotes whole pixels, including its right/bottom.
  const selected = {
    left: Math.max(0, Math.floor(box.left / displayScale * renderScale)),
    top: Math.max(0, Math.floor(box.top / displayScale * renderScale)),
    right: Math.min(width - 1, Math.ceil((box.right + 1) / displayScale * renderScale) - 1),
    bottom: Math.min(height - 1, Math.ceil((box.bottom + 1) / displayScale * renderScale) - 1),
  };
  // Inspect a physical 3pt halo too: subpixel spill can vanish in the preview.
  const pad = Math.ceil(3 * scale);
  const clip = { left: Math.max(0, selected.left - pad), top: Math.max(0, selected.top - pad),
    right: Math.min(width, selected.right + pad), bottom: Math.min(height, selected.bottom + pad) };
  const retainedPixels = LOCAL_PIXEL_BUDGET - (width + 1) * (height + 1) - LOCAL_TILE ** 2;
  return { width, height, selected, clip, retainedPixels };
}

export function compareLocalTile(before: ImageData, after: ImageData, x: number, y: number, selected: EditRegion) {
  if (before.width !== after.width || before.height !== after.height || before.data.length !== after.data.length)
    throw Error('300 dpi 타일 크기가 다릅니다.');
  let changed = 0, edgeInk = false;
  const margin = Math.ceil(scale); // 1pt safety band, not an OCR claim.
  for (let i = 0; i < before.data.length; i += 4) {
    const a = before.data, b = after.data;
    if (a[i] === b[i] && a[i + 1] === b[i + 1] && a[i + 2] === b[i + 2] && a[i + 3] === b[i + 3]) continue;
    const px = x + i / 4 % before.width, py = y + Math.floor(i / 4 / before.width);
    if (px < selected.left || px > selected.right || py < selected.top || py > selected.bottom)
      throw Error('300 dpi 검사에서 수정 범위 밖의 변화가 발견되었습니다. 범위와 입력 길이를 확인하세요.');
    changed++;
    if (b[i + 3] > 32 && Math.min(b[i], b[i + 1], b[i + 2]) < 224 &&
        Math.min(px - selected.left, selected.right - px, py - selected.top, selected.bottom - py) <= margin)
      edgeInk = true;
  }
  return { changed, edgeInk };
}

const overlaps = (r: PrintTextRun, box: EditRegion) => r.x <= box.right && r.x + r.width >= box.left &&
  r.y <= box.bottom && r.y + r.height >= box.top;

export function renderedTextRisks(runs: readonly PrintTextRun[], size: ReturnType<OfficeLayout['pageSize']>,
  box: EditRegion, expected?: string) {
  // Validate before filtering: NaN geometry otherwise silently disappears from
  // overlap tests, making incomplete text appear safe.
  for (const r of runs) if (r.text.trim() && (![r.x, r.y, r.width, r.height, r.angle ?? 0].every(Number.isFinite) ||
      r.width <= 0 || r.height <= 0 || (r.cell && (![r.cell.x, r.cell.y, r.cell.width, r.cell.height].every(Number.isFinite) ||
      r.cell.width <= 0 || r.cell.height <= 0)))) throw Error('렌더된 글자의 경계를 확인할 수 없습니다.');
  const relevant = runs.filter(r => r.text.trim() && overlaps(r, box));
  const warnings = new Set<string>();
  for (const r of relevant) {
    if (r.unverifiedGeometry)
      warnings.add('변형 또는 복합 클리핑이 있는 글자입니다. 글자 잘림·가림과 실제 위치를 자동으로 확인할 수 없습니다.');
    if (r.angle) {
      warnings.add('회전된 글자의 잘림과 경계 침범은 자동으로 완전히 판별할 수 없습니다.');
      continue;
    }
    const c = r.cell;
    if (r.x < -0.25 || r.y < -0.25 || r.x + r.width > size.widthPt + 0.25 ||
        r.y + r.height > size.heightPt + 0.25 || (c && (r.x < c.x - 0.25 || r.y < c.y - 0.25 ||
        r.x + r.width > c.x + c.width + 0.25 || r.y + r.height > c.y + c.height + 0.25)))
      throw Error('렌더된 글자가 용지 또는 셀 경계를 침범합니다. 잘림 위험이 있어 적용할 수 없습니다.');
  }
  const compact = (s: string) => s.normalize('NFC').replace(/\s/g, '');
  if (expected && compact(expected) && relevant.length && !compact(relevant.map(r => r.text).join('')).includes(compact(expected)))
    throw Error('입력한 문구 전체를 렌더된 글자에서 확인하지 못했습니다. 누락·잘림 또는 표시 형식 변환 위험이 있어 적용할 수 없습니다.');
  if (relevant.some(r => /[\uFFFD\u25A1]/u.test(r.text)))
    warnings.add('대체 문자 또는 네모 글자가 있습니다. 글리프 누락 여부를 출력 화면에서 확인하세요.');
  for (const r of relevant) {
    if (r.angle) continue;
    if (runs.some(other => other !== r && other.text.trim() && !other.angle &&
        Math.min(r.x + r.width, other.x + other.width) - Math.max(r.x, other.x) > .5 &&
        Math.min(r.y + r.height, other.y + other.height) - Math.max(r.y, other.y) > .5))
      warnings.add('글자 경계가 다른 글자와 겹칩니다. 가림·겹침 위험을 출력 화면에서 확인하세요.');
  }
  if (!relevant.length)
    warnings.add('선택 범위의 글자 정보를 얻지 못했습니다. 이미지·윤곽선 글자의 누락과 잘림은 자동 판별할 수 없습니다.');
  return [...warnings];
}

export function renderedTextChanges(before: readonly PrintTextRun[], after: readonly PrintTextRun[], box: EditRegion) {
  const outside = (runs: readonly PrintTextRun[]) => runs.filter(r => r.text.trim() && !overlaps(r, box));
  const remaining = [...outside(after)];
  for (const r of outside(before)) {
    const at = remaining.findIndex(a => a.text === r.text &&
      (['x', 'y', 'width', 'height', 'angle'] as const).every(k =>
        Math.abs((a[k] ?? 0) - (r[k] ?? 0)) <= .01));
    if (at < 0) throw Error('수정 범위 밖 글자의 누락 또는 위치 이동이 발견되어 적용하지 않았습니다.');
    remaining.splice(at, 1);
  }
  if (remaining.length) throw Error('수정 범위 밖 글자의 누락 또는 위치 이동이 발견되어 적용하지 않았습니다.');
  const selected = before.filter(r => r.text.trim() && overlaps(r, box));
  return selected.some(r => !after.some(a => a.text === r.text && Math.abs(r.x - a.x) <= .25 && Math.abs(r.y - a.y) <= .25) &&
    after.some(a => a.text === r.text && overlaps(a, box)))
    ? ['선택 범위 안에서 기존 글자의 위치 이동이 감지되었습니다. 줄바꿈과 인접 글자 가림 여부를 확인하세요.'] : [];
}

export async function checkLocalDetail(before: OfficeLayout, after: OfficeLayout, index: number,
  displayScale: number, box: EditRegion, signal: AbortSignal, expected?: string) {
  const size = before.pageSize(index), plan = localPlan(size, displayScale, box);
  const canvas = document.createElement('canvas');
  const textBox = { left: box.left / displayScale, top: box.top / displayScale,
    right: (box.right + 1) / displayScale, bottom: (box.bottom + 1) / displayScale };
  let originalSize: { width: number; height: number } | undefined;
  let oldRuns: readonly PrintTextRun[] = [], newRuns: readonly PrintTextRun[] = [];
  let probes: ReturnType<typeof textInkProbes> = [];
  const render = async (layout: OfficeLayout) => {
    signal.throwIfAborted();
    // Release the old backing store before a renderer allocates its next one.
    canvas.width = canvas.height = 0;
    // width/dpr is the render contract. Ceil keeps actual resolution >=300dpi.
    await layout.render(canvas, index, plan.width, 1);
    signal.throwIfAborted();
    if (canvas.width < plan.width || canvas.width > plan.width + 1 || canvas.height < plan.height - 1 ||
        canvas.height > plan.height + 1 || layout.hasMissingParts?.())
      throw Error('300 dpi 출력 크기나 누락 요소를 확인할 수 없어 적용할 수 없습니다.');
    if (originalSize && (canvas.width !== originalSize.width || canvas.height !== originalSize.height))
      throw Error('300 dpi 원본과 편집본의 출력 크기가 다릅니다.');
    originalSize ??= { width: canvas.width, height: canvas.height };
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) throw Error('300 dpi 정밀 비교 화면을 열 수 없습니다.');
    return ctx;
  };
  try {
    let changed = 0, edgeInk = false;
    const tiles: { x: number; y: number; w: number; h: number }[] = [];
    for (let y = plan.clip.top; y <= plan.clip.bottom; y += LOCAL_TILE) {
      for (let x = plan.clip.left; x <= plan.clip.right; x += LOCAL_TILE) {
        tiles.push({ x, y, w: Math.min(LOCAL_TILE, plan.clip.right - x + 1),
          h: Math.min(LOCAL_TILE, plan.clip.bottom - y + 1) });
      }
    }
    // Only original tiles in the current batch survive a render. Large
    // selections repeat the renders rather than exceed the fixed 80 MB cap.
    let cursor = 0;
    while (cursor < tiles.length) {
      const originals: { tile: typeof tiles[number]; image: ImageData }[] = [];
      try {
        const a = await render(before);
        oldRuns = structuredClone(await before.textRuns?.(index) ?? []);
        let retained = 0;
        while (cursor < tiles.length) {
          const tile = tiles[cursor];
          if (retained + tile.w * tile.h > plan.retainedPixels) break;
          signal.throwIfAborted();
          originals.push({ tile, image: a.getImageData(tile.x, tile.y, tile.w, tile.h) });
          retained += tile.w * tile.h;
          cursor++;
        }
        const b = await render(after);
        newRuns = structuredClone(await after.textRuns?.(index) ?? []);
        // Keep the same probes across batches so runs crossing tile or batch
        // boundaries are assessed as a whole, rather than as blank fragments.
        if (!probes.length) probes = textInkProbes(newRuns, plan.width / size.widthPt, plan.clip);
        for (const { tile: { x, y, w, h }, image } of originals) {
          signal.throwIfAborted();
          const current = b.getImageData(x, y, w, h);
          const result = compareLocalTile(image, current, x, y, plan.selected);
          inspectTextInkTile(probes, current, x, y);
          changed += result.changed;
          edgeInk ||= result.edgeInk;
          await new Promise(resolve => setTimeout(resolve, 0));
        }
      } finally {
        originals.length = 0;
      }
    }
    if (!changed) throw Error('300 dpi 검사에서 선택한 위치의 변화를 확인하지 못했습니다. 누락된 글자와 원본 주소를 확인하세요.');
    const warnings = renderedTextRisks(newRuns, size, textBox, expected);
    warnings.push(...renderedTextChanges(oldRuns, newRuns, textBox));
    warnings.push(...textInkWarnings(probes));
    if (edgeInk) warnings.unshift('바뀐 글자 또는 도형이 선택 경계 1pt 안에 닿습니다. 글자 잘림과 인접 칸 침범 여부를 확인하세요.');
    signal.throwIfAborted();
    return { dpi: LOCAL_DPI, changed, warnings };
  } finally {
    canvas.width = canvas.height = 0;
  }
}
