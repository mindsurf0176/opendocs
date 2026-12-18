import { t } from '../i18n';

export type OcrEnhanceMode = 'auto' | 'shadow' | 'blur' | 'low-res' | 'vertical' | 'original';

export interface ScanDiagnostics {
  shadowVariance: number;
  blurVariance: number;
  lowRes: boolean;
  effectivePx: number;
  suspectedVertical: boolean;
}

export interface AdaptiveMask {
  mask: Uint8Array;
  width: number;
  height: number;
  inkCount: number;
}

export interface PreprocessedScan {
  pngBase64: string;
  width: number;
  height: number;
  applied: string[];
  diagnostics: ScanDiagnostics;
}

export interface VerticalColumnCrop {
  /** Normalized 0..1 box in the original source page */
  x: number;
  y: number;
  w: number;
  h: number;
  /** Horizontal strip PNG base64 ready for horizontal Tesseract recognition */
  stripBase64: string;
}

function luminanceAt(data: Uint8ClampedArray, idx: number): number {
  return data[idx + 3] < 64 ? 255 : (data[idx] * 77 + data[idx + 1] * 150 + data[idx + 2] * 29) >> 8;
}

export function buildLuminance(imageData: Pick<ImageData, 'data' | 'width' | 'height'>): Uint8Array {
  const { data, width, height } = imageData;
  const lum = new Uint8Array(width * height);
  for (let i = 0, p = 0; i < lum.length; i++, p += 4) {
    lum[i] = luminanceAt(data, p);
  }
  return lum;
}

export function analyzeScanImage(imageData: Pick<ImageData, 'data' | 'width' | 'height'>): ScanDiagnostics {
  const { width, height } = imageData;
  const lum = buildLuminance(imageData);
  const grid = 4;
  const tileW = Math.max(1, Math.floor(width / grid));
  const tileH = Math.max(1, Math.floor(height / grid));
  const tileMeans: number[] = [];

  for (let ty = 0; ty < grid; ty++) {
    for (let tx = 0; tx < grid; tx++) {
      let sum = 0;
      let count = 0;
      const y0 = ty * tileH;
      const y1 = Math.min(height, y0 + tileH);
      const x0 = tx * tileW;
      const x1 = Math.min(width, x0 + tileW);
      for (let y = y0; y < y1; y += 2) {
        const row = y * width;
        for (let x = x0; x < x1; x += 2) {
          sum += lum[row + x];
          count++;
        }
      }
      if (count > 0) tileMeans.push(sum / count);
    }
  }
  const maxMean = tileMeans.length ? Math.max(...tileMeans) : 255;
  const minMean = tileMeans.length ? Math.min(...tileMeans) : 255;
  const shadowVariance = maxMean - minMean;

  // Laplacian variance on a bounded step sample
  const step = Math.max(1, Math.floor(Math.max(width, height) / 400));
  let lapSum = 0;
  let lapSq = 0;
  let lapCount = 0;
  for (let y = step; y + step < height; y += step) {
    const row = y * width;
    for (let x = step; x + step < width; x += step) {
      const lap = lum[row - step * width + x] + lum[row + step * width + x]
        + lum[row + x - step] + lum[row + x + step] - 4 * lum[row + x];
      lapSum += lap;
      lapSq += lap * lap;
      lapCount++;
    }
  }
  const meanLap = lapCount ? lapSum / lapCount : 0;
  const blurVariance = lapCount ? Math.max(0, lapSq / lapCount - meanLap * meanLap) : 999;

  // Heuristic check for vertical text orientation via column vs row projection gradient
  const colInk = new Uint32Array(width);
  const rowInk = new Uint32Array(height);
  for (let y = 0; y < height; y += 2) {
    const row = y * width;
    for (let x = 0; x < width; x += 2) {
      if (lum[row + x] < 160) {
        colInk[x]++;
        rowInk[y]++;
      }
    }
  }
  const varianceOf = (arr: Uint32Array) => {
    let s = 0, sq = 0;
    for (let i = 0; i < arr.length; i++) { s += arr[i]; sq += arr[i] * arr[i]; }
    const m = s / Math.max(1, arr.length);
    return sq / Math.max(1, arr.length) - m * m;
  };
  const suspectedVertical = varianceOf(colInk) > varianceOf(rowInk) * 1.65;

  const effectivePx = Math.max(width, height);
  return {
    shadowVariance,
    blurVariance,
    lowRes: effectivePx < 1650,
    effectivePx,
    suspectedVertical,
  };
}

function buildIntegralImage(lum: Uint8Array, width: number, height: number): Float64Array {
  const stride = width + 1;
  const integral = new Float64Array((height + 1) * stride);
  for (let y = 1; y <= height; y++) {
    let rowSum = 0;
    const lumRow = (y - 1) * width;
    const curRow = y * stride;
    const prevRow = (y - 1) * stride;
    for (let x = 1; x <= width; x++) {
      rowSum += lum[lumRow + x - 1];
      integral[curRow + x] = integral[prevRow + x] + rowSum;
    }
  }
  return integral;
}

function boxSum(integral: Float64Array, stride: number, x0: number, y0: number, x1: number, y1: number): number {
  return integral[y1 * stride + x1] - integral[y0 * stride + x1] - integral[y1 * stride + x0] + integral[y0 * stride + x0];
}

/**
 * Bradley-Roth integral adaptive thresholding. Handles uneven illumination,
 * camera shadows, and tinted paper cleanly without fixed RGB cutoffs.
 */
export function adaptiveInkMask(imageData: Pick<ImageData, 'data' | 'width' | 'height'>): AdaptiveMask {
  const { width, height } = imageData;
  const lum = buildLuminance(imageData);
  const stride = width + 1;
  const integral = buildIntegralImage(lum, width, height);
  const radius = Math.max(6, Math.round(Math.min(width, height) * 0.025));
  const mask = new Uint8Array(width * height);
  let inkCount = 0;

  for (let y = 0; y < height; y++) {
    const y0 = Math.max(0, y - radius);
    const y1 = Math.min(height, y + radius + 1);
    const row = y * width;
    for (let x = 0; x < width; x++) {
      const x0 = Math.max(0, x - radius);
      const x1 = Math.min(width, x + radius + 1);
      const area = (x1 - x0) * (y1 - y0);
      const mean = boxSum(integral, stride, x0, y0, x1, y1) / Math.max(1, area);
      const val = lum[row + x];
      if (val < mean * 0.87 && mean - val >= 14) {
        mask[row + x] = 1;
        inkCount++;
      }
    }
  }
  return { mask, width, height, inkCount };
}

function flattenIlluminationAndEnhance(
  imageData: ImageData,
  options: { flattenShadow: boolean; sharpen: boolean },
): ImageData {
  const { width, height, data } = imageData;
  const lum = buildLuminance(imageData);
  const floatLum = new Float32Array(width * height);

  if (options.flattenShadow) {
    // Estimate smooth background illumination using local percentile/bright-weighted box window
    const stride = width + 1;
    const integral = buildIntegralImage(lum, width, height);
    const radius = Math.max(16, Math.round(Math.min(width, height) * 0.045));
    for (let y = 0; y < height; y++) {
      const y0 = Math.max(0, y - radius);
      const y1 = Math.min(height, y + radius + 1);
      const row = y * width;
      for (let x = 0; x < width; x++) {
        const x0 = Math.max(0, x - radius);
        const x1 = Math.min(width, x + radius + 1);
        const bg = boxSum(integral, stride, x0, y0, x1, y1) / Math.max(1, (x1 - x0) * (y1 - y0));
        // Push paper tone close to 248 while amplifying darker ink relative to local background
        const normalized = (lum[row + x] * 246) / Math.max(32, bg + 6);
        floatLum[row + x] = Math.max(0, Math.min(255, normalized));
      }
    }
  } else {
    for (let i = 0; i < lum.length; i++) floatLum[i] = lum[i];
  }

  // Optional 3x3 unsharp mask for blurry scans (write back in-place so native ImageData stays intact)
  const dst = imageData.data;
  for (let y = 0; y < height; y++) {
    const ym = Math.max(0, y - 1) * width;
    const y0 = y * width;
    const yp = Math.min(height - 1, y + 1) * width;
    for (let x = 0; x < width; x++) {
      const xm = Math.max(0, x - 1);
      const xp = Math.min(width - 1, x + 1);
      let val = floatLum[y0 + x];
      if (options.sharpen) {
        const blur = (
          floatLum[ym + xm] + floatLum[ym + x] + floatLum[ym + xp]
          + floatLum[y0 + xm] + val + floatLum[y0 + xp]
          + floatLum[yp + xm] + floatLum[yp + x] + floatLum[yp + xp]
        ) / 9;
        val = val + 1.15 * (val - blur);
      }
      // Gentle S-curve contrast stretch keeping anti-aliased strokes for LSTM
      const clamped = Math.max(0, Math.min(255, Math.round(val < 180 ? val * 0.9 : Math.min(255, val * 1.05))));
      const p = (y0 + x) * 4;
      dst[p] = dst[p + 1] = dst[p + 2] = clamped;
      dst[p + 3] = data[p + 3] > 0 ? 255 : 0;
    }
  }
  return imageData;
}

function encodeCanvasPngBase64(canvas: HTMLCanvasElement): string {
  const url = canvas.toDataURL('image/png');
  return url.split(',')[1] ?? '';
}

export function preprocessScanCanvas(
  sourceCanvas: HTMLCanvasElement,
  mode: OcrEnhanceMode = 'auto',
): PreprocessedScan {
  const sw = sourceCanvas.width;
  const sh = sourceCanvas.height;
  const srcCtx = sourceCanvas.getContext('2d');
  if (!srcCtx || sw < 1 || sh < 1) {
    return {
      pngBase64: encodeCanvasPngBase64(sourceCanvas),
      width: sw,
      height: sh,
      applied: [],
      diagnostics: { shadowVariance: 0, blurVariance: 999, lowRes: false, effectivePx: Math.max(sw, sh), suspectedVertical: false },
    };
  }

  const probeData = srcCtx.getImageData(0, 0, sw, sh);
  const diagnostics = analyzeScanImage(probeData);
  if (mode === 'original') {
    return {
      pngBase64: encodeCanvasPngBase64(sourceCanvas),
      width: sw,
      height: sh,
      applied: [],
      diagnostics,
    };
  }

  const needUpscale = mode === 'low-res' || (mode === 'auto' && diagnostics.lowRes);
  const needShadow = mode === 'shadow' || (mode === 'auto' && diagnostics.shadowVariance > 34);
  const needSharpen = mode === 'blur' || mode === 'low-res' || (mode === 'auto' && diagnostics.blurVariance < 180);

  const scale = needUpscale
    ? Math.min(2, 3200 / Math.max(sw, sh), Math.sqrt(6_500_000 / Math.max(1, sw * sh)))
    : 1;
  const tw = Math.max(1, Math.round(sw * Math.max(1, scale)));
  const th = Math.max(1, Math.round(sh * Math.max(1, scale)));

  const work = document.createElement('canvas');
  work.width = tw;
  work.height = th;
  try {
    const wCtx = work.getContext('2d');
    if (!wCtx) throw Error('Canvas unavailable');
    wCtx.imageSmoothingEnabled = true;
    wCtx.imageSmoothingQuality = 'high';
    wCtx.drawImage(sourceCanvas, 0, 0, tw, th);

    const applied: string[] = [];
    if (scale > 1.05) applied.push(t(`${scale.toFixed(1)}배 선명 확대`, `${scale.toFixed(1)}x upscale`));
    if (needShadow || needSharpen) {
      const img = wCtx.getImageData(0, 0, tw, th);
      const enhanced = flattenIlluminationAndEnhance(img, { flattenShadow: needShadow, sharpen: needSharpen });
      wCtx.putImageData(enhanced, 0, 0);
      if (needShadow) applied.push(t('그림자 평탄화', 'Shadow flattening'));
      if (needSharpen) applied.push(t('윤곽 선명화', 'Sharpening'));
    }

    return {
      pngBase64: encodeCanvasPngBase64(work),
      width: tw,
      height: th,
      applied,
      diagnostics,
    };
  } finally {
    work.width = work.height = 0;
  }
}

/**
 * Offline vertical writing column & glyph splitter:
 * Finds vertical columns right-to-left, segments stacked upright characters inside each column,
 * and arranges them into a clean horizontal strip so bundled horizontal `kor+eng` LSTM can read them.
 */
export function extractVerticalColumnsForOcr(sourceCanvas: HTMLCanvasElement): VerticalColumnCrop[] {
  const ctx = sourceCanvas.getContext('2d');
  const w = sourceCanvas.width;
  const h = sourceCanvas.height;
  if (!ctx || w < 8 || h < 8) return [];
  const img = ctx.getImageData(0, 0, w, h);
  const { mask } = adaptiveInkMask(img);

  // Column projection (X axis)
  const colCounts = new Uint32Array(w);
  for (let y = 0; y < h; y++) {
    const row = y * w;
    for (let x = 0; x < w; x++) colCounts[x] += mask[row + x];
  }
  const minColInk = Math.max(2, Math.round(h * 0.008));
  const rawCols: Array<{ x0: number; x1: number }> = [];
  let inCol = false;
  let startX = 0;
  for (let x = 0; x < w; x++) {
    if (colCounts[x] >= minColInk) {
      if (!inCol) { inCol = true; startX = x; }
    } else if (inCol) {
      if (x - startX >= 6) rawCols.push({ x0: startX, x1: x });
      inCol = false;
    }
  }
  if (inCol && w - startX >= 6) rawCols.push({ x0: startX, x1: w });

  // Merge narrow adjacent column gaps (e.g., split stroke components in one syllable)
  const cols: Array<{ x0: number; x1: number }> = [];
  for (const c of rawCols) {
    const prev = cols[cols.length - 1];
    if (prev && c.x0 - prev.x1 <= Math.max(4, Math.min(20, (prev.x1 - prev.x0) * 0.35))) {
      prev.x1 = c.x1;
    } else {
      cols.push({ ...c });
    }
  }

  // Korean/CJK vertical writing reads Right -> Left
  cols.reverse();

  const result: VerticalColumnCrop[] = [];
  const stripCanvas = document.createElement('canvas');
  try {
    for (const col of cols.slice(0, 40)) {
      const colW = col.x1 - col.x0;
      const rowCounts = new Uint32Array(h);
      let minY = h;
      let maxY = 0;
      for (let y = 0; y < h; y++) {
        let sum = 0;
        const row = y * w;
        for (let x = col.x0; x < col.x1; x++) sum += mask[row + x];
        rowCounts[y] = sum;
        if (sum > 0) {
          if (y < minY) minY = y;
          if (y > maxY) maxY = y;
        }
      }
      if (maxY <= minY) continue;

      // Segment individual vertical glyph cells along Y
      const glyphs: Array<{ y0: number; y1: number }> = [];
      let inGlyph = false;
      let gy0 = 0;
      for (let y = minY; y <= maxY + 1; y++) {
        const has = y <= maxY && rowCounts[y] > 0;
        if (has && !inGlyph) { inGlyph = true; gy0 = y; }
        else if (!has && inGlyph) {
          inGlyph = false;
          const prev = glyphs[glyphs.length - 1];
          // Merge separated top/bottom jamo strokes within square syllable cell height
          if (prev && (y - prev.y0) <= colW * 1.15 && (gy0 - prev.y1) <= Math.max(4, colW * 0.25)) {
            prev.y1 = y;
          } else {
            glyphs.push({ y0: gy0, y1: y });
          }
        }
      }
      const validGlyphs = glyphs.filter(g => g.y1 - g.y0 >= 4);
      if (!validGlyphs.length) continue;

      const cellPad = 6;
      const targetH = Math.max(36, ...validGlyphs.map(g => g.y1 - g.y0)) + cellPad * 2;
      const gap = Math.max(4, Math.round(colW * 0.12));
      const stripW = validGlyphs.length * (colW + gap) + cellPad * 2;
      if (stripW > 4096) continue;

      stripCanvas.width = stripW;
      stripCanvas.height = targetH;
      const sCtx = stripCanvas.getContext('2d');
      if (!sCtx) continue;
      sCtx.fillStyle = '#ffffff';
      sCtx.fillRect(0, 0, stripW, targetH);

      let cursorX = cellPad;
      for (const g of validGlyphs) {
        const gh = g.y1 - g.y0;
        const dy = Math.round((targetH - gh) / 2);
        sCtx.drawImage(sourceCanvas, col.x0, g.y0, colW, gh, cursorX, dy, colW, gh);
        cursorX += colW + gap;
      }

      result.push({
        x: col.x0 / w,
        y: minY / h,
        w: colW / w,
        h: Math.max(1, maxY - minY + 1) / h,
        stripBase64: encodeCanvasPngBase64(stripCanvas),
      });
    }
  } finally {
    stripCanvas.width = stripCanvas.height = 0;
  }

  return result;
}
