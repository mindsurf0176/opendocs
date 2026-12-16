import type { EditRegion } from './layoutComparison';
import type { PrintTextRun } from './officeLayout';

interface InkProbe extends EditRegion { min: number; max: number; pixels: number }

// Render callbacks and PDF text layers can contain text even when its paint is
// clipped or covered. Uniform pixels inside a run/glyph are evidence of risk,
// never proof of successful glyph rendering (backgrounds can have detail too).
export function textInkProbes(runs: readonly PrintTextRun[], scale: number, clip: EditRegion): InkProbe[] {
  const probes: InkProbe[] = [];
  for (const run of runs) {
    if (!run.text.trim() || run.angle || run.unverifiedGeometry) continue;
    const clusters = run.docx?.clusterBoxes;
    const boxes = clusters?.length ? clusters.filter(c => run.text.slice(c.start, c.end).trim()).map(c => ({
      x: c.x, y: run.y, width: c.width, height: run.height,
    })) : [run];
    for (const r of boxes) {
      const box = { left: Math.floor(r.x * scale), top: Math.floor(r.y * scale),
        right: Math.ceil((r.x + r.width) * scale) - 1, bottom: Math.ceil((r.y + r.height) * scale) - 1 };
      if (![box.left, box.top, box.right, box.bottom].every(Number.isFinite) ||
          box.right < box.left || box.bottom < box.top || box.left < clip.left || box.top < clip.top ||
          box.right > clip.right || box.bottom > clip.bottom) continue;
      probes.push({ ...box, min: Infinity, max: -Infinity, pixels: 0 });
    }
  }
  return probes;
}

export function inspectTextInkTile(probes: InkProbe[], image: ImageData, x: number, y: number) {
  for (const p of probes) {
    const left = Math.max(x, p.left), right = Math.min(x + image.width - 1, p.right);
    const top = Math.max(y, p.top), bottom = Math.min(y + image.height - 1, p.bottom);
    for (let py = top; py <= bottom; py++) for (let px = left; px <= right; px++) {
      const i = ((py - y) * image.width + px - x) * 4;
      const alpha = image.data[i + 3] / 255;
      const luminance = (image.data[i] * .2126 + image.data[i + 1] * .7152 + image.data[i + 2] * .0722) * alpha + 255 * (1 - alpha);
      p.min = Math.min(p.min, luminance);
      p.max = Math.max(p.max, luminance);
      p.pixels++;
    }
  }
}

export function textInkWarnings(probes: InkProbe[]) {
  return probes.some(p => p.pixels > 0 && p.max - p.min < 4)
    ? ['글자 또는 글리프 영역에서 뚜렷한 획을 확인하지 못했습니다. 누락·잘림·가림 또는 배경과 같은 글자색일 수 있으니 출력 화면을 확인하세요.'] : [];
}
