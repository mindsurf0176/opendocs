import type { TextContent, TextItem } from 'pdfjs-dist/types/src/display/api';

export function compactText(text: string) {
  return text.normalize('NFKC').replace(/\s+/gu, '');
}

function overlaps(a: TextItem, b: TextItem) {
  // Short cells may be closer together than a fraction of the font height.
  // Use both widths so distinct neighbouring digits remain searchable.
  const distance = Math.hypot(a.transform[4]-b.transform[4], a.transform[5]-b.transform[5]);
  const tolerance = Math.min(6, Math.min(a.height,b.height)*0.38);
  return distance <= Math.min(tolerance, Math.min(a.width,b.width)*0.4) &&
    Math.abs(a.width-b.width) <= Math.max(tolerance, Math.min(a.width,b.width)*0.08);
}

// PDF.js can return the original and a slightly offset OCR copy. Compare
// baselines in PDF coordinates so this also works after zoom and rotation.
export function uniquePdfText(items: TextContent['items']): TextItem[] {
  const result: TextItem[] = [];
  let longest = 0;
  const seen = new Map<string, TextItem[]>();
  for (const item of items) {
    if (!('str' in item)) continue;
    const text = compactText(item.str);
    const [a,b,,,x,y] = item.transform;
    if (text && item.width > 0 && item.height > 0 &&
        Math.abs(x) < Number.MAX_SAFE_INTEGER && Math.abs(y) < Number.MAX_SAFE_INTEGER) {
      // Bound candidate searches on tables with thousands of identical cells.
      const tolerance = Math.min(6, item.height * 0.38, item.width * 0.4);
      const prefix = text + ':' + Math.round(Math.atan2(b,a) * 10) + ':';
      const key = prefix + Math.floor(x/16) + ':' + Math.floor(y/16);
      let duplicate = false;
      for (let col=Math.floor((x-tolerance)/16); !duplicate && col<=Math.floor((x+tolerance)/16); col++) {
        for (let row=Math.floor((y-tolerance)/16); row<=Math.floor((y+tolerance)/16); row++) {
          const bucket = seen.get(prefix + col + ':' + row);
          if (bucket?.some(other => overlaps(item,other))) {
            duplicate = true;
            break;
          }
        }
      }
      if (duplicate) continue;
      longest = Math.max(longest, text.length);
      const prior = seen.get(key) ?? [];
      // Keep ambiguous dense text in the output but bound comparisons per cell.
      if (prior.length < 64) {
        prior.push(item);
        seen.set(key, prior);
      }
    }
    result.push(item);
  }
  // Some OCR engines emit a whole line over several adjacent native runs.
  // Match the combined extent and baseline across any rotation angle.
  if (longest < 2) return result;
  const redundant = new Set<TextItem>();
  const runs = result.filter(item => item.str.trim() && item.width > 0 && item.height > 0);
  for (let i = 0; i + 1 < runs.length; i++) {
    const first = runs[i];
    const [a, b, , , x, y] = first.transform;
    if (!Math.hypot(a, b)) continue;
    const angle = Math.atan2(b, a);
    const angleKey = Math.round(angle * 10);
    const ux = Math.cos(angle), uy = Math.sin(angle);
    const nx = -uy, ny = ux;
    const originAlong = x * ux + y * uy;
    const originPerp = x * nx + y * ny;
    let text = compactText(first.str);
    if (text.length >= longest) continue;
    let rightAlong = originAlong + first.width;
    for (let j = i + 1; j < Math.min(i + 32, runs.length); j++) {
      const next = runs[j];
      const [c, d, , , nextX, nextY] = next.transform;
      if (!Math.hypot(c, d)) break;
      const nextAngleKey = Math.round(Math.atan2(d, c) * 10);
      const nextAlong = nextX * ux + nextY * uy;
      const nextPerp = nextX * nx + nextY * ny;
      if (nextAngleKey !== angleKey ||
          Math.abs(nextPerp - originPerp) > first.height * 0.25 ||
          nextAlong < rightAlong - first.height * 0.15 ||
          nextAlong > rightAlong + first.height * 1.1 ||
          Math.abs(next.height - first.height) > first.height * 0.35) break;
      rightAlong = nextAlong + next.width;
      text += compactText(next.str);
      if (text.length > Math.min(longest, 512)) break;
      const combined = { ...first, width: rightAlong - originAlong };
      for (let col = Math.floor((x - 6) / 16); col <= Math.floor((x + 6) / 16) && Number.isSafeInteger(col); col++) {
        for (let row = Math.floor((y - 6) / 16); row <= Math.floor((y + 6) / 16) && Number.isSafeInteger(row); row++) {
          const bucket = seen.get(text + ':' + angleKey + ':' + col + ':' + row);
          for (const copy of bucket ?? []) {
            if (overlaps(combined, copy)) redundant.add(copy);
          }
        }
      }
    }
  }
  return redundant.size ? result.filter(item => !redundant.has(item)) : result;
}
