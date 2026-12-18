import { t } from '../i18n';
import type { PageResult } from './proofLayout';
import type { LayoutPageElement, PrintTextRun } from './officeLayout';
import { comparableFont } from './documentFonts';

export interface LayoutDiffRect { x: number; y: number; width: number; height: number }
export type LayoutDiffKind = 'glyph-shift' | 'line-break' | 'table-boundary' | 'image-shift' | 'font-change';
export interface LayoutDiffDetail {
  kind: LayoutDiffKind;
  severity: 'info' | 'warn';
  label: string;
  dxPt?: number;
  dyPt?: number;
  dwPt?: number;
  dhPt?: number;
  rect?: LayoutDiffRect;
}

type Row = Pick<PrintTextRun, 'y' | 'height' | 'angle'>;

// Ignore small baseline jitter and rotated labels. Distinct vertical bands
// are a proxy for lines, not an assertion about paragraph structure.
function lineCount(rows: Row[]) {
  const sorted = rows.filter(r => !r.angle && Number.isFinite(r.y) && r.height > 0).sort((a,b) => a.y - b.y);
  let anchor: Row | undefined;
  let count = 0;
  for (const row of sorted) {
    if (!anchor || row.y - anchor.y > Math.max(1, Math.min(anchor.height, row.height) * .45)) {
      anchor = row;
      count++;
    }
  }
  return count;
}

function lineWarning(a: number, b: number) {
  return a && b && a !== b ? t('줄바꿈 확인 · 추정 줄 수 ', 'Check wrapping · estimated lines ') + a + ' → ' + b : '';
}

function fontWarning(a: string, b: string) {
  const families = (s: string) => new Set(s.split('\n').map(f => f.replace(/\s+[\d.]*$/, '').trim()).filter(Boolean));
  const old = families(a), next = families(b);
  const removed = [...old].find(f => !next.has(f));
  const added = [...next].find(f => !old.has(f));
  return removed && added ? t('글꼴 변경·대체 확인 · ', 'Check font change or substitution · ') +
    removed.slice(0, 80) + ' → ' + added.slice(0, 80) : '';
}

export function runWarnings(a: readonly PrintTextRun[], b: readonly PrintTextRun[]) {
  const collect = (runs: readonly PrintTextRun[]) => {
    const rows = runs.filter(r => r.text.trim() && !r.unverifiedGeometry);
    const fonts = new Set(rows.map(r => comparableFont(r.fontFamily ?? '')));
    const starts: number[] = [];
    let text = '';
    let previous: PrintTextRun | undefined;
    for (const row of rows) {
      if (row.angle) continue;
      if (previous && row.y - previous.y > Math.max(1, Math.min(previous.height, row.height) * .45))
        starts.push(text.length);
      text += row.text.replace(/\s/g, '');
      previous = row;
    }
    return { text, starts, lines: lineCount(rows), fonts: [...fonts].join('\n') };
  };
  const old = collect(a), next = collect(b);
  let wrap = lineWarning(old.lines, next.lines);
  if (!wrap && old.text === next.text && old.starts.length === next.starts.length) {
    const boundary = old.starts.findIndex((start, i) => start !== next.starts[i]);
    if (boundary >= 0) wrap = t('줄바꿈 위치 변화 · ', 'Line break changed · ') +
      old.text.slice(old.starts[boundary], old.starts[boundary] + 16) + ' → ' +
      next.text.slice(next.starts[boundary], next.starts[boundary] + 16);
  }
  return [wrap, fontWarning(old.fonts, next.fonts)].filter(Boolean);
}

// Decode the compact position records emitted by proofLayout.position.
// Cluster box metadata follows the angle after a space.
function lines(value = '') {
  return lineCount(value.trim().split('\n').map(record => {
    const [,y,,height,angle] = record.split(' ', 1)[0].split(',').map(Number);
    return { y, height, angle };
  }));
}

export function layoutWarnings(pages: PageResult[]) {
  const warnings: { label: string; target: PageResult['target'] }[] = [];
  const texts = new Map<number, { before: string; after: string }>();
  for (const { page, changes, target } of pages) {
    for (const { location, before, after } of changes) {
      let label = '';
      if (/^(글자 위치 ·|Text · x,y,)/.test(location)) label = lineWarning(lines(before), lines(after));
      if (/^(표시 글꼴|Rendered font)$/.test(location)) label = fontWarning(before ?? '', after ?? '');
      if (/^(쪽 내 글자|Page text)$/.test(location) && before && after)
        texts.set(page, { before: before.replace(/\s/g,''), after: after.replace(/\s/g,'') });
      if (label) warnings.push({ label, target });
    }
  }
  // Require an excerpt to disappear from one page and appear on its
  // neighbour. Repeated headers and footers alone are not evidence.
  for (const { page, target } of pages) {
    const here = texts.get(page);
    if (!here) continue;
    for (const offset of [-1, 1]) {
      const other = texts.get(page - offset);
      if (!other) continue;
      // Skip an unchanged footer/header when the displaced text is just inside it.
      const limit = Math.min(other.before.length, other.after.length);
      let left = 0, right = 0;
      const trimStart = () => {
        while (left + right < limit && other.before[left] === other.after[left]) left++;
      };
      const trimEnd = () => {
        while (left + right < limit && other.before.at(-1 - right) === other.after.at(-1 - right)) right++;
      };
      if (offset > 0) { trimStart(); trimEnd(); }
      else { trimEnd(); trimStart(); }
      const removed = other.before.slice(left, other.before.length - right);
      const excerpt = offset > 0 ? removed.slice(-12) : removed.slice(0, 12);
      if (excerpt.length < 8 || other.after.includes(excerpt) || here.before.includes(excerpt) || !here.after.includes(excerpt)) continue;
      warnings.push({ target, label: t('쪽 밀림 확인 · ', 'Check page shift · ') +
        (page - offset) + ' → ' + page + ' · ' + excerpt });
    }
  }
  return warnings;
}

const roundPt = (n: number) => Math.round(n * 10) / 10;

function runKey(run: PrintTextRun): string | undefined {
  if (run.docx?.paragraphId != null && run.docx.sourceRunIndex != null) {
    return `docx:${run.docx.paragraphId}#${run.docx.sourceRunIndex}`;
  }
  if (run.shapeId) return `shape:${run.shapeId}:${run.text.slice(0, 24)}`;
  if (run.sheetCell) return `cell:${run.sheetCell.sheet}:${run.sheetCell.row}:${run.sheetCell.col}`;
  return undefined;
}

function splitRunColumns(runs: readonly PrintTextRun[]): PrintTextRun[][] {
  const valid = runs.filter(r => r.text.trim() && !r.unverifiedGeometry && !r.angle && Number.isFinite(r.y) && r.height > 0);
  if (!valid.length) return [];
  const groups = new Map<string, PrintTextRun[]>();
  const hasCell = valid.some(r => Boolean(r.cell || r.sheetCell));
  if (hasCell) {
    for (const r of valid) {
      const key = r.sheetCell
        ? `sc:${r.sheetCell.sheet}:${r.sheetCell.row}:${r.sheetCell.col}`
        : r.cell
          ? `c:${Math.round(r.cell.x / 4)}:${Math.round(r.cell.y / 4)}:${Math.round(r.cell.width / 4)}`
          : `col:${Math.floor(r.x / 180)}`;
      const bucket = groups.get(key);
      if (bucket) bucket.push(r);
      else groups.set(key, [r]);
    }
  } else {
    // Detect horizontal columns when non-overlapping X bands coexist on the same Y lines.
    const byY = [...valid].sort((a, b) => a.y - b.y || a.x - b.x);
    let multiColumn = false;
    for (let i = 1; i < byY.length; i++) {
      const prev = byY[i - 1], cur = byY[i];
      if (Math.abs(cur.y - prev.y) <= Math.min(prev.height, cur.height) * 0.45 && cur.x - (prev.x + prev.width) > 36) {
        multiColumn = true;
        break;
      }
    }
    for (const r of valid) {
      const key = multiColumn ? `col:${Math.floor(r.x / 180)}` : 'body';
      const bucket = groups.get(key);
      if (bucket) bucket.push(r);
      else groups.set(key, [r]);
    }
  }
  return [...groups.values()];
}

function collectBlockLines(runs: readonly PrintTextRun[]) {
  const sorted = [...runs].sort((a, b) => a.y - b.y || a.x - b.x);
  const lines: Array<{ text: string; rect: LayoutDiffRect }> = [];
  let anchor: PrintTextRun | undefined;
  let currentText = '';
  let rect: LayoutDiffRect | undefined;
  for (const r of sorted) {
    const newLine = !anchor || r.y - anchor.y > Math.max(1, Math.min(anchor.height, r.height) * 0.45);
    if (newLine) {
      if (rect && currentText) lines.push({ text: currentText, rect });
      anchor = r;
      currentText = r.text.replace(/\s/g, '');
      rect = { x: r.x, y: r.y, width: r.width, height: r.height };
    } else if (rect) {
      const right = Math.max(rect.x + rect.width, r.x + r.width);
      const bottom = Math.max(rect.y + rect.height, r.y + r.height);
      rect.x = Math.min(rect.x, r.x);
      rect.y = Math.min(rect.y, r.y);
      rect.width = right - rect.x;
      rect.height = bottom - rect.y;
      currentText += r.text.replace(/\s/g, '');
    }
  }
  if (rect && currentText) lines.push({ text: currentText, rect });
  return lines;
}

export function comparePageDetails(
  beforeRuns: readonly PrintTextRun[],
  afterRuns: readonly PrintTextRun[],
  beforeElements: readonly LayoutPageElement[] = [],
  afterElements: readonly LayoutPageElement[] = [],
): LayoutDiffDetail[] {
  const details: LayoutDiffDetail[] = [];

  // 1. Per-glyph / per-run coordinate drift
  const beforeValid = beforeRuns.filter(r => r.text.trim() && !r.unverifiedGeometry && [r.x, r.y, r.width, r.height].every(Number.isFinite));
  const afterValid = afterRuns.filter(r => r.text.trim() && !r.unverifiedGeometry && [r.x, r.y, r.width, r.height].every(Number.isFinite));
  const matchedPairs: Array<{ a: PrintTextRun; b: PrintTextRun; shift: number }> = [];
  const usedAfter = new Set<number>();

  const afterByKey = new Map<string, number[]>();
  afterValid.forEach((r, idx) => {
    const k = runKey(r);
    if (!k) return;
    const arr = afterByKey.get(k);
    if (arr) arr.push(idx);
    else afterByKey.set(k, [idx]);
  });

  for (const a of beforeValid) {
    let idx: number | undefined;
    const k = runKey(a);
    if (k) {
      idx = afterByKey.get(k)?.find(i => !usedAfter.has(i));
    }
    if (idx === undefined) {
      const compactA = a.text.trim();
      let bestDist = Infinity;
      for (let j = 0; j < afterValid.length; j++) {
        if (usedAfter.has(j)) continue;
        if (afterValid[j].text.trim() !== compactA) continue;
        const dist = Math.hypot(afterValid[j].x - a.x, afterValid[j].y - a.y);
        if (dist < bestDist) {
          bestDist = dist;
          idx = j;
        }
      }
    }
    if (idx === undefined) continue;
    usedAfter.add(idx);
    const b = afterValid[idx];
    const dx = b.x - a.x;
    const dy = b.y - a.y;
    let shift = Math.hypot(dx, dy);
    if (shift <= 0.35 && a.charBoxes?.length && b.charBoxes?.length && a.charBoxes.length === b.charBoxes.length) {
      for (let c = 0; c < a.charBoxes.length; c++) {
        const gShift = Math.hypot(b.charBoxes[c].x - a.charBoxes[c].x, b.charBoxes[c].y - a.charBoxes[c].y);
        if (gShift > shift) shift = gShift;
      }
    }
    if (shift > 0.35) matchedPairs.push({ a, b, shift });
  }

  matchedPairs.sort((p, q) => q.shift - p.shift);
  for (const { a, b } of matchedPairs.slice(0, 8)) {
    const dxPt = roundPt(b.x - a.x);
    const dyPt = roundPt(b.y - a.y);
    const dwPt = roundPt(b.width - a.width);
    const excerpt = b.text.trim().slice(0, 18);
    details.push({
      kind: 'glyph-shift',
      severity: Math.hypot(dxPt, dyPt) >= 2 ? 'warn' : 'info',
      label: t(
        `글자 위치 이동 (${dxPt >= 0 ? '+' : ''}${dxPt}, ${dyPt >= 0 ? '+' : ''}${dyPt}pt) · ${excerpt}`,
        `Glyph shift (${dxPt >= 0 ? '+' : ''}${dxPt}, ${dyPt >= 0 ? '+' : ''}${dyPt} pt) · ${excerpt}`,
      ),
      dxPt,
      dyPt,
      dwPt,
      rect: { x: b.x, y: b.y, width: Math.max(4, b.width), height: Math.max(4, b.height) },
    });
  }

  // 2. Column/cell-aware line-break changes
  const leftCols = splitRunColumns(beforeRuns);
  const rightCols = splitRunColumns(afterRuns);
  const colPairs = Math.min(leftCols.length, rightCols.length);
  for (let i = 0; i < colPairs; i++) {
    const aLines = collectBlockLines(leftCols[i]);
    const bLines = collectBlockLines(rightCols[i]);
    if (!aLines.length || !bLines.length) continue;
    const minLines = Math.min(aLines.length, bLines.length);
    let diverged = -1;
    for (let l = 0; l < minLines; l++) {
      if (aLines[l].text !== bLines[l].text) {
        diverged = l;
        break;
      }
    }
    if (aLines.length !== bLines.length) {
      const targetLine = bLines[Math.max(0, diverged >= 0 ? diverged : minLines - 1)];
      details.push({
        kind: 'line-break',
        severity: 'warn',
        label: t(
          `줄 수·줄바꿈 변경 (${aLines.length}줄 → ${bLines.length}줄)`,
          `Line break / count changed (${aLines.length} → ${bLines.length} lines)`,
        ),
        rect: targetLine.rect,
      });
    } else if (diverged >= 0) {
      const sameTotal = aLines.map(l => l.text).join('') === bLines.map(l => l.text).join('');
      if (sameTotal) {
        details.push({
          kind: 'line-break',
          severity: 'warn',
          label: t(
            `${diverged + 1}번째 줄바꿈 위치 이동 · ${bLines[diverged].text.slice(0, 16)}`,
            `Line ${diverged + 1} wrap shifted · ${bLines[diverged].text.slice(0, 16)}`,
          ),
          rect: bLines[diverged].rect,
        });
      }
    }
  }

  // 3. Table boundaries & Image/Chart/Shape displacement
  const compareGroup = (
    kinds: ReadonlyArray<LayoutPageElement['kind']>,
    detailKind: 'table-boundary' | 'image-shift',
    titleKo: string,
    titleEn: string,
  ) => {
    const aEls = beforeElements.filter(e => kinds.includes(e.kind));
    const bEls = afterElements.filter(e => kinds.includes(e.kind));
    if (!aEls.length && !bEls.length) return;
    if (aEls.length !== bEls.length) {
      const sample = bEls[0] ?? aEls[0];
      details.push({
        kind: detailKind,
        severity: 'warn',
        label: t(`${titleKo} 수 변경 (${aEls.length} → ${bEls.length})`, `${titleEn} count changed (${aEls.length} → ${bEls.length})`),
        rect: sample ? { x: sample.x, y: sample.y, width: sample.width, height: sample.height } : undefined,
      });
    }
    const usedB = new Set<number>();
    let added = 0;
    for (let i = 0; i < aEls.length && added < 6; i++) {
      const a = aEls[i];
      let bIdx = a.id ? bEls.findIndex((b, idx) => !usedB.has(idx) && b.kind === a.kind && b.id === a.id) : -1;
      if (bIdx < 0 && a.row !== undefined && a.col !== undefined) {
        bIdx = bEls.findIndex((b, idx) => !usedB.has(idx) && b.kind === a.kind && b.row === a.row && b.col === a.col);
      }
      if (bIdx < 0) {
        bIdx = bEls.findIndex((b, idx) => !usedB.has(idx) && b.kind === a.kind);
      }
      if (bIdx < 0) continue;
      usedB.add(bIdx);
      const b = bEls[bIdx];
      const dxPt = roundPt(b.x - a.x);
      const dyPt = roundPt(b.y - a.y);
      const dwPt = roundPt(b.width - a.width);
      const dhPt = roundPt(b.height - a.height);
      if (Math.abs(dxPt) > 0.5 || Math.abs(dyPt) > 0.5 || Math.abs(dwPt) > 0.5 || Math.abs(dhPt) > 0.5) {
        added++;
        details.push({
          kind: detailKind,
          severity: Math.max(Math.abs(dxPt), Math.abs(dyPt), Math.abs(dwPt), Math.abs(dhPt)) >= 2 ? 'warn' : 'info',
          label: t(
            `${titleKo} 변경 (위치 ${dxPt >= 0 ? '+' : ''}${dxPt}, ${dyPt >= 0 ? '+' : ''}${dyPt}pt · 크기 ${dwPt >= 0 ? '+' : ''}${dwPt}, ${dhPt >= 0 ? '+' : ''}${dhPt}pt)`,
            `${titleEn} changed (pos ${dxPt >= 0 ? '+' : ''}${dxPt}, ${dyPt >= 0 ? '+' : ''}${dyPt} pt · size ${dwPt >= 0 ? '+' : ''}${dwPt}, ${dhPt >= 0 ? '+' : ''}${dhPt} pt)`,
          ),
          dxPt,
          dyPt,
          dwPt,
          dhPt,
          rect: { x: b.x, y: b.y, width: Math.max(4, b.width), height: Math.max(4, b.height) },
        });
      }
    }
  };

  compareGroup(['table', 'table-cell'], 'table-boundary', '표 경계', 'Table boundary');
  compareGroup(['image', 'chart', 'shape'], 'image-shift', '이미지·개체', 'Image/object');

  // 4. Font family changes
  const oldFonts = new Set(beforeValid.map(r => comparableFont(r.fontFamily ?? '').trim()).filter(Boolean));
  const newFonts = new Set(afterValid.map(r => comparableFont(r.fontFamily ?? '').trim()).filter(Boolean));
  const removed = [...oldFonts].find(f => !newFonts.has(f));
  const added = [...newFonts].find(f => !oldFonts.has(f));
  if (removed && added) {
    const sample = afterValid.find(r => comparableFont(r.fontFamily ?? '').trim() === added);
    details.push({
      kind: 'font-change',
      severity: 'warn',
      label: t(`글꼴 변경·대체 (${removed.slice(0, 40)} → ${added.slice(0, 40)})`, `Font changed (${removed.slice(0, 40)} → ${added.slice(0, 40)})`),
      rect: sample ? { x: sample.x, y: sample.y, width: Math.max(4, sample.width), height: Math.max(4, sample.height) } : undefined,
    });
  }

  return details;
}
