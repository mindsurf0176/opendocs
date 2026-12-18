import { sourceKey, type HangulSource } from './hangulSession';
import type { PrintTextRun } from './officeLayout';

type Paint = PrintTextRun & { source?: HangulSource };

function contains(box: Pick<Paint, 'x' | 'y' | 'width' | 'height'>, x: number, y: number) {
  return x >= box.x && x < box.x + box.width && y >= box.y && y < box.y + box.height;
}

/** Pick from ALL painted runs, including uneditable ones. Only after choosing a
 * line can the caller look up its editable source. This keeps a locked label,
 * header or stale run from redirecting a tap into an adjacent paragraph. */
export function layoutHit<T extends Paint>(runs: readonly T[], x: number, y: number): T | undefined {
  if (!Number.isFinite(x) || !Number.isFinite(y)) return;
  let best: T | undefined;
  let area = Infinity;
  let vertical = Infinity;
  let horizontal = Infinity;
  let cellOwner: string | undefined;
  let conflictingCells = false;
  for (const run of runs) {
    if (!Number.isFinite(run.x + run.y + run.width + run.height) || run.height <= 0 || run.width < 0) continue;
    const dx = Math.max(run.x - x, x - run.x - run.width, 0);
    // Adjacent line boxes share an edge. Their intervals are [top, bottom).
    const bottom = run.y + run.height;
    const dy = y >= bottom ? Math.max(Number.EPSILON, y - bottom) : Math.max(0, run.y - y);
    const cell = run.cell;
    if (cell) {
      if (!Number.isFinite(cell.x + cell.y + cell.width + cell.height) || cell.width <= 0 || cell.height <= 0) continue;
      if (!contains(cell, x, y)) continue;
      const path = run.docx?.source?.path;
      const owner = run.source?.cellPath.length ? sourceKey(run.source).split('/').slice(0, -1).join('/') :
        path && path.length >= 4 ? path.slice(0, -1).join('/') : undefined;
      if (owner && cellOwner && owner !== cellOwner &&
          !owner.startsWith(cellOwner + '/') && !cellOwner.startsWith(owner + '/')) conflictingCells = true;
      // Retain the deepest address even when the parent is painted again
      // between two overlapping nested siblings.
      if (owner && (!cellOwner || owner.length > cellOwner.length)) cellOwner = owner;
    } else if (run.source?.cellPath.length || (run.docx?.source?.path.length ?? 0) >= 4) {
      // Never extend a table line across an unknown cell boundary.
      if (!contains(run, x, y)) continue;
    } else if (dy > run.height * 0.4) {
      // Allow small gaps between lines, never a distant blank part of the page.
      continue;
    }
    const size = cell ? cell.width * cell.height : Infinity;

    if (size > area) continue;
    if (size === area && (dy > vertical || (dy === vertical && dx > horizontal))) continue;
    if (size === area && dy === vertical && dx === horizontal && best &&
        (cell && Boolean(run.text) !== Boolean(best.text) ? !run.text :
        Math.abs(y - run.y - run.height / 2) >= Math.abs(y - best.y - best.height / 2))) continue;
    best = run;
    area = size;
    vertical = dy;
    horizontal = dx;
  }
  // Some renderers expose a merged continuation with the restart cell's clip.
  // A tap shared by distinct source cells must not pick whichever run was last.
  return conflictingCells ? undefined : best;
}

/** Measure relative to the painted surface, not to a minimum-sized focus proxy
 * or the browser's adjusted touch target. CSS zoom and scrolling cancel out. */
export function layoutPoint(rect: Pick<DOMRect, 'left' | 'top' | 'width'>, width: number, clientX: number, clientY: number) {
  const scale = width / rect.width;
  return { x: (clientX - rect.left) * scale, y: (clientY - rect.top) * scale };
}
