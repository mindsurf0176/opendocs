// Bound background PDF geometry/text work without retaining rendered bitmaps.
let running = 0;
const pending: Array<() => void> = [];
export function queuePageWork(work: () => Promise<void>): () => void {
  let cancelled = false;
  const run = () => {
    if (cancelled) { advance(); return; }
    running++;
    void work().catch(() => {}).finally(() => { running--; advance(); });
  };
  const advance = () => {
    while (running < 2 && pending.length) pending.shift()!();
  };
  pending.push(run);
  advance();
  return () => {
    cancelled = true;
    const index = pending.indexOf(run);
    if (index >= 0) pending.splice(index, 1);
  };
}
