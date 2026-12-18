// Bound background PDF geometry/text work without retaining rendered bitmaps.
let running = 0;
const pending: Array<() => void> = [];
const WORK_TIMEOUT_MS = 30_000;

export function queuePageWork(work: () => Promise<void>): () => void {
  let cancelled = false;
  const run = () => {
    if (cancelled) { advance(); return; }
    running++;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const guard = new Promise<void>((_, reject) => {
      timer = setTimeout(() => reject(new Error('page work timed out')), WORK_TIMEOUT_MS);
    });
    void Promise.race([work(), guard])
      .catch(() => {})
      .finally(() => {
        if (timer !== undefined) clearTimeout(timer);
        running--;
        advance();
      });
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
