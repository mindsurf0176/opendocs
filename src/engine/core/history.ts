import type { EngineDocument, EngineSelection } from '../types';

export interface EngineSnapshot { doc: EngineDocument; selection: EngineSelection }

/** Snapshots are copied both on entry and exit: callers cannot mutate stored undo state. */
export class EngineHistory {
  private past: EngineSnapshot[] = [];
  private future: EngineSnapshot[] = [];
  private current: EngineSnapshot | undefined;
  readonly limit: number;

  constructor(initial?: EngineSnapshot, limit = 100) {
    this.limit = Math.max(1, Math.floor(Number.isFinite(limit) ? limit : 100));
    this.current = initial ? structuredClone(initial) : undefined;
  }

  get canUndo(): boolean { return this.past.length > 0; }
  get canRedo(): boolean { return this.future.length > 0; }
  get snapshot(): EngineSnapshot | undefined { return this.current ? structuredClone(this.current) : undefined; }

  push(snapshot: EngineSnapshot): void {
    if (this.current) this.past.push(this.current);
    if (this.past.length > this.limit) this.past.shift();
    this.current = structuredClone(snapshot);
    this.future = [];
  }

  undo(): EngineSnapshot | undefined {
    const previous = this.past.pop();
    if (!previous) return undefined;
    if (this.current) this.future.push(this.current);
    this.current = previous;
    return this.snapshot;
  }

  redo(): EngineSnapshot | undefined {
    const next = this.future.pop();
    if (!next) return undefined;
    if (this.current) this.past.push(this.current);
    this.current = next;
    return this.snapshot;
  }

  clear(snapshot?: EngineSnapshot): void {
    this.past = []; this.future = [];
    this.current = snapshot ? structuredClone(snapshot) : undefined;
  }
}
