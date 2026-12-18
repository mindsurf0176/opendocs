import { useCallback, useEffect, useRef, useState } from 'react';

const MAX_HISTORY = 60;
const MIN_HISTORY = 5;
const MAX_HISTORY_BYTES = 64 * 1024 * 1024;

function collectTypedArrays(value: unknown, seenObjects: WeakSet<object>, target: WeakSet<Uint8Array>, depth = 0): void {
  if (!value || typeof value !== 'object' || depth > 6) return;
  if (value instanceof Uint8Array) {
    target.add(value);
    return;
  }
  if (seenObjects.has(value)) return;
  seenObjects.add(value);
  if (Array.isArray(value)) {
    for (const item of value) collectTypedArrays(item, seenObjects, target, depth + 1);
    return;
  }
  for (const key of Object.keys(value)) {
    collectTypedArrays((value as Record<string, unknown>)[key], seenObjects, target, depth + 1);
  }
}

export function estimateSnapshotBytes(
  value: unknown,
  sharedBuffers?: WeakSet<Uint8Array>,
  seen = new WeakSet<object>(),
  depth = 0,
): number {
  if (value == null) return 0;
  if (typeof value === 'string') return value.length * 2;
  if (typeof value === 'number' || typeof value === 'boolean') return 8;
  if (typeof value !== 'object' || depth > 6) return 0;
  if (value instanceof Uint8Array) {
    return sharedBuffers?.has(value) ? 0 : value.byteLength;
  }
  if (seen.has(value)) return 0;
  seen.add(value);
  let total = 32;
  if (Array.isArray(value)) {
    for (const item of value) total += estimateSnapshotBytes(item, sharedBuffers, seen, depth + 1);
    return total;
  }
  for (const key of Object.keys(value)) {
    total += key.length * 2 + estimateSnapshotBytes((value as Record<string, unknown>)[key], sharedBuffers, seen, depth + 1);
  }
  return total;
}

function capHistoryByBytes<T>(entries: T[], anchor: T, maxBytes = MAX_HISTORY_BYTES): T[] {
  const capped = entries.slice(-MAX_HISTORY);
  if (capped.length <= MIN_HISTORY) return capped;
  const shared = new WeakSet<Uint8Array>();
  collectTypedArrays(anchor, new WeakSet<object>(), shared);
  const sizes = capped.map((entry) => estimateSnapshotBytes(entry, shared));
  let total = sizes.reduce((sum, n) => sum + n, 0);
  let drop = 0;
  while (total > maxBytes && capped.length - drop > MIN_HISTORY) {
    total -= sizes[drop++];
  }
  return drop > 0 ? capped.slice(drop) : capped;
}

export interface UndoHistory<T> {
  push: (next: T) => void;
  undo: () => void;
  redo: () => void;
  canUndo: boolean;
  canRedo: boolean;
}

/**
 * Lightweight controlled undo/redo history for structured document models
 * (Spreadsheet, Presentation, PDF). Automatically wires Cmd/Ctrl+Z and Cmd/Ctrl+Shift+Z.
 */
export function useUndoHistory<T>(
  current: T,
  onChange: (next: T) => void,
  resetKey?: string,
  shortcutsEnabled = true,
): UndoHistory<T> {
  const pastRef = useRef<T[]>([]);
  const futureRef = useRef<T[]>([]);
  const latestRef = useRef<T>(current);
  const [, setTick] = useState(0);

  latestRef.current = current;

  useEffect(() => {
    pastRef.current = [];
    futureRef.current = [];
    setTick((n) => n + 1);
  }, [resetKey]);

  const push = useCallback(
    (next: T) => {
      pastRef.current = capHistoryByBytes([...pastRef.current, latestRef.current], next);
      futureRef.current = [];
      latestRef.current = next;
      onChange(next);
      setTick((n) => n + 1);
    },
    [onChange],
  );

  const undo = useCallback(() => {
    if (pastRef.current.length === 0) return;
    const prev = pastRef.current[pastRef.current.length - 1];
    pastRef.current = pastRef.current.slice(0, -1);
    futureRef.current = capHistoryByBytes([latestRef.current, ...futureRef.current], prev);
    latestRef.current = prev;
    onChange(prev);
    setTick((n) => n + 1);
  }, [onChange]);

  const redo = useCallback(() => {
    if (futureRef.current.length === 0) return;
    const next = futureRef.current[0];
    futureRef.current = futureRef.current.slice(1);
    pastRef.current = capHistoryByBytes([...pastRef.current, latestRef.current], next);
    latestRef.current = next;
    onChange(next);
    setTick((n) => n + 1);
  }, [onChange]);

  useEffect(() => {
    if (!shortcutsEnabled) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (!(e.metaKey || e.ctrlKey)) return;
      const target = e.target as HTMLElement | null;
      const isTextInput =
        target &&
        (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable);
      if (isTextInput) return;

      const key = e.key.toLowerCase();
      if (key === 'z' && !e.shiftKey) {
        if (pastRef.current.length > 0) {
          e.preventDefault();
          undo();
        }
      } else if ((key === 'z' && e.shiftKey) || key === 'y') {
        if (futureRef.current.length > 0) {
          e.preventDefault();
          redo();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [undo, redo, shortcutsEnabled]);

  return {
    push,
    undo,
    redo,
    canUndo: pastRef.current.length > 0,
    canRedo: futureRef.current.length > 0,
  };
}
