import { useCallback, useEffect, useRef, useState } from 'react';

const MAX_HISTORY = 60;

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
      pastRef.current = [...pastRef.current.slice(-(MAX_HISTORY - 1)), latestRef.current];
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
    futureRef.current = [latestRef.current, ...futureRef.current.slice(0, MAX_HISTORY - 1)];
    latestRef.current = prev;
    onChange(prev);
    setTick((n) => n + 1);
  }, [onChange]);

  const redo = useCallback(() => {
    if (futureRef.current.length === 0) return;
    const next = futureRef.current[0];
    futureRef.current = futureRef.current.slice(1);
    pastRef.current = [...pastRef.current.slice(-(MAX_HISTORY - 1)), latestRef.current];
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
