import { describe, expect, it, vi, afterEach } from 'vitest';
import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { OutputPane } from '../../components/OutputPane';
import { queuePageWork } from '../pageWorkQueue';
import { useUndoHistory, estimateSnapshotBytes, type UndoHistory } from '../useHistory';

(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true;

describe('memoryCleanup guards', () => {
  afterEach(() => {
    vi.useRealTimers();
    vi.restoreAllMocks();
  });

  it('zeros OutputPane backing canvas dimensions on unmount', async () => {
    class MockResizeObserver {
      observe() {}
      disconnect() {}
      unobserve() {}
    }
    vi.stubGlobal('ResizeObserver', MockResizeObserver);

    const host = document.createElement('div');
    document.body.appendChild(host);
    const root = createRoot(host);
    const control = {
      pin: {
        output: { pdf: new Uint8Array([1, 2, 3]), engine: 'libreoffice' as const, origin: 'bundle' as const },
        before: undefined,
        live: false,
      },
      current: undefined,
      stale: false,
      progress: '',
      failure: '',
      toggleLive: vi.fn(),
      toggle: vi.fn(),
      close: vi.fn(),
      refresh: vi.fn(),
    };

    await act(async () => {
      root.render(
        <OutputPane
          control={control as never}
          onChoose={vi.fn()}
          onCompare={vi.fn()}
        />,
      );
    });
    const canvas = host.querySelector('canvas')!;
    expect(canvas).toBeTruthy();
    canvas.width = 1200;
    canvas.height = 1600;
    await act(async () => {
      root.unmount();
    });
    expect(canvas.width).toBe(0);
    expect(canvas.height).toBe(0);
    host.remove();
  });

  it('releases pageWorkQueue concurrency slots if a task stalls past 30 seconds', async () => {
    vi.useFakeTimers();
    let thirdStarted = false;
    queuePageWork(() => new Promise<void>(() => {}));
    queuePageWork(() => new Promise<void>(() => {}));
    queuePageWork(async () => {
      thirdStarted = true;
    });

    expect(thirdStarted).toBe(false);
    await vi.advanceTimersByTimeAsync(30_005);
    expect(thirdStarted).toBe(true);
  });

  it('caps undo history byte footprint around 64 MiB while preserving at least 5 entries and ignoring shared Uint8Arrays', async () => {
    const sharedBaseline = new Uint8Array(20 * 1024 * 1024);
    expect(
      estimateSnapshotBytes({ buf: sharedBaseline, note: 'abc' }, new WeakSet([sharedBaseline])),
    ).toBeLessThan(100);

    type Snap = { id: number; originalBytes: Uint8Array; blob: Uint8Array };
    let api!: UndoHistory<Snap>;
    const onChange = vi.fn();
    function Harness({ current }: { current: Snap }) {
      api = useUndoHistory(current, onChange, 'doc-mem', false);
      return null;
    }

    const host = document.createElement('div');
    const root = createRoot(host);
    let current: Snap = { id: 0, originalBytes: sharedBaseline, blob: new Uint8Array(12 * 1024 * 1024) };

    await act(async () => {
      root.render(<Harness current={current} />);
    });

    for (let i = 1; i <= 10; i++) {
      const next: Snap = { id: i, originalBytes: sharedBaseline, blob: new Uint8Array(12 * 1024 * 1024) };
      await act(async () => {
        api.push(next);
        current = next;
        root.render(<Harness current={current} />);
      });
    }

    let undoCount = 0;
    while (api.canUndo) {
      await act(async () => {
        api.undo();
      });
      undoCount++;
      if (undoCount > 15) break;
    }
    expect(undoCount).toBe(5);
    await act(async () => {
      root.unmount();
    });
  });
});
