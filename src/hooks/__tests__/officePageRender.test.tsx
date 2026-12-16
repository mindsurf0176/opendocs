import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, it, vi } from 'vitest';
import type { Editor } from '@tiptap/react';
import { OfficeLayoutView } from '../../components/OfficeLayoutView';
const mocks = vi.hoisted(() => ({ load: vi.fn() }));
vi.mock('../../hooks/useDocumentFonts', () => ({ useDocumentFonts: () => 1 }));
vi.mock('../../hooks/useElementSize', () => ({ useElementSize: () => ({ width: 800, height: 1000 }) }));
vi.mock('../../components/HangulLayoutView', () => ({ LiveLayoutLayer: () => null, bodyLayoutRuns: (runs: unknown) => runs }));
vi.mock('../../platform/officeLayout', () => ({ loadOfficeLayout: mocks.load, scaleLayoutRun: (run: unknown) => run }));
it('revisits legacy DOCX pages without repainting every preceding page', async () => {
  (globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true;
  let painted = -1;
  const render = vi.fn(async (canvas: HTMLCanvasElement, index: number) => { painted = index; canvas.width = 800; canvas.height = 1000; });
  const destroy = vi.fn();
  mocks.load.mockResolvedValue({ count: 3, aspectRatio: () => 0.8, pageSize: () => ({ widthPt: 600 }),
    render, textRuns: () => [{ text: `page ${painted}` }], destroy });
  const context = vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({ drawImage: vi.fn() } as unknown as CanvasRenderingContext2D);
  const scroll = vi.fn();
  const originalScroll = HTMLElement.prototype.scrollTo;
  HTMLElement.prototype.scrollTo = scroll;
  const host = document.createElement('div'); document.body.append(host); const root = createRoot(host);
  const flush = async () => { await act(async () => { await new Promise(resolve => setTimeout(resolve, 0)); }); };
  try {
    await act(async () => root.render(<OfficeLayoutView format="docx" bytes={new Uint8Array([1])} dirty={false}
      editor={{} as Editor} onSwitchToEdit={() => {}} />)); await flush();
    const click = async (label: string) => { await act(async () => (host.querySelector(`[aria-label="${label}"]`) as HTMLButtonElement).click()); await flush(); };
    await click('다음 쪽'); await click('이전 쪽'); await click('다음 쪽');
    expect(render.mock.calls.map(call => call[1])).toEqual([0, 1, 0, 1]);
    expect(scroll).toHaveBeenCalledTimes(3);
    expect(host.textContent).toContain('2 / 3');
  } finally {
    await act(async () => root.unmount()); host.remove(); context.mockRestore(); HTMLElement.prototype.scrollTo = originalScroll;
  }
  expect(destroy).toHaveBeenCalledTimes(1);
});
