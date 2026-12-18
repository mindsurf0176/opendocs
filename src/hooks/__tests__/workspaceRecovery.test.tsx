import { act } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import type { OpenDocument } from '../../types/document';
import { useWorkspace } from '../useWorkspace';
import { deleteWorkspaceDoc, listWorkspaceDocs, saveWorkspaceDoc } from '../../platform/storage';
import { serializeDocumentToBytes } from '../../formats';

vi.mock('../../platform/storage', () => ({
  listWorkspaceDocs: vi.fn(async () => []), saveWorkspaceDoc: vi.fn(), deleteWorkspaceDoc: vi.fn(),
}));
vi.mock('../../platform/fileSystem', () => ({ isTauriRuntime: () => false }));
vi.mock('../../formats', () => ({
  serializeDocumentToBytes: vi.fn(async (doc: OpenDocument) => ({
    bytes: new Uint8Array([doc.updatedAt]), actualFormat: doc.format,
  })),
}));

let root: Root;
let ws: ReturnType<typeof useWorkspace>;
const saving = { current: false };
function Host({ docs, active }: { docs: OpenDocument[]; active: string }) {
  ws = useWorkspace(docs, active, saving);
  return null;
}
function edit(n: number): OpenDocument {
  return { id: 'x', name: 'x.txt', format: 'text', payload: { kind: 'text', data: { content: String(n), language: 'text' } },
    dirty: true, fileSize: 1, updatedAt: n };
}
const render = async (doc: OpenDocument, active = doc.id) => {
  await act(async () => root.render(<Host docs={[doc]} active={active} />));
};
const saved = () => vi.mocked(saveWorkspaceDoc).mock.calls.map(([row]) => row.bytes[0]);
beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
  vi.useFakeTimers();
  root = createRoot(document.createElement('div'));
});
afterEach(async () => {
  await act(async () => root.unmount());
  vi.useRealTimers();
  vi.unstubAllGlobals();
  vi.clearAllMocks();
});

it('writes immediately, coalesces rapid input and bounds a continuous burst', async () => {
  await render(edit(1));
  expect(saved()).toEqual([1]);
  for (let i = 2; i <= 7; i++) {
    await render(edit(i));
    await act(async () => { await vi.advanceTimersByTimeAsync(100); });
  }
  expect(saved()).toEqual([1, 7]);
  await render(edit(8));
  await act(async () => { await vi.advanceTimersByTimeAsync(150); });
  expect(saved()).toEqual([1, 7, 8]);
});

it.each(['blur', 'pagehide', 'focusout', 'compositionend', 'freeze', 'visibilitychange'])('flushes on %s before timeout', async event => {
  await render(edit(1));
  await render(edit(2));
  if (event === 'visibilitychange') vi.spyOn(document, 'hidden', 'get').mockReturnValueOnce(true);
  await act(async () => {
    (['blur', 'pagehide'].includes(event) ? window : document).dispatchEvent(new Event(event));
  });
  expect(saved()).toEqual([1, 2]);
  vi.restoreAllMocks();
});

it('catches a late composition commit after switching tabs', async () => {
  await render(edit(1));
  const two = edit(2);
  await render(two);
  await render(two, 'other');
  await render(edit(3), 'other');
  expect(saved()).toEqual([1, 2, 3]);
});

it('serializes in order and rejects stale native saves, stale flushes and duplicate background events', async () => {
  let finish!: () => void;
  vi.mocked(serializeDocumentToBytes).mockImplementationOnce(() => new Promise(resolve => {
    finish = () => resolve({ bytes: new Uint8Array([1]), actualFormat: 'text' });
  }));
  const old = edit(1);
  const latest = edit(2);
  await render(old);
  await render(latest);
  await act(async () => {
    window.dispatchEvent(new Event('blur'));
    window.dispatchEvent(new Event('pagehide'));
  });
  expect(saved()).toEqual([]);
  await act(async () => finish());
  expect(await ws.record(old, { ...old, bytes: new Uint8Array([1]) })).toBe(false);
  expect(saved()).toEqual([1, 2]);
  expect(ws.status.get(latest)).toBe('saved');
  expect(ws.status.has(old)).toBe(false);
});

it('retries a transient abort, then stops after two failed retries', async () => {
  const abort = new DOMException('interrupted', 'AbortError');
  vi.mocked(saveWorkspaceDoc).mockRejectedValueOnce(abort).mockRejectedValueOnce(abort).mockRejectedValueOnce(abort);
  const doc = edit(1);
  await render(doc);
  for (const ms of [2000, 8000, 60000]) await act(async () => { await vi.advanceTimersByTimeAsync(ms); });
  expect(saved()).toEqual([1, 1, 1]);
  expect(ws.status.get(doc)).toBe('failed');
});

it('a newer edit supersedes a scheduled retry', async () => {
  vi.mocked(saveWorkspaceDoc).mockRejectedValueOnce(new DOMException('interrupted', 'AbortError'));
  await render(edit(1));
  const latest = edit(2);
  await render(latest);
  await act(async () => { await vi.advanceTimersByTimeAsync(12000); });
  expect(saved()).toEqual([1, 2]);
  expect(ws.status.get(latest)).toBe('saved');
});

it('a failed transaction never unlocks close until a successful retry', async () => {
  vi.mocked(saveWorkspaceDoc).mockRejectedValueOnce(Error('quota'));
  const doc = edit(1);
  await render(doc);
  expect(ws.status.get(doc)).toBe('failed');
  await act(async () => { await vi.advanceTimersByTimeAsync(12000); });
  expect(saved()).toEqual([1]);
  await act(async () => { expect(await ws.flush(doc)).toBe(true); });
  expect(ws.status.get(doc)).toBe('saved');
});

it('does not delete a newer revision when the confirmation was opened on an older one', async () => {
  const current = { id: 'a', name: 'a.txt', format: 'text' as const, updatedAt: 2, fileSize: 1, version: 2, versions: [] };
  vi.mocked(listWorkspaceDocs).mockResolvedValueOnce([current]);
  await act(async () => root.render(<Host docs={[]} active="" />));
  await act(async () => ws.remove(current.id, 1));
  expect(deleteWorkspaceDoc).not.toHaveBeenCalled();
  expect(ws.error).toBeTruthy();
  await act(async () => ws.remove(current.id, 2));
  expect(deleteWorkspaceDoc).toHaveBeenCalledWith(current.id, undefined, 2);
});

it('refreshes stale history when deletion conflicts with a write in another window', async () => {
  const row = { id: 'a', name: 'a.txt', format: 'text' as const, updatedAt: 1, fileSize: 1, version: 1, versions: [] };
  vi.mocked(listWorkspaceDocs).mockResolvedValueOnce([row]).mockResolvedValueOnce([{ ...row, version: 2 }]);
  vi.mocked(deleteWorkspaceDoc).mockRejectedValueOnce(new Error('conflict'));
  await act(async () => root.render(<Host docs={[]} active="" />));
  await act(async () => ws.remove(row.id, row.version));
  expect(ws.error).toBeTruthy();
  expect(ws.recentDocs[0].version).toBe(2);
});

it('keeps a document opened while an earlier history cleanup is pending', async () => {
  const key = 'opendocs.recentPreferences';
  vi.stubGlobal('localStorage', {
    getItem: (name: string) => name === key ? JSON.stringify({ days: 7 }) : null,
    setItem: vi.fn(), removeItem: vi.fn(),
  });
  const row = { name: 'old.txt', format: 'text' as const, updatedAt: 1, fileSize: 1, version: 1, versions: [] };
  let finish!: () => void;
  const first = new Promise<void>(resolve => { finish = resolve; });
  vi.mocked(listWorkspaceDocs).mockResolvedValueOnce([{ ...row, id: 'a' }, { ...row, id: 'x' }]);
  vi.mocked(deleteWorkspaceDoc).mockReturnValueOnce(first);
  await act(async () => root.render(<Host docs={[]} active="" />));
  expect(deleteWorkspaceDoc).toHaveBeenCalledTimes(1);
  await render({ ...edit(1), dirty: false });
  await act(async () => finish());
  expect(deleteWorkspaceDoc).toHaveBeenCalledTimes(1);
});
