import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { isAppleScanAvailable, pickPhotoPdf, recognizePage, saveScanCopy } from './photoOcr';
import { localOcr } from './localOcr';

const { invoke, save, open } = vi.hoisted(()=>({invoke:vi.fn(),save:vi.fn(),open:vi.fn()}));
vi.mock('@tauri-apps/api/core',()=>({invoke}));
vi.mock('@tauri-apps/plugin-dialog',()=>({save, open}));
vi.mock('./localOcr', () => ({ localOcr: vi.fn() }));
beforeEach(()=>{
  vi.stubGlobal('__TAURI_INTERNALS__',{});
  vi.stubGlobal('__OPENDOCS_OS__','macos');
});
afterEach(()=>{ vi.useRealTimers(); vi.unstubAllGlobals(); vi.restoreAllMocks(); vi.resetAllMocks(); });

const lines = [{text:'한글',x:0.1,y:0.2,w:0.3,h:0.4}];

it('uses offline recognition for malformed native results but rejects invalid worker results', async () => {
  vi.stubGlobal('__OPENDOCS_OS__','ios');
  const bad = [{...lines[0], y:NaN}];
  invoke.mockResolvedValue(bad);
  vi.mocked(localOcr).mockResolvedValueOnce(lines).mockResolvedValueOnce(bad);
  expect(await recognizePage('page', new AbortController().signal)).toEqual(lines);
  await expect(recognizePage('page', new AbortController().signal)).rejects.toThrow();
});

it('does not bypass native result limits by retrying with another engine', async () => {
  vi.stubGlobal('__OPENDOCS_OS__','ios');
  invoke.mockResolvedValueOnce(Array(501).fill(lines[0]));
  await expect(recognizePage('page', new AbortController().signal)).rejects.toThrow();
  expect(localOcr).not.toHaveBeenCalled();
});

it('uses an independent offline scan on each Mac attempt', async () => {
  vi.mocked(localOcr).mockResolvedValue(lines);
  for (let i = 0; i < 3; i++) {
    expect(await recognizePage('page', new AbortController().signal)).toEqual(lines);
  }
  expect(localOcr).toHaveBeenCalledTimes(3);
  expect(invoke).not.toHaveBeenCalled();
});

it('keeps native iOS results and enforces the original safety limit', async () => {
  vi.stubGlobal('__OPENDOCS_OS__','ios');
  invoke.mockResolvedValueOnce(lines).mockRejectedValueOnce('limit');
  const { signal } = new AbortController();
  expect(await recognizePage('page', signal)).toEqual(lines);
  await expect(recognizePage('page', signal)).rejects.toThrow();
  expect(localOcr).not.toHaveBeenCalled();
});

it.each(['busy', 'unavailable', 'empty'])('recovers from an iOS %s result', async failure => {
  vi.stubGlobal('__OPENDOCS_OS__','ios');
  if (failure === 'empty') invoke.mockResolvedValueOnce([]);
  else invoke.mockRejectedValueOnce(failure);
  vi.mocked(localOcr).mockResolvedValueOnce(lines);
  const { signal } = new AbortController();
  expect(await recognizePage('page', signal)).toEqual(lines);
  expect(localOcr).toHaveBeenCalledWith('page', signal);
});

it('cancels only the stalled iOS request and ignores late results', async () => {
  vi.useFakeTimers();
  vi.stubGlobal('__OPENDOCS_OS__','ios');
  let late!: (result: unknown) => void;
  invoke.mockReturnValueOnce(new Promise(resolve => { late = resolve; }));
  vi.mocked(localOcr).mockResolvedValueOnce(lines);
  const scan = recognizePage('page', new AbortController().signal);
  const { key } = invoke.mock.calls[0][1];
  await vi.advanceTimersByTimeAsync(25000);
  expect(invoke).toHaveBeenLastCalledWith('apple_scan', { action:'cancel', key, payload:'' });
  expect(await scan).toEqual(lines);
  late([{...lines[0],text:'old'}]);
  expect(vi.getTimerCount()).toBe(0);
  expect(localOcr).toHaveBeenCalledTimes(1);
});

it('settles immediately on cancellation even if Vision never replies', async () => {
  vi.stubGlobal('__OPENDOCS_OS__','ios');
  invoke.mockReturnValueOnce(new Promise(() => {}));
  const controller = new AbortController();
  const scan = recognizePage('page', controller.signal);
  controller.abort();
  await expect(scan).rejects.toMatchObject({ name: 'AbortError' });
  expect(invoke).toHaveBeenCalledTimes(2);
  expect(localOcr).not.toHaveBeenCalled();
});

it('only exposes the scanner in the Apple app',async()=>{
  expect(isAppleScanAvailable()).toBe(true);
  vi.stubGlobal('__OPENDOCS_OS__','android');
  expect(isAppleScanAvailable()).toBe(false);
  await expect(pickPhotoPdf()).rejects.toThrow();
  expect(invoke).not.toHaveBeenCalled();
});
it('returns null when the picker closes and never forwards image data',async()=>{
  open.mockResolvedValue(null);
  vi.spyOn(HTMLInputElement.prototype,'click').mockImplementation(function(this:HTMLInputElement){
    this.dispatchEvent(new Event('cancel'));
  });
  expect(await pickPhotoPdf()).toBeNull();
  expect(invoke).not.toHaveBeenCalled();
});
it('never writes a cancelled or matching destination and uses exclusive creation on Mac',async()=>{
  const bytes = new Uint8Array([37,80,68,70]);
  save.mockResolvedValueOnce(null).mockResolvedValueOnce('/x/FILE.pdf').mockResolvedValueOnce('/x/new.pdf');
  await expect(saveScanCopy('file.pdf',bytes)).rejects.toMatchObject({name:'AbortError'});
  await expect(saveScanCopy('file.pdf',bytes,'/x/file.pdf')).rejects.toThrow();
  expect(invoke).not.toHaveBeenCalled();
  expect(await saveScanCopy('file.pdf',bytes)).toBe('new.pdf');
  expect(invoke).toHaveBeenCalledWith('save_scan_copy',{path:'/x/new.pdf',bytes:[37,80,68,70]});
});
it('uses Files export on iOS and reports cancelled exports',async()=>{
  vi.stubGlobal('__OPENDOCS_OS__','ios');
  invoke.mockResolvedValueOnce(null);
  await expect(saveScanCopy('copy.pdf',new Uint8Array([1]))).rejects.toMatchObject({name:'AbortError'});
  expect(invoke).toHaveBeenCalledWith('export_ios_file',{name:'copy.pdf',bytes:[1]});
});
