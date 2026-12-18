import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, expect, it, vi } from 'vitest';
import { SignatureVault } from './SignatureVault';

const invoke = vi.hoisted(()=>vi.fn());
vi.mock('@tauri-apps/api/core',()=>({invoke}));
afterEach(()=>{vi.restoreAllMocks();vi.unstubAllGlobals();invoke.mockReset();});

it('requires an explicit save and Pro access, fails closed and reuses or deletes by name',async()=>{
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT',true);
  vi.stubGlobal('__TAURI_INTERNALS__',{});
  vi.stubGlobal('__OPENDOCS_OS__','macos');
  const storage = vi.spyOn(Storage.prototype,'setItem');
  const host = document.createElement('div');
  const root = createRoot(host);
  const allowed = vi.fn(()=>false);
  const insert = vi.fn();
  const data = 'data:image/png;base64,AAAA';
  invoke.mockResolvedValueOnce([]);
  await act(async()=>root.render(<SignatureVault allowed={allowed} enabled image={()=>data} insert={insert}/>));
  expect(invoke).toHaveBeenCalledTimes(1);
  expect(invoke).toHaveBeenCalledWith('apple_scan',{action:'list',key:'',payload:''});
  const input = host.querySelector('input')!;
  const click = (index:number)=>act(async()=>host.querySelectorAll('button')[index].click());
  await act(async()=>{
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value')!.set!.call(input,'work');
    input.dispatchEvent(new Event('input',{bubbles:true}));
  });
  await click(0);
  expect(invoke).toHaveBeenCalledTimes(1);
  allowed.mockReturnValue(true);
  invoke.mockRejectedValueOnce('unavailable');
  await click(0);
  expect(invoke).toHaveBeenLastCalledWith('apple_scan',{action:'save',key:'work',payload:data});
  expect(host.textContent).toContain('실패');
  expect(insert).not.toHaveBeenCalled();
  expect(storage).not.toHaveBeenCalled();
  invoke.mockResolvedValueOnce(['work']).mockResolvedValueOnce(data).mockResolvedValueOnce([]);
  await click(0);
  await click(1);
  expect(insert).toHaveBeenCalledWith(data);
  await click(2);
  expect(invoke).toHaveBeenLastCalledWith('apple_scan',{action:'load',key:'work',payload:''});
  await click(2);
  expect(invoke).toHaveBeenLastCalledWith('apple_scan',{action:'remove',key:'work',payload:''});
  expect(host.textContent).not.toContain('work');
  await act(async()=>root.unmount());
});
