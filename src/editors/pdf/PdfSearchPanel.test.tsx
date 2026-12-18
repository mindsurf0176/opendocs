import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, it, vi } from 'vitest';
import { PdfEditor } from '../PdfEditor';

vi.mock('pdfjs-dist', () => ({
  GlobalWorkerOptions:{},
  getDocument: () => ({
    destroy:async () => {},
    promise:Promise.resolve({
      getPage:async (page:number) => ({
        rotate:0, cleanup:vi.fn(),getViewport:()=>({width:600,height:800}),
        getTextContent:async () => ({items:[{
          str:page===1?'first ABC middle ABC last':'second ABC page',
          width:140,height:12,transform:[12,0,0,12,10,30],
        }]}),
      }),
    }),
  }),
}));
vi.mock('../../formats/pdfOriginal',()=>({originalPdfBytes:async () => new Uint8Array()}));
vi.mock('../../platform/photoOcr',()=>({isAppleScanAvailable:()=>false}));
vi.mock('../pdf/ScanDialog',()=>({ScanDialog:()=>null}));
vi.mock('../pdf/PdfOriginalEditor',()=>({PdfOriginalEditor:()=>null}));
vi.mock('../../platform/fileSystem',()=>({}));
vi.mock('../../hooks/usePinchZoom',()=>({usePinchZoom:()=>{}}));

it('lists page context and navigates by occurrence, including two on the same page',async () => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT',true);
  vi.stubGlobal('IntersectionObserver',class { observe() {} unobserve() {} disconnect() {} });
  const host = document.createElement('div');
  document.body.append(host);
  const root = createRoot(host);
  const model = {sourceBytes:new Uint8Array(),annotations:[],
    pages:[0,1].map(sourceIndex=>({id:String(sourceIndex),rotation:0,sourceIndex}))};
  try {
    await act(async () => root.render(<PdfEditor model={model} docId="test" findOpen
      onFindOpenChange={vi.fn()} onChange={vi.fn()} requestAdvancedTools={()=>false} />));
    const input = host.querySelector<HTMLInputElement>('[role=dialog] input')!;
    await act(async () => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value')!.set!.call(input,'abc');
      input.dispatchEvent(new Event('input',{bubbles:true}));
    });
    await act(async () => { await new Promise(resolve=>setTimeout(resolve,100)); });
    const rows = host.querySelectorAll<HTMLButtonElement>('nav button');
    expect(rows).toHaveLength(2);
    expect(rows[0].textContent).toContain('first ABC middle');
    expect(host.textContent).toContain('1/3');
    await act(async () => { input.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true})); });
    expect(host.textContent).toContain('2/3');
    expect(rows[0].getAttribute('aria-current')).toBe('true');
    await act(async () => rows[1].click());
    expect(host.textContent).toContain('3/3');
    expect(rows[1].getAttribute('aria-current')).toBe('true');
  } finally {
    await act(async () => root.unmount());
    host.remove();
    vi.unstubAllGlobals();
  }
});
