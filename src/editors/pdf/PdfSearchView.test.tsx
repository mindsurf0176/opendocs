import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, it, vi } from 'vitest';
import type { PDFDocumentProxy } from 'pdfjs-dist';
import { PdfPageView } from './PdfPageViews';

vi.mock('pdfjs-dist', () => ({ Util: { transform: () => [12,0,0,12,10,30] } }));

it('indexes only on demand, then centers a repeated hit after deferred paint', async () => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT',true);
  let notify!: IntersectionObserverCallback;
  vi.stubGlobal('IntersectionObserver', class {
    constructor(cb: IntersectionObserverCallback) { notify = cb; }
    observe() {} unobserve() {} disconnect() {}
  });
  vi.spyOn(HTMLCanvasElement.prototype,'getContext').mockReturnValue({setTransform:vi.fn()} as unknown as CanvasRenderingContext2D);
  const original = Element.prototype.scrollIntoView;
  const scroll = vi.fn();
  Element.prototype.scrollIntoView = scroll;
  const host = document.createElement('div');
  const root = createRoot(host);
  const cleanup = vi.fn();
  const getTextContent = vi.fn(async () => ({items:[
    {str:'ABC ABC',width:70,height:12,transform:[12,0,0,12,10,30]}
  ]}));
  const props = {
    pdfDoc:{getPage:async () => ({rotate:0, cleanup, getTextContent,
      getViewport:()=>({width:600,height:800}), render:()=>({promise:Promise.resolve(),cancel:vi.fn()})})} as unknown as PDFDocumentProxy,
    pageItem:{id:'p',sourceIndex:0,rotation:0}, pageNumber:1, zoom:1, tool:'select' as const, color:'#000',
    annotations:[],selectedAnnotId:null,onSelectAnnotation:vi.fn(),onAddAnnotation:vi.fn(),onDeleteAnnotation:vi.fn(),
    onUpdateAnnotation:vi.fn(),onMoveAnnotation:vi.fn(),onResizeAnnotation:vi.fn(),
  };
  try {
    await act(async () => root.render(<PdfPageView {...props} searchQuery="" />));
    expect(getTextContent).not.toHaveBeenCalled();
    expect(cleanup).not.toHaveBeenCalled();
    await act(async () => root.render(<PdfPageView {...props} searchQuery="ABC" activeHit={{index:1}} />));
    const target = host.firstElementChild!;
    expect(scroll.mock.contexts[0]).toBe(target);
    await act(async () => notify([{target,isIntersecting:true} as IntersectionObserverEntry], {} as IntersectionObserver));
    const active = host.querySelector<HTMLElement>('[data-active-hit]')!;
    expect(active.style.left).toBe('40px');
    expect(scroll.mock.contexts.at(-1)).toBe(active);
    expect(cleanup).toHaveBeenCalledTimes(2);
  } finally {
    await act(async () => root.unmount());
    Element.prototype.scrollIntoView = original;
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  }
});
