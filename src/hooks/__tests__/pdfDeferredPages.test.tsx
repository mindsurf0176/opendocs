import { act } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import type { PDFDocumentProxy } from 'pdfjs-dist';
import { PdfPageView, PdfPageThumbnail } from '../../editors/pdf/PdfPageViews';

const getDocument = vi.hoisted(() => vi.fn());
vi.mock('pdfjs-dist', () => ({ getDocument, Util: { transform: () => [1, 0, 0, 12, 0, 12] } }));
let root: Root, host: HTMLDivElement;
let notify: IntersectionObserverCallback;
const flush = async () => { await act(async () => { await new Promise(resolve => setTimeout(resolve, 10)); }); };
beforeEach(() => {
  (globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true;
  vi.stubGlobal('IntersectionObserver', class {
    constructor(cb: IntersectionObserverCallback) { notify = cb; }
    observe() {} unobserve() {} disconnect() {}
  });
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({ setTransform: vi.fn() } as unknown as CanvasRenderingContext2D);
  host = document.createElement('div'); document.body.append(host); root = createRoot(host);
});
afterEach(async () => { await act(async () => root.unmount()); host.remove(); vi.unstubAllGlobals(); vi.restoreAllMocks(); });
it('indexes distant PDF pages without rasterizing them, paints on jump and releases bitmaps on exit', async () => {
  const render = vi.fn(() => ({ promise: Promise.resolve(), cancel: vi.fn() }));
  const getPage = vi.fn(async () => ({
    rotate: 0,
    getViewport: ({ scale }: { scale: number }) => ({ width: 600 * scale, height: 900 * scale, transform: [] }),
    render,
    getTextContent: async () => ({ items: [15,16].map(x => ({
      str:'find me', width:30, height:12, transform:[12,0,0,12,x,640],
    })) }),
  }));
  const extracted = vi.fn();
  const props = {
    pdfDoc: { getPage } as unknown as PDFDocumentProxy,
    pageItem: { id: 'distant', sourceIndex: 80, rotation: 0 }, pageNumber: 81, zoom: 1,
    tool: 'select' as const, color: '#000000', searchQuery: 'find', annotations: [], selectedAnnotId: null,
    onSelectAnnotation: vi.fn(), onAddAnnotation: vi.fn(), onUpdateAnnotation: vi.fn(), onMoveAnnotation: vi.fn(),
    onResizeAnnotation: vi.fn(), onDeleteAnnotation: vi.fn(), onTextExtracted: extracted,
  };
  await act(async () => root.render(<PdfPageView {...props} />)); await flush();
  expect(render).not.toHaveBeenCalled();
  expect(extracted).toHaveBeenCalledWith('distant', 'find me');
  const page = host.querySelector('[data-pdf-page-id]')!;
  const intersect = (visible: boolean) => notify([{ target: page, isIntersecting: visible } as unknown as IntersectionObserverEntry], {} as IntersectionObserver);
  await act(async () => intersect(true)); await flush();
  expect(render).toHaveBeenCalledTimes(1);
  expect(host.querySelector('canvas')!.width).toBe(600);
  expect(host.textContent?.match(/find me/g)).toHaveLength(1);
  await act(async () => root.render(<PdfPageView {...props} onTextExtracted={vi.fn()} />)); await flush();
  expect(render).toHaveBeenCalledTimes(1); // parent callback identity must not repaint
  await act(async () => intersect(false));
  expect(host.querySelector('canvas')!.width).toBe(0);
  expect(host.querySelector('[data-pdf-page-id]')).toBe(page);
  expect(host.textContent).not.toContain('find me');
  await act(async () => root.render(<PdfPageView {...props} zoom={1.5} />));
  expect((page.firstElementChild as HTMLElement).style.height).toBe('1350px');
});
it('does not render thumbnails until they approach the sidebar viewport', async () => {
  const render = vi.fn(() => ({ promise: Promise.resolve(), cancel: vi.fn() }));
  const pdfDoc = { getPage: async () => ({ rotate: 0, getViewport: () => ({ width: 120, height: 170 }), render }) } as unknown as PDFDocumentProxy;
  await act(async () => root.render(<PdfPageThumbnail pdfDoc={pdfDoc} pageItem={{ id: 'thumb', sourceIndex: 0, rotation: 0 }} />));
  expect(render).not.toHaveBeenCalled();
  const canvas = host.querySelector('canvas')!;
  await act(async () => notify([{ target: canvas, isIntersecting: true } as unknown as IntersectionObserverEntry], {} as IntersectionObserver)); await flush();
  expect(render).toHaveBeenCalledTimes(1);
  await act(async () => notify([{ target: canvas, isIntersecting: false } as unknown as IntersectionObserverEntry], {} as IntersectionObserver));
  expect(canvas.width).toBe(0);
});

it('shares an imported document until the last thumbnail exits and bounds large backing stores', async () => {
  const destroy = vi.fn(async () => {});
  const cleanup = vi.fn();
  const bytes = new Uint8Array([1, 2, 3]);
  const page = {
    rotate: 0, getViewport: () => ({ width: 5000, height: 6000 }),
    render: () => ({ promise: Promise.resolve(), cancel: vi.fn() }), cleanup,
  };
  getDocument.mockReturnValue({ promise: Promise.resolve({ getPage: async () => page }), destroy });
  await act(async () => root.render(<>{[0, 1].map(i => <PdfPageThumbnail key={i} pdfDoc={null}
    pageItem={{ id: String(i), sourceIndex: i, rotation: 0, externalPdfBytes: bytes }} />)}</>));
  const canvases = Array.from(host.querySelectorAll('canvas'));
  const intersect = (targets: Element[], isIntersecting: boolean) => notify(targets.map(target =>
    ({ target, isIntersecting } as IntersectionObserverEntry)), {} as IntersectionObserver);
  await act(async () => intersect(canvases, true)); await flush();
  expect(getDocument).toHaveBeenCalledOnce();
  expect(getDocument.mock.calls[0][0].data).not.toBe(bytes);
  expect(getDocument.mock.calls[0][0].data).toEqual(bytes);
  expect(cleanup).toHaveBeenCalledTimes(2);
  expect(canvases[0].width * canvases[0].height).toBeLessThanOrEqual(512 * 768);
  await act(async () => intersect([canvases[0]], false));
  expect(destroy).not.toHaveBeenCalled();
  await act(async () => intersect([canvases[1]], false));
  expect(destroy).toHaveBeenCalledOnce();
});
