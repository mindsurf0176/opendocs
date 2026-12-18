import { expect, it, vi } from 'vitest';
import { extractPdfPagesTextBrowser } from './pdfBrowser';

const getDocument = vi.hoisted(() => vi.fn());
vi.mock('pdfjs-dist', () => ({ GlobalWorkerOptions:{}, getDocument }));

it('releases pages including a failed extraction and destroys the loading task', async () => {
  const destroy = vi.fn(), cleanup = vi.fn();
  const getPage = async (i: number) => ({ cleanup, getTextContent: async () => {
    if (i === 2) throw Error('bad page');
    return {items:[]};
  }});
  getDocument.mockReturnValue({promise:Promise.resolve({getPage,numPages:3}),destroy});
  await expect(extractPdfPagesTextBrowser(new Uint8Array())).rejects.toThrow('bad page');
  expect(cleanup).toHaveBeenCalledTimes(2);
  expect(destroy).toHaveBeenCalledOnce();
});

it('destroys the loading task even when opening fails', async () => {
  const destroy = vi.fn();
  getDocument.mockReturnValue({promise:Promise.reject(Error('bad file')),destroy});
  await expect(extractPdfPagesTextBrowser(new Uint8Array())).rejects.toThrow('bad file');
  expect(destroy).toHaveBeenCalledOnce();
});
