import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createDocxInsertionSession, docxInsertionLimits, docxInsertionLines } from '../docxInsertion';
import { loadOfficeLayout, type PrintTextRun } from '../officeLayout';

vi.mock('../officeLayout', async importOriginal => ({
  ...await importOriginal<typeof import('../officeLayout')>(),
  loadOfficeLayout: vi.fn(),
}));

const paper = { count: 1, pageSize: () => ({ widthPt: 10, heightPt: 20 }) };
const marker: PrintTextRun = {
  x: 1, y: 2, width: 0, height: 3, text: '\u200b',
  docx: { source: { story: 'body', storyInstance: 'body', path: [0] } },
};

async function measure({ pixel = 0, runs = [marker], count = 1, height = 20 } = {}) {
  const zip = new JSZip();
  zip.file('word/document.xml', '<w:document xmlns:w="urn:word"><w:body><w:p/><w:p><w:r><w:t>제목</w:t></w:r></w:p></w:body></w:document>');
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  const original = document.createElement('canvas');
  original.width = 10;
  original.height = 20;
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(function (this: HTMLCanvasElement) {
    const data = new Uint8ClampedArray(10 * 20 * 4);
    if (this !== original) data[data.length - 1] = pixel;
    return { getImageData: () => ({ data }) } as unknown as CanvasRenderingContext2D;
  });
  const destroy = vi.fn();
  vi.mocked(loadOfficeLayout).mockResolvedValueOnce({
    count, pageSize: () => ({ widthPt: 10, heightPt: height }), aspectRatio: () => 0.5, destroy,
    render: async canvas => { canvas.width = 10; canvas.height = 20; },
    textRuns: () => runs,
  });
  const lines = await docxInsertionLines(bytes, paper, 0, 10, 1, original, new AbortController().signal);
  expect(destroy).toHaveBeenCalledOnce();
  return lines;
}

afterEach(() => { vi.restoreAllMocks(); vi.clearAllMocks(); });

describe('DOCX blank insertion lines', () => {
  it('returns only the empty address stripped of measurement text', async () => {
    expect(await measure()).toMatchObject([{ text: '', width: 0, docx: { source: { path: [0] } } }]);
  });
  it.each([
    { pixel: 1 }, { count: 2 }, { height: 21 }, { runs: [marker, marker] },
    { runs: [{ ...marker, width: 1 }] },
    { runs: [{ ...marker, docx: { source: { ...marker.docx!.source!, path: [1] } } }] },
  ])('rejects changed output or ambiguous positions %#', async options => {
    expect(await measure(options)).toEqual([]);
  });
});

describe('large DOCX measurement session', () => {
  async function setup(body = '<w:p/>', media = false) {
    const zip = new JSZip();
    zip.file('word/document.xml', `<w:document xmlns:w="urn:word"><w:body>${body}</w:body></w:document>`);
    if (media) zip.file('word/media/image.png', new Uint8Array(9 * 1024 * 1024));
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'STORE' });
    const original = document.createElement('canvas');
    original.width = 10; original.height = 20;
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(() => ({
      getImageData: () => ({ data: new Uint8ClampedArray(800) }),
    }) as unknown as CanvasRenderingContext2D);
    const destroy = vi.fn();
    const render = vi.fn(async (canvas: HTMLCanvasElement) => { canvas.width = 10; canvas.height = 20; });
    vi.mocked(loadOfficeLayout).mockResolvedValue({
      ...paper, aspectRatio: () => .5, render, destroy, textRuns: () => [marker],
    });
    const session = createDocxInsertionSession(bytes);
    const lines = (signal = new AbortController().signal) => session.lines(paper, 0, 10, 1, original, signal);
    return { session, lines, bytes, destroy, render };
  }
  it('measures image-heavy archives over 8 MiB and reuses one isolated renderer', async () => {
    const { session, lines, bytes, destroy, render } = await setup('<w:p/>', true);
    const before = bytes.slice();
    expect(bytes.byteLength).toBeGreaterThan(8 * 1024 * 1024);
    expect(await lines()).toHaveLength(1);
    expect(await lines()).toHaveLength(1);
    expect(loadOfficeLayout).toHaveBeenCalledOnce();
    expect(render).toHaveBeenCalledTimes(2);
    expect(bytes.every((value, index) => value === before[index])).toBe(true);
    session.destroy();
    await Promise.resolve(); await Promise.resolve();
    expect(destroy).toHaveBeenCalledOnce();
    expect(await lines()).toEqual([]);
  });
  it('handles more than 1024 blank source addresses without changing their ordinals', async () => {
    const { session, lines } = await setup('<w:p/>'.repeat(1100));
    expect(await lines()).toHaveLength(1);
    const copy = await JSZip.loadAsync(vi.mocked(loadOfficeLayout).mock.calls[0][1]);
    expect((await copy.file('word/document.xml')!.async('string')).match(/\u200b/g)).toHaveLength(1100);
    session.destroy();
  });
  it('marks the merged restart and adjacent cell but never vertical or legacy horizontal continuations', async () => {
    const { session, lines } = await setup('<w:tbl><w:tr>' +
      '<w:tc><w:tcPr><w:vMerge w:val="restart"/><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc>' +
      '<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>' +
      '<w:tc><w:tcPr><w:hMerge w:val="continue"/></w:tcPr><w:p/></w:tc>' +
      '<w:tc><w:p/></w:tc></w:tr></w:tbl>');
    await lines();
    const copy = await JSZip.loadAsync(vi.mocked(loadOfficeLayout).mock.calls[0][1]);
    const xml = await copy.file('word/document.xml')!.async('string');
    expect(xml.match(/\u200b/g)).toHaveLength(2);
    const cells = new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('urn:word', 'tc');
    expect(Array.from(cells).map(cell => cell.textContent)).toEqual(['\u200b', '', '', '\u200b']);
    session.destroy();
  });
  it('does no ZIP or render work for a pre-cancelled request', async () => {
    const { session, lines } = await setup();
    const controller = new AbortController(); controller.abort();
    expect(await lines(controller.signal)).toEqual([]);
    expect(loadOfficeLayout).not.toHaveBeenCalled();
    session.destroy();
  });
  it('releases a renderer which finishes loading after the document was closed', async () => {
    const { session, lines, destroy } = await setup();
    let finish!: (layout: Awaited<ReturnType<typeof loadOfficeLayout>>) => void;
    vi.mocked(loadOfficeLayout).mockImplementationOnce(() => new Promise(resolve => { finish = resolve; }));
    const pending = lines();
    await vi.waitFor(() => expect(loadOfficeLayout).toHaveBeenCalledOnce());
    session.destroy();
    finish({ ...paper, aspectRatio: () => .5, render: async () => {}, destroy });
    expect(await pending).toEqual([]);
    expect(destroy).toHaveBeenCalledOnce();
  });
  it('serializes probes and frees the cancelled render canvas before the next request', async () => {
    const { session, lines, destroy } = await setup();
    let finish!: () => void;
    let firstCanvas!: HTMLCanvasElement;
    const render = vi.fn(async (canvas: HTMLCanvasElement) => {
      canvas.width = 10; canvas.height = 20;
      if (render.mock.calls.length === 1) {
        firstCanvas = canvas;
        await new Promise<void>(resolve => { finish = resolve; });
      }
    });
    vi.mocked(loadOfficeLayout).mockResolvedValueOnce({ ...paper, aspectRatio: () => .5, render, destroy, textRuns: () => [marker] });
    const controller = new AbortController();
    const first = lines(controller.signal);
    await vi.waitFor(() => expect(render).toHaveBeenCalledOnce());
    controller.abort();
    const second = lines();
    expect(render).toHaveBeenCalledOnce();
    finish();
    expect(await first).toEqual([]);
    expect(await second).toHaveLength(1);
    expect(firstCanvas.width).toBe(0);
    expect(firstCanvas.height).toBe(0);
    expect(render).toHaveBeenCalledTimes(2);
    expect(loadOfficeLayout).toHaveBeenCalledOnce();
    session.destroy();
  });
  it('drops the idle probe and recreates it for a later page without changing the source', async () => {
    const { session, lines, destroy, bytes } = await setup();
    const before = bytes.slice();
    const schedule = globalThis.setTimeout;
    const timer = vi.spyOn(globalThis, 'setTimeout').mockImplementation(((fn: () => void, ms: number) =>
      schedule(fn, ms === 15_000 ? 1 : ms)) as typeof setTimeout);
    try {
      expect(await lines()).toHaveLength(1);
      await vi.waitFor(() => expect(destroy).toHaveBeenCalledOnce());
      expect(await lines()).toHaveLength(1);
      expect(loadOfficeLayout).toHaveBeenCalledTimes(2);
      expect(bytes).toEqual(before);
    } finally { timer.mockRestore(); session.destroy(); }
  });
  it('rejects excessive render dimensions before opening a copy', async () => {
    const { session } = await setup();
    const original = document.createElement('canvas');
    expect(await session.lines(paper, 0, 100_000, 2, original, new AbortController().signal)).toEqual([]);
    expect(loadOfficeLayout).not.toHaveBeenCalled();
    session.destroy();
  });
  it('keeps an archive cap and rejects oversized expanded packages before decompression', async () => {
    const { session, lines } = await setup();
    vi.spyOn(JSZip, 'loadAsync').mockResolvedValueOnce({ files: {
      bomb: { _data: { uncompressedSize: docxInsertionLimits.expanded + 1 } },
    } } as unknown as JSZip);
    expect(await lines()).toEqual([]);
    expect(loadOfficeLayout).not.toHaveBeenCalled();
    session.destroy();
    const large = createDocxInsertionSession({ byteLength: docxInsertionLimits.archive + 1 } as Uint8Array);
    expect(await large.lines(paper, 0, 10, 1, document.createElement('canvas'), new AbortController().signal)).toEqual([]);
    large.destroy();
    expect(JSZip.loadAsync).toHaveBeenCalledOnce();
  });
});
