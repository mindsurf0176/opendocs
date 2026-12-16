/**
 * Ensures DOMParser and Node constants exist in Node.js CLI / MCP environments
 * so the exact same browser format engines (DOCX, HWPX, PPTX) run with zero duplication.
 */
let initialized = false;

export async function ensureNodeDom(): Promise<void> {
  if (initialized || typeof globalThis.DOMParser !== 'undefined') {
    initialized = true;
    return;
  }
  const { JSDOM } = await import('jsdom');
  // PDF.js schedules display rendering through window.requestAnimationFrame.
  const dom = new JSDOM('<!doctype html><html><body></body></html>', { pretendToBeVisual: true });
  const g = globalThis as Record<string, unknown>;
  g.window = dom.window;
  g.document = dom.window.document;
  g.DOMParser = dom.window.DOMParser;
  g.XMLSerializer = dom.window.XMLSerializer;
  g.Node = dom.window.Node;
  g.NodeFilter =
    (dom.window as unknown as { NodeFilter?: typeof NodeFilter }).NodeFilter ??
    ({ SHOW_TEXT: 4, FILTER_ACCEPT: 1, FILTER_REJECT: 2, FILTER_SKIP: 3 } as unknown as typeof NodeFilter);
  g.Element = dom.window.Element;
  g.HTMLElement = dom.window.HTMLElement;
  initialized = true;
}
