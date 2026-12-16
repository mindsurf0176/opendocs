/// <reference types="vite/client" />

interface ImportMetaEnv {
  readonly VITE_OPENDOCS_EDITION?: string;
}

interface ImportMeta {
  readonly env: ImportMetaEnv;
}

declare module '@rhwp/core/rhwp_bg.wasm?url' {
  const src: string;
  export default src;
}

declare module 'jsdom' {
  export class JSDOM {
    constructor(html?: string, options?: { pretendToBeVisual?: boolean });
    window: {
      DOMParser: typeof DOMParser;
      XMLSerializer: typeof XMLSerializer;
      Node: typeof Node;
      Element: typeof Element;
      HTMLElement: typeof HTMLElement;
      document: Document;
    };
  }
}

