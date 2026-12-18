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

declare module 'tesseract.js-core/tesseract-core-lstm.js' {
  interface PageReader {
    Init(path: string, languages: string, engine: number): number;
    SetPageSegMode(mode: number): void;
    SetVariable?(name: string, value: string): boolean;
    SetImageFile(): number;
    Recognize(monitor: null): number;
    GetTSVText(page: number): string;
    End(): void;
  }
  export default function createCore(options: { wasmBinary: ArrayBuffer }): Promise<{
    FS: { mkdir(path: string): void; writeFile(path: string, data: Uint8Array): void };
    TessBaseAPI: new () => PageReader;
    destroy(reader: PageReader): void;
  }>;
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

