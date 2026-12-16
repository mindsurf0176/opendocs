// PDF.js appends fixed resource names to these local directories. A Node
// reader takes a filesystem path, the browser and Tauri take absolute URLs.
export function pdfResources(base?: string) {
  const root = base ?? new URL(
    import.meta.env.DEV ? './node_modules/pdfjs-dist/' : './pdfjs/',
    document.baseURI,
  ).href;
  return {
    standardFontDataUrl: root + 'standard_fonts/',
    cMapUrl: root + 'cmaps/',
    cMapPacked: true,
    isEvalSupported: false,
  };
}
