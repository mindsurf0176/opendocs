import { createRequire } from 'node:module';
import { resolve } from 'node:path';

// A near-overflow fixture needs the same glyph widths on every test host.
export const layoutFont = 'OpenDocs Test Carlito';

export function registerLayoutFont() {
  const require = createRequire(import.meta.url);
  const { GlobalFonts } = createRequire(require.resolve('pdfjs-dist/package.json'))('@napi-rs/canvas');
  const key = GlobalFonts.registerFromPath(resolve('src/assets/fonts/Carlito-Regular.ttf'), layoutFont);
  if (!key) throw Error('Cannot register the bundled layout test font');
  return () => { GlobalFonts.remove(key); };
}
