import { readdirSync, readFileSync } from 'node:fs';
import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';

export default defineConfig({
  plugins: [
    react(),
    tailwindcss(),
    {
      name: 'opendocs-print-notices',
      apply: 'build',
      generateBundle() {
        this.emitFile({
          type: 'asset',
          fileName: 'licenses/tesseract.txt',
          source: 'Tesseract.js Core and trained language data (kor, eng)\n' +
            readFileSync(new URL('./LICENSE', import.meta.resolve('tesseract.js-core')), 'utf8'),
        });
        // PDF.js looks up individual character maps and font programs by
        // filename. Ship those exact names, including the upstream notices.
        const pdfPackage = import.meta.resolve('pdfjs-dist/package.json');
        for (const dir of ['cmaps', 'standard_fonts']) {
          const root = new URL(`./${dir}/`, pdfPackage);
          for (const name of readdirSync(root)) {
            if (!/^(LICENSE|.*\.(bcmap|pfb|ttf)$)/.test(name)) continue;
            this.emitFile({ type: 'asset', fileName: `pdfjs/${dir}/${name}`, source: readFileSync(new URL(name, root)) });
          }
        }
        this.emitFile({
          type: 'asset',
          fileName: 'licenses/noto-sans-kr.txt',
          source: readFileSync(new URL('./src/assets/fonts/NotoSansKR-OFL.txt', import.meta.url), 'utf8'),
        });
        this.emitFile({
          type: 'asset',
          fileName: 'licenses/nanum-myeongjo.txt',
          source: readFileSync(new URL('./src/assets/fonts/NanumMyeongjo-OFL.txt', import.meta.url), 'utf8'),
        });
        for (const name of ['Carlito', 'Caladea']) {
          this.emitFile({
            type: 'asset',
            fileName: `licenses/${name.toLowerCase()}.txt`,
            source: readFileSync(new URL(`./src/assets/fonts/${name}-OFL.txt`, import.meta.url), 'utf8'),
          });
        }
        for (const [specifier, filename] of [
          ['@silurus/ooxml', 'silurus-ooxml'],
          ['@silurus/ooxml-opendocument/ods', 'silurus-ooxml-opendocument'],
        ]) {
          const entry = import.meta.resolve(specifier);
          const notice = (name: string) => readFileSync(new URL(`../${name}`, entry), 'utf8');
          this.emitFile({
            type: 'asset',
            fileName: `licenses/${filename}.txt`,
            source: `${notice('LICENSE')}\n${notice('THIRD_PARTY_NOTICES.md')}`,
          });
        }
      },
    },
  ],
  optimizeDeps: {
    exclude: ['@rhwp/core', '@silurus/ooxml', '@silurus/ooxml-opendocument'],
  },
  clearScreen: false,
  server: {
    port: 1420,
    strictPort: false,
  },
  build: {
    target: 'es2022',
    // Keep the home screen independent of editors. Forcing unrelated vendor
    // modules into one chunk makes shared helpers preload the whole engine.
  },
});
