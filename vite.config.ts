import { readFileSync } from 'node:fs';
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
          fileName: 'licenses/noto-sans-kr.txt',
          source: readFileSync(new URL('./src/assets/fonts/NotoSansKR-OFL.txt', import.meta.url), 'utf8'),
        });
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
    rollupOptions: {
      output: {
        manualChunks: {
          'editor-tiptap': [
            '@tiptap/react',
            '@tiptap/starter-kit',
            '@tiptap/extension-table',
            '@tiptap/extension-image',
          ],
          'editor-code': ['@uiw/react-codemirror', '@codemirror/view'],
          'engine-pdf': ['pdf-lib', 'pdfjs-dist'],
          'engine-office': ['jszip', 'docx', 'exceljs', 'pptxgenjs', 'cfb', 'pako'],
        },
      },
    },
  },
});
