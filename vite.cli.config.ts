import { defineConfig } from 'vite';
import { builtinModules } from 'node:module';

export default defineConfig({
  build: {
    outDir: 'dist-cli',
    emptyOutDir: true,
    ssr: true,
    target: 'node20',
    lib: {
      entry: 'src/cli/index.ts',
      formats: ['es'],
      fileName: () => 'opendocs.mjs',
    },
    rollupOptions: {
      external: [
        ...builtinModules,
        ...builtinModules.map((m) => `node:${m}`),
        'jsdom',
        '@rhwp/core',
        '@silurus/ooxml/node',
        'exceljs',
        'docx',
        'pptxgenjs',
        'pdf-lib',
        '@pdf-lib/fontkit',
        'pdfjs-dist',
        'pdfjs-dist/legacy/build/pdf.mjs',
        'jszip',
        'cfb',
        'pako',
        'marked',
      ],
      output: {
        entryFileNames: 'opendocs.mjs',
        banner: '#!/usr/bin/env node',
      },
    },
  },
});
