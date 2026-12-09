import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';

export default defineConfig({
  plugins: [react(), tailwindcss()],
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
