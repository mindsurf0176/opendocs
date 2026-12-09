import type { DocumentFormat, TextDocumentModel } from '../types/document';
import { getExtension } from './registry';

const EXT_TO_LANG: Record<string, string> = {
  md: 'markdown',
  markdown: 'markdown',
  mdx: 'markdown',
  json: 'json',
  jsonc: 'json',
  yaml: 'yaml',
  yml: 'yaml',
  js: 'javascript',
  mjs: 'javascript',
  cjs: 'javascript',
  jsx: 'jsx',
  ts: 'typescript',
  tsx: 'tsx',
  py: 'python',
  html: 'html',
  htm: 'html',
  css: 'css',
  scss: 'css',
  xml: 'xml',
  svg: 'xml',
  txt: 'text',
  log: 'text',
};

export function detectTextLanguage(filename: string, format: DocumentFormat): string {
  const ext = getExtension(filename);
  if (ext && EXT_TO_LANG[ext]) return EXT_TO_LANG[ext];
  if (format === 'markdown') return 'markdown';
  if (format === 'json') return 'json';
  if (format === 'yaml') return 'yaml';
  return 'text';
}

export function parseTextDocument(
  filename: string,
  bytes: Uint8Array,
  format: DocumentFormat,
): TextDocumentModel {
  const decoder = new TextDecoder('utf-8', { fatal: false });
  const content = decoder.decode(bytes);
  return {
    content,
    language: detectTextLanguage(filename, format),
  };
}

export function serializeTextDocument(model: TextDocumentModel): Uint8Array {
  return new TextEncoder().encode(model.content);
}
