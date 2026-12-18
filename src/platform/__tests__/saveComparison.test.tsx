import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it, vi } from 'vitest';
import { SaveComparisonPanel, useSaveComparison } from '../../components/SaveComparison';
import { openDocumentFromBytes } from '../../formats';
import { serializeDocx } from '../../formats/docx';
import { serializeHwpx } from '../../formats/hwpx';
import { serializeXlsx } from '../../formats/spreadsheet';
import { serializePptx } from '../../formats/pptx';
import { compareSaveBytes, highlightChange, MAX_COMPARE_BYTES, type FileSnapshot } from '../saveComparison';

function file(content: string, format: FileSnapshot['format'] = 'text'): FileSnapshot {
  return { name: 'before.' + format, format, bytes: new TextEncoder().encode(content) };
}

describe('read-only comparison', () => {
  it.each(['text', 'markdown', 'json', 'code', 'yaml'] as const)('compares %s by line and preserves the inputs', async format => {
    const a = file('a\nb', format);
    const b = file('a\nc', format);
    expect(await compareSaveBytes(a, b)).toMatchObject({ state: 'compared', count: 1, changes: [{ before: 'b', after: 'c' }] });
    expect(a).toEqual(file('a\nb', format));
    expect(b).toEqual(file('a\nc', format));
  });
  it('bounds the UI and keeps changes beyond the first 120 characters, including emoji', async () => {
    const head = 'a'.repeat(200);
    const [a, b] = highlightChange({ location: '', before: head + '😇!', after: head + '😎!' });
    expect([a.delta, b.delta]).toEqual(['😇', '😎']);
    const many = await compareSaveBytes(file('a\n'.repeat(200)), file('b\n'.repeat(200)));
    expect(many.state === 'compared' && many.changes.length).toBe(80);
  });
  it.each(['docx', 'hwpx'] as const)('reopens real %s packages', async format => {
    const encode = format === 'docx' ? serializeDocx : serializeHwpx;
    const rich = async (text: string) => ({ name: 'x.' + format, format, bytes: await encode('<p>' + text + '</p>') });
    expect(await compareSaveBytes(await rich('원고'), await rich('수정'))).toMatchObject({
      state: 'compared', changes: [{ before: '원고', after: '수정' }],
    });
  });
  it('addresses CSV and XLSX cells', async () => {
    expect(await compareSaveBytes(file('a,b', 'csv'), file('a,c', 'csv'))).toMatchObject({ changes: [{ location: expect.stringContaining('!B1') }] });
    const book = async (raw: string): Promise<FileSnapshot> => ({
      name: 'x.xlsx', format: 'xlsx', bytes: await serializeXlsx({ activeSheetIndex: 0,
        sheets: [{ id: '1', name: 'Data', rowCount: 2, colCount: 2, cells: { '1:1': { raw } } }] }),
    });
    expect(await compareSaveBytes(await book('=1+1'), await book('=1+2'))).toMatchObject({
      changes: [{ location: 'Data!B2', before: '=1+1', after: '=1+2' }],
    });
  });
  it('compares PPTX speaker notes', async () => {
    const slide = async (notes: string): Promise<FileSnapshot> => ({
      name: 'x.pptx', format: 'pptx', bytes: await serializePptx({ aspectRatio: '16:9', activeSlideIndex: 0,
        slides: [{ id: '1', background: '#ffffff', elements: [], notes }] }),
    });
    expect(await compareSaveBytes(await slide('first'), await slide('second'))).toMatchObject({ changes: [{ before: 'first', after: 'second' }] });
  });
  it('keeps PDF text aligned when an earlier stream offset changes', async () => {
    const pdf = async (text: string): Promise<FileSnapshot> => {
      const doc = await PDFDocument.create();
      const page = doc.addPage();
      page.drawText(text, { x: 10, y: 700 });
      page.drawText('stable', { x: 10, y: 500 });
      return { format: 'pdf', name: 'a.pdf', bytes: await doc.save() };
    };
    expect(await compareSaveBytes(await pdf('old'), await pdf('longer'))).toMatchObject({
      count: 1, changes: [{ before: 'old', after: 'longer' }],
    });
  });
  it('compares PDF page count', async () => {
    const doc = await PDFDocument.create();
    doc.addPage();
    const first: FileSnapshot = { format: 'pdf', name: 'a.pdf', bytes: await doc.save() };
    doc.addPage();
    expect(await compareSaveBytes(first, { ...first, bytes: await doc.save() })).toMatchObject({ changes: [{ before: '1', after: '2' }] });
  });
  it('distinguishes missing, identical, unparseable, unsupported and large files', async () => {
    const a = file('');
    expect(await compareSaveBytes(undefined, a)).toEqual({ state: 'missing' });
    expect(await compareSaveBytes(a, a)).toEqual({ state: 'identical' });
    expect(await compareSaveBytes(file('a', 'docx'), file('b', 'docx'))).toEqual({ state: 'failed' });
    expect(await compareSaveBytes(a, file('b', 'docx'))).toEqual({ state: 'unsupported' });
    expect(await compareSaveBytes(a, { ...a, bytes: new Uint8Array(MAX_COMPARE_BYTES + 1) })).toEqual({ state: 'limit' });
  });
});

it('renders actual byte differences, ignores superseded results and preserves the original after exporting a copy', async () => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
  const host = document.createElement('div');
  const root = createRoot(host);
  const docs = [await openDocumentFromBytes('a.txt', file('abc').bytes)];
  let hook!: ReturnType<typeof useSaveComparison>;
  function Host() {
    hook = useSaveComparison(docs);
    return <SaveComparisonPanel comparison={hook.comparison} onDismiss={hook.dismissComparison} />;
  }
  try {
    await act(async () => root.render(<Host />));
    hook.rememberSource(docs[0], file('abc').bytes);
    await act(async () => {
      hook.compareSaved(docs[0], 'copy', 'text', file('xyz').bytes, false);
      hook.compareSaved(docs[0], 'saved', 'text', file('adc').bytes, true);
      await new Promise(resolve => setTimeout(resolve, 10));
    });
    expect([...host.querySelectorAll('mark')].map(el => el.textContent)).toEqual(['b', 'd']);
    await act(async () => {
      hook.compareSaved(docs[0], 'next', 'text', file('aec').bytes, true);
      await new Promise(resolve => setTimeout(resolve, 10));
    });
    expect([...host.querySelectorAll('mark')].map(el => el.textContent)).toEqual(['d', 'e']);
    await act(async () => host.querySelector('button')!.click());
    expect(host.textContent).toBe('');
  } finally {
    await act(async () => root.unmount());
    vi.unstubAllGlobals();
  }
});
