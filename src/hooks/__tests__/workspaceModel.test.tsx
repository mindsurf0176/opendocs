import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import type { OpenDocument } from '../../types/document';
import { useWorkspace } from '../useWorkspace';
import { readWorkspaceDoc, saveWorkspaceDoc, type RecentDoc } from '../../platform/storage';
import { recoverDocument } from '../../platform/recovery';
import { applyPosition } from '../useWorkspaceTabs';

vi.mock('../../platform/storage', () => ({
  listWorkspaceDocs: async () => [], saveWorkspaceDoc: vi.fn(), readWorkspaceDoc: vi.fn(),
}));
vi.mock('../../formats', async () => ({
  ...await vi.importActual<typeof import('../../formats')>('../../formats'),
  serializeDocumentToBytes: vi.fn(async () => { throw Error('overflow'); }),
}));

const saving = { current: false };
let workspace: ReturnType<typeof useWorkspace>;
function Host({ doc }: { doc: OpenDocument }) {
  workspace = useWorkspace([doc], doc.id, saving);
  return null;
}
const rootFor = async (doc: OpenDocument, source: Uint8Array) => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
  const root = createRoot(document.createElement('div'));
  const clean = { ...doc, dirty: false };
  await act(async () => root.render(<Host doc={clean} />));
  await act(async () => {
    await workspace.record(clean, { id: doc.id, name: doc.name, format: doc.format,
      updatedAt: 1, bytes: source, fileSize: source.length }, 'open');
  });
  await act(async () => root.render(<Host doc={doc} />));
  return root;
};
afterEach(() => { vi.clearAllMocks(); vi.unstubAllGlobals(); });

it('keeps source and a non-exportable form independently without copying path or handle', async () => {
  const source = new Uint8Array([80, 75, 3, 4]);
  const doc: OpenDocument = {
    id: 'doc-form', name: 'form.docx', format: 'docx', dirty: true, updatedAt: 2, fileSize: source.length,
    nativePath: 'local', nativeHandle: {}, payload: { kind: 'rich', data: {
      html: '<p>overflow</p>', formMode: true, originalBytes: source, originalFormat: 'docx', warnings: [],
    } },
  };
  const root = await rootFor(doc, source);
  await act(async () => { expect(await workspace.flush(doc)).toBe(true); });
  const [row, version] = vi.mocked(saveWorkspaceDoc).mock.calls[1];
  expect(version).toBe(1);
  expect(row).toMatchObject({ source, bytes: source, edits: doc.payload, draft: true });
  expect(row).not.toHaveProperty('nativePath');
  expect(row).not.toHaveProperty('nativeHandle');
  await act(async () => root.unmount());
});

it('reopens a legacy spreadsheet edit from the original ODS without exporting XLSX', async () => {
  const source = await new JSZip().file('content.xml', `<office:document-content
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
    <office:body><office:spreadsheet><table:table table:name="Sheet1">
      <table:table-row><table:table-cell office:value-type="string"><text:p>orig</text:p></table:table-cell></table:table-row>
    </table:table></office:spreadsheet></office:body></office:document-content>`).generateAsync({ type: 'uint8array' });
  const doc: OpenDocument = {
    id: 'doc-sheet', name: 'sheet.ods', format: 'xls', dirty: true, updatedAt: 2, fileSize: source.length,
    payload: { kind: 'spreadsheet', data: { activeSheetIndex: 0, sheets: [
      { id: '1', name: 'Sheet1', rowCount: 10, colCount: 10, cells: { '0:0': { raw: 'changed' } } },
    ] } },
  };
  const root = await rootFor(doc, source);
  const [row] = vi.mocked(saveWorkspaceDoc).mock.calls[1];
  const item: RecentDoc = { ...row, version: 2, versions: [] };
  vi.mocked(readWorkspaceDoc).mockResolvedValue({ ...row, version: 2 });
  const result = await recoverDocument(item);
  expect(result.source).toEqual(source);
  expect(result.doc.payload).toEqual(doc.payload);
  expect(result.doc.dirty).toBe(true);
  applyPosition(result.doc, { sheet: 100 });
  expect(result.doc.payload).toEqual(doc.payload);
  await expect(recoverDocument({ ...item, version: 3 })).rejects.toThrow();
  vi.mocked(readWorkspaceDoc).mockResolvedValue({ ...row, edits: { kind: 'text', data: { content: 'x', language: 'text' } } });
  await expect(recoverDocument(item)).rejects.toThrow();
  await act(async () => root.unmount());
});
