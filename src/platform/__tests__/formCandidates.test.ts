import { afterEach, describe, expect, it } from 'vitest';
import { PDFDocument } from 'pdf-lib';
import { Editor, Extension } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import Table from '@tiptap/extension-table';
import TableRow from '@tiptap/extension-table-row';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import {
  candidateFields,
  classifyFormFieldGroup,
  pdfAcroFormCandidates,
  spreadsheetFormCandidates,
} from '../formCandidates';
import {
  clearSmartFormProfile,
  loadSmartFormProfile,
  saveSmartFormProfile,
} from '../smartFormProfile';
import { fillGroupedFields } from '../../editors/SmartFields';
import type { NativeRich } from '../../formats/nativeRich';
import type { WorkbookModel } from '../../types/document';

function createMemoryStorage() {
  const store = new Map<string, string>();
  Object.defineProperty(globalThis, 'localStorage', {
    configurable: true,
    value: {
      getItem: (k: string) => store.get(k) ?? null,
      setItem: (k: string, v: string) => { store.set(k, v); },
      removeItem: (k: string) => { store.delete(k); },
      clear: () => { store.clear(); },
    },
  });
}

afterEach(() => {
  clearSmartFormProfile();
});

describe('smart form candidates, canonical groups, profile, and atomic batch fill', () => {
  it('maps Korean and English synonym labels into canonical groups while ignoring signature fields', () => {
    expect(classifyFormFieldGroup('신청인 성명')).toBe('name');
    expect(classifyFormFieldGroup('Full Name')).toBe('name');
    expect(classifyFormFieldGroup('휴대전화번호')).toBe('phone');
    expect(classifyFormFieldGroup('Mobile')).toBe('phone');
    expect(classifyFormFieldGroup('전자우편(Email)')).toBe('email');
    expect(classifyFormFieldGroup('거주지 주소')).toBe('address');
    expect(classifyFormFieldGroup('서명 (인)')).toBeUndefined();
  });

  it('detects table blanks, inline labels, and placeholder fields and fills grouped values in one undo step', () => {
    const native: NativeRich = {
      baseRevision: 'rev-1',
      revision: 'rev-1',
      projection: '',
      commands: [],
      paragraphs: [
        { id: 'p-1', part: 'word/document.xml', path: [0], layoutKey: '0/0/0/0', text: '신청인 성명', cell: { row: 0, col: 0 } },
        { id: 'p-2', part: 'word/document.xml', path: [1], layoutKey: '0/0/1/0', text: '', cell: { row: 0, col: 1 } },
        { id: 'p-3', part: 'word/document.xml', path: [2], text: '연락처: ' },
        { id: 'p-4', part: 'word/document.xml', path: [3], text: '이메일: [입력]' },
        { id: 'p-5', part: 'word/document.xml', path: [4], text: '대표자: ' },
        { id: 'p-6', part: 'word/document.xml', path: [5], layoutKey: '0/1/0/0', text: '서명', cell: { row: 1, col: 0 } },
        { id: 'p-7', part: 'word/document.xml', path: [6], layoutKey: '0/1/1/0', text: '', cell: { row: 1, col: 1 } },
      ],
    };

    const fields = candidateFields(native);
    expect(fields.find((f) => f.sourceId === 'p-2')?.canonicalGroup).toBe('name');
    expect(fields.find((f) => f.sourceId === 'p-3')?.canonicalGroup).toBe('phone');
    expect(fields.find((f) => f.sourceId === 'p-4')?.canonicalGroup).toBe('email');
    expect(fields.find((f) => f.sourceId === 'p-5')?.canonicalGroup).toBe('name');
    expect(fields.find((f) => f.sourceId === 'p-7')?.signature).toBe(true);

    const SourceExt = Extension.create({
      name: 'sourceBinding',
      addGlobalAttributes() {
        return [{
          types: ['paragraph'],
          attributes: {
            sourceId: { default: null, parseHTML: (el: HTMLElement) => el.getAttribute('data-source') },
          },
        }];
      },
    });
    const editor = new Editor({
      extensions: [StarterKit, Table, TableRow, TableCell, TableHeader, SourceExt],
      content: [
        '<table><tr><td><p data-source="p-1">신청인 성명</p></td><td><p data-source="p-2"></p></td></tr>',
        '<tr><td><p data-source="p-6">서명</p></td><td><p data-source="p-7"></p></td></tr></table>',
        '<p data-source="p-3">연락처: </p>',
        '<p data-source="p-4">이메일: [입력]</p>',
        '<p data-source="p-5">대표자: </p>',
      ].join(''),
    });

    try {
      const filledCount = fillGroupedFields(editor, native, {
        name: '홍길동',
        phone: '010-1234-5678',
        email: 'hong@example.com',
      });
      expect(filledCount).toBe(4);
      const htmlAfterFill = editor.getHTML();
      expect(htmlAfterFill).toContain('홍길동');
      expect(htmlAfterFill).toContain('연락처: 010-1234-5678');
      expect(htmlAfterFill).toContain('이메일: hong@example.com');
      expect(htmlAfterFill).toContain('대표자: 홍길동');

      // Single undo restores all filled fields cleanly
      expect(editor.commands.undo()).toBe(true);
      const htmlAfterUndo = editor.getHTML();
      expect(htmlAfterUndo).not.toContain('홍길동');
      expect(htmlAfterUndo).not.toContain('010-1234-5678');
    } finally {
      editor.destroy();
    }
  });

  it('extracts spreadsheet and PDF AcroForm candidates and keeps sensitive fields out of saved profile', async () => {
    createMemoryStorage();
    saveSmartFormProfile({
      name: '김영희',
      phone: '010-2222-3333',
      idNumber: '900101-1234567',
      bank: '110-123-456789',
    });
    const profile = loadSmartFormProfile();
    expect(profile).toEqual({ name: '김영희', phone: '010-2222-3333' });
    expect((profile as Record<string, string>).idNumber).toBeUndefined();
    expect((profile as Record<string, string>).bank).toBeUndefined();

    const wb: WorkbookModel = {
      activeSheetIndex: 0,
      sheets: [{
        id: 's1',
        name: '신청서',
        rowCount: 10,
        colCount: 5,
        cells: {
          '0:0': { raw: '성명' },
          '1:0': { raw: '이메일' },
          '2:0': { raw: '작성 완료' },
          '2:1': { raw: '예' },
        },
      }],
    };
    const sheetFields = spreadsheetFormCandidates(wb);
    expect(sheetFields).toHaveLength(2);
    expect(sheetFields[0]).toMatchObject({ group: 'name', cell: 'B1', sheet: 1 });
    expect(sheetFields[1]).toMatchObject({ group: 'email', cell: 'B2', sheet: 1 });

    const pdf = await PDFDocument.create();
    const p1 = pdf.addPage();
    pdf.addPage();
    const p2 = pdf.getPage(1);
    const form = pdf.getForm();
    form.createTextField('Applicant Name').addToPage(p1);
    form.createTextField('Phone Number').addToPage(p2);
    const acro = await pdfAcroFormCandidates(await pdf.save());
    expect(acro).toHaveLength(2);
    expect(acro[0]).toMatchObject({ group: 'name', page: 1, kind: 'pdf-field' });
    expect(acro[1]).toMatchObject({ group: 'phone', page: 2, kind: 'pdf-field' });
  });
});
