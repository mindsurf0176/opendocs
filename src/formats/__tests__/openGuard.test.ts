import JSZip from 'jszip';
import CFB from 'cfb';
import { expect, it } from 'vitest';
import { openDocumentFromBytes } from '../index';
import { serializeXlsx } from '../spreadsheet';

async function open(format: string, parts: Record<string, string>) {
  const zip = new JSZip();
  for (const [name, value] of Object.entries(parts)) zip.file(name, value);
  return openDocumentFromBytes('sample.' + format, await zip.generateAsync({type:'uint8array'}));
}

it.each(['docx','hwpx','pptx','xlsx','hwp'])('explains empty and truncated %s files', async format => {
  await expect(openDocumentFromBytes('x.' + format, new Uint8Array())).rejects.toThrow('비어');
  await expect(openDocumentFromBytes('x.' + format, Uint8Array.of(80,75,3,4))).rejects.toThrow(/[가-힣]/);
});

it('rejects broken XML and missing bodies while accepting an empty Word body', async () => {
  for (const body of ['<document/>','<document><body>', '<other><body/></other>'])
    await expect(open('docx', {'word/document.xml':body})).rejects.toThrow(/본문|구조/);
  await expect(open('docx', {'word/document.xml':'<document><body/></document>'})).resolves.toMatchObject({format:'docx'});
});

it('rejects missing and truncated Hangul sections', async () => {
  await expect(open('hwpx', {'Contents/section0.xml':'<sec><p>'})).rejects.toThrow('section0');
  await expect(open('hwpx', {'Contents/section1.xml':'<sec><p/></sec>'})).rejects.toThrow('구역');
  const file = CFB.utils.cfb_new();
  const header = new Uint8Array(256);
  header.set(new TextEncoder().encode('HWP Document File'));
  CFB.utils.cfb_add(file, '/FileHeader',header);
  await expect(openDocumentFromBytes('x.hwp', new Uint8Array(CFB.write(file,{type:'array'})))).rejects.toThrow('본문');
});

it('does not invent a presentation, slide, or worksheet', async () => {
  await expect(open('pptx', {'ppt/presentation.xml':'<presentation/>'})).rejects.toThrow('슬라이드');
  await expect(open('pptx', {'ppt/slides/slide1.xml':'<sld/>'})).rejects.toThrow('presentation.xml');
  await expect(open('pptx', {'ppt/presentation.xml':'<presentation/>','ppt/slides/slide1.xml':'<sld/>'})).rejects.toThrow('slide1');
  await expect(open('ods', {'content.xml':'<document-content/>'})).rejects.toThrow('시트');
  await expect(open('xlsx', {'xl/workbook.xml':'<workbook/>'})).rejects.toThrow('워크시트');
});

it('accepts a real blank worksheet but refuses a missing sheet part', async () => {
  const bytes = await serializeXlsx({activeSheetIndex:0, sheets:[{name:'Blank',id:'1',cells:{},rowCount:1,colCount:1}]});
  await expect(openDocumentFromBytes('x.xlsx',bytes)).resolves.toMatchObject({format:'xlsx'});
  const zip = await JSZip.loadAsync(bytes);
  zip.file('xl/worksheets/sheet1.xml','<worksheet/>');
  await expect(openDocumentFromBytes('x.xlsx',await zip.generateAsync({type:'uint8array'}))).rejects.toThrow();
  zip.remove('xl/worksheets/sheet1.xml');
  await expect(openDocumentFromBytes('x.xlsx',await zip.generateAsync({type:'uint8array'}))).rejects.toThrow('워크시트');
});

it('rejects a partial workbook even when one sheet is readable', async () => {
  const bytes = await serializeXlsx({activeSheetIndex:0, sheets:['First','Second'].map(name => ({
    name,id:name,cells:{'0:0':{raw:name}},rowCount:1,colCount:1,
  }))});
  const zip = await JSZip.loadAsync(bytes);
  zip.remove('xl/worksheets/sheet2.xml');
  await expect(openDocumentFromBytes('x.xlsx',await zip.generateAsync({type:'uint8array'}))).rejects.toThrow('Second');
});
