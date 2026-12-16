import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { verifyPackage } from '../verifyPackage';

const part = { kind: 'part' as const, path: 'word/document.xml' };
async function doc(content: string, mutate?: (zip: JSZip) => void) {
  const zip = new JSZip();
  zip.file(part.path, '<doc><pPr><sz v="9"/></pPr><t>' + content + '</t><sectPr><pageMar left="10"/></sectPr></doc>');
  zip.file('word/header1.xml', '<header/>');
  zip.file('word/media/1.png', Uint8Array.of(7, 1, 4));
  mutate?.(zip);
  return zip.generateAsync({ type: 'uint8array' });
}
it('allows text edits but rejects images, header changes, added parts and changed print settings', async () => {
  const original = await doc('first');
  const verify = async (mutate?: (zip: JSZip) => void) =>
    verifyPackage(original, await doc('second', mutate), part, new AbortController().signal);
  await expect(verify()).resolves.toBeUndefined();
  for (const mutate of [
    (zip: JSZip) => zip.file('word/media/1.png', Uint8Array.of(7, 1, 5)),
    (zip: JSZip) => zip.file('word/header1.xml', '<changed/>'),
    (zip: JSZip) => zip.file('word/new.xml', '<new/>'),
    (zip: JSZip) => zip.remove('word/header1.xml'),
    (zip: JSZip) => zip.file(part.path, '<doc><pPr><sz v="9"/></pPr><t>second</t><sectPr><pageMar left="11"/></sectPr></doc>'),
  ]) await expect(verify(mutate)).rejects.toThrow('구성 요소');
});

it('keeps other cells and formulas intact and permits recalculated values', async () => {
  async function book(value: string, formula = 'A1+1', cache = 2, style = 3) {
    const zip = new JSZip();
    zip.file('xl/workbook.xml', '<workbook xmlns:r="urn:r"><sheets><sheet name="Form" r:id="rId1"/></sheets></workbook>');
    zip.file('xl/_rels/workbook.xml.rels', '<Relationships><Relationship Id="rId1" Target="worksheets/custom.xml"/></Relationships>');
    zip.file('xl/worksheets/custom.xml', '<worksheet><row><c r="A1" s="' + style + '"><v>' + value +
      '</v></c><c r="A2"><f>' + formula + '</f><v>' + cache + '</v></c></row></worksheet>');
    return zip.generateAsync({ type: 'uint8array' });
  }
  const first = await book('1');
  const verify = async (bytes: Uint8Array) => verifyPackage(first, bytes,
    { kind: 'sheet', name: 'Form', cell: 'A1' }, new AbortController().signal);
  await expect(verify(await book('2', 'A1+1', 3))).resolves.toBeUndefined();
  await expect(verify(await book('2', 'A1+9', 11))).rejects.toThrow('구성 요소');
  await expect(verify(await book('2', 'A1+1', 3, 5))).rejects.toThrow('구성 요소');
});
