// @vitest-environment node
import { readFileSync } from 'node:fs';
import { it, expect } from 'vitest';
import { degrees, PDFDocument, PDFName, PDFNumber, rgb } from 'pdf-lib';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { applyScan, scanScale, validateLines } from './pdfOcr';
import { parsePdf } from './pdf';
import { extractPdfPagesText } from '../agent/pdfNode';

const line = { text: 'Before', x: 0.15, y: 0.3, w: 0.35, h: 0.09 };
const font = readFileSync('src/assets/fonts/NotoSansKR-PrintText.woff');

it('filters a legacy overlapping OCR layer but retains another row and different text', async () => {
  const pdf = await PDFDocument.create();
  const page = pdf.addPage();
  page.drawText('Invoice 123', {x:47,y:608,size:12});
  page.drawText('Invoice 123', {x:48,y:607,size:12});
  page.drawText('Invoice 123', {x:47,y:589,size:12});
  page.drawText('Other', {x:47,y:608,size:12});
  const [result] = await extractPdfPagesText(await pdf.save());
  expect(result.text.match(/Invoice 123/g)).toHaveLength(2);
  expect(result.text).toContain('Other');
});

it('keeps real repetitions, skips existing text and adds only the missing part of a mixed row', async () => {
  const pdf = await PDFDocument.create();
  const page = pdf.addPage([400,400]);
  page.drawText('Invoice', {x:40,y:300,size:20});
  page.drawText('Invoice', {x:40,y:240,size:20});
  const lines = [
    {text:'Invoice',x:0.1,y:0.21,w:0.16,h:0.045},
    {text:'Invoice 325',x:0.1,y:0.36,w:0.27,h:0.045},
    {text:'Invoice',x:0.1,y:0.51,w:0.16,h:0.045},
  ];
  let bytes = await pdf.save();
  for (let pass = 0; pass < 2; pass++) {
    bytes = await applyScan(bytes,0,lines,lines.map(l=>l.text));
    const doc = await getDocument({data:bytes.slice(),isEvalSupported:false}).promise;
    try {
      const items = (await (await doc.getPage(1)).getTextContent()).items;
      const text = items.map(i=>'str' in i ? i.str : '').join(' ');
      expect(text.match(/Invoice/g)).toHaveLength(3);
      expect(text.match(/325/g)).toHaveLength(1);
    } finally { await doc.destroy(); }
  }
});

it.each([0,90,180,270])('reopens the selected page with text in rotated crop coordinates at %i degrees',async angle=>{
  const pdf = await PDFDocument.create();
  pdf.addPage([320,480]);
  const page = pdf.addPage([320,480]);
  page.setCropBox(20,30,260,400);
  page.setRotation(degrees(angle));
  page.node.set(PDFName.of('UserUnit'),PDFNumber.of(2));
  page.drawRectangle({width:320,height:480,color:rgb(0.9,0.9,0.9)});
  const input = await pdf.save();
  const before = input.slice();
  const copy = await applyScan(input,1,[line,{...line,y:0.6,text:'Search'}],['교정','Search'],font);
  const again = await applyScan(copy,1,[{...line,text:'교정'},{...line,y:0.6,text:'Search'}],['교정','Search'],font);
  expect(Buffer.from(again).equals(Buffer.from(copy))).toBe(true);
  expect(input).toEqual(before);
  expect((await parsePdf(copy)).pages).toHaveLength(2);
  const reopened = await getDocument({data:copy, isEvalSupported:false}).promise;
  try {
    expect((await (await reopened.getPage(1)).getTextContent()).items).toHaveLength(0);
    const selected = await reopened.getPage(2);
    const view = selected.getViewport({scale:1});
    const content = (await selected.getTextContent()).items.filter(item=>'str' in item);
    expect(content.map(item=>item.str).join('')).toBe('교정Search');
    const [x,y] = view.convertToViewportPoint(content[0].transform[4],content[0].transform[5]);
    expect(x / view.width).toBeCloseTo(line.x,4);
    expect(y / view.height).toBeGreaterThan(line.y);
    expect(y / view.height).toBeLessThanOrEqual(line.y+line.h);
  } finally { await reopened.destroy(); }
});

it('bounds raster size and rejects invalid positions or unsupported characters', async ()=>{
  for (const [w,h] of [[500,600],[50000,20000],[9999,9999]]) {
    const scale = scanScale(w,h);
    expect(w*h*scale*scale).toBeLessThanOrEqual(4000001);
    expect(Math.max(w,h)*scale).toBeLessThanOrEqual(2560);
  }
  expect(()=>scanScale(0,20)).toThrow();
  for (const bad of [[],[{...line,w:1}],[{...line,y:NaN}],Array(501).fill(line)]) expect(()=>validateLines(bad)).toThrow();
  const pdf = await PDFDocument.create();
  pdf.addPage();
  await expect(applyScan(await pdf.save(),0,[line],['\u{10FFFF}'],font)).rejects.toThrow();
});

it('skips a split native phrase despite a third overlapping label', async () => {
  const input = new Uint8Array([1,2,3]);
  const existing = ['AB','CD','Z'].map((text,i)=>({...line,x:line.x+i*0.1,w:0.1,text}));
  expect(await applyScan(input,0,[{...line,text:'ABCD'}],['ABCD'],undefined,existing)).toEqual(input);
});
