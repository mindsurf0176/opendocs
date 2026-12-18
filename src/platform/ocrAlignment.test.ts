// @vitest-environment node
import { getDocument } from "pdfjs-dist/legacy/build/pdf.mjs";
import { expect, it } from 'vitest';
import { PDFDocument, PDFName, degrees } from 'pdf-lib';
import { alignCopy, chooseAlignment, estimateRows } from './ocrAlignment';
import { directionScore } from './ocrDirection';

function rows(angle:number,vertical:boolean,n=8) {
  const width=600,height=600,data=new Uint8ClampedArray(width*height*4).fill(255);
  for(let line=0;line<n;line++) for(let x=60;x<540;x++) {
    if ((x+line*13)%(17+line)>12) continue;
    for(let j=0;j<9;j++) {
      const y=80+line*48+j+Math.round((x-300)*Math.tan(angle*Math.PI/180));
      const i=4*(vertical ? x*width+width-1-y : y*width+x);
      data.fill(0,i,i+3);
    }
  }
  return {data,width,height};
}
it.each([false,true])('detects the row axis and correction sign (vertical %s)',vertical=>{
  for (const angle of [-4,0,3]) {
    const result=estimateRows(rows(angle,vertical));
    expect(result?.sideways).toBe(vertical);
    expect(Math.abs(result!.skew+angle)).toBeLessThanOrEqual(0.25);
  }
});
it('keeps blank, sparse, ambiguous and already upright originals',()=>{
  for(const n of [0,1]) expect(estimateRows(rows(2,false,n))).toBeUndefined();
  for(const scores of [[0,0],[4,7],[22,24],[NaN,60]]) {
    expect(chooseAlignment({sideways:true,skew:2},scores)).toBeUndefined();
  }
  expect(chooseAlignment({sideways:false,skew:0},[30,0])).toBeUndefined();
});
it('requires clear word confidence to select the correct half turn',()=>{
  const score=(confidence:number)=>directionScore(['문서인식','Sample','Text'].map(word=>
    '5\t1\t1\t1\t1\t1\t0\t0\t12\t8\t'+confidence+'\t'+word).join('\n'));
  expect(score(45)).toBe(0);
  for (const sideways of [true,false]) for (const reverse of [true,false]) {
    const scores=[score(97),score(40)];
    expect(chooseAlignment({sideways,skew:-3},reverse?scores.reverse():scores))
      .toEqual({turn:(sideways?90:0)+(reverse?180:0),skew:-3});
  }
});
it('preserves source bytes and other pages while fitting the rotated crop',async()=>{
  const doc=await PDFDocument.create();
  const page=doc.addPage([400,500]);
  page.setCropBox(20,40,300,400);
  page.setRotation(degrees(90));
  page.drawRectangle({x:20,y:40,width:300,height:400});
  doc.addPage([200,300]);
  const bytes=await doc.save(), before=bytes.slice();
  const copy=await alignCopy(bytes,0,{turn:90,skew:-3});
  expect(bytes).toEqual(before);
  const result=await PDFDocument.load(copy!);
  expect(result.getPage(0).getRotation().angle).toBe(180);
  expect(result.getPage(0).getCropBox()).toEqual(page.getCropBox());
  expect(result.getPage(1).getRotation().angle).toBe(0);
  page.node.set(PDFName.Annots,doc.context.obj([{}]));
  expect(await alignCopy(await doc.save(),0,{turn:90,skew:0})).toBeUndefined();
});

it('renders a tilted sideways page as level rows without exposing cropped content',async()=>{
  const doc=await PDFDocument.create();
  const page=doc.addPage([700,700]);
  page.setCropBox(50,50,600,600);
  page.setRotation(degrees(90));
  page.drawRectangle({x:0,y:0,width:45,height:700});
  for(let i=0;i<8;i++) page.drawRectangle({x:120,y:120+i*55,width:440,height:8,rotate:degrees(3)});
  const bytes=await alignCopy(await doc.save(),0,{turn:270,skew:3});
  const pdf=await getDocument({data:bytes!}).promise;
  try {
    const corrected=await pdf.getPage(1);
    const viewport=corrected.getViewport({scale:1});
    const factory=pdf.canvasFactory as {create(w:number,h:number):{context:CanvasRenderingContext2D}};
    const {context}=factory.create(600,600);
    await corrected.render({canvasContext:context,viewport}).promise;
    const image=context.getImageData(0,0,600,600);
    expect(estimateRows(image)).toEqual({sideways:false,skew:0});
    for(let y=0;y<600;y++) {
      const margin=image.data.subarray(y*2400,y*2400+160);
      expect(margin.every(value=>value===255)).toBe(true);
    }
  } finally { await pdf.destroy(); }
});
