import { describe, expect, it } from 'vitest';
import { inspectTextInkTile, textInkProbes, textInkWarnings } from '../preciseTextInk';
import type { PrintTextRun } from '../officeLayout';

const run: PrintTextRun = {text:'가나',x:0,y:0,width:4,height:2};
const clip = {left:0,top:0,right:3,bottom:1};
const tile = (x = 0, alpha = 255) => {
  const data = new Uint8ClampedArray(16).fill(255);
  data[x] = 0;
  for (let i=3;i<data.length;i+=4) data[i]=alpha;
  return {width:2,height:2,data} as ImageData;
};

describe('pixel evidence for missing or obscured text', () => {
  it('warns about a fully covered or blank run despite complete renderer text', () => {
    const probes = textInkProbes([run],1,clip);
    const white = tile(); white.data.fill(255);
    inspectTextInkTile(probes,white,0,0);
    inspectTextInkTile(probes,white,2,0);
    expect(textInkWarnings(probes).join(' ')).toContain('누락·잘림·가림');
  });
  it('combines samples across tiles rather than treating a blank fragment as a missing run', () => {
    const probes = textInkProbes([run],1,clip);
    const white = tile(); white.data.fill(255);
    inspectTextInkTile(probes,white,0,0);
    inspectTextInkTile(probes,tile(),2,0);
    expect(textInkWarnings(probes)).toEqual([]);
  });
  it('detects a missing individual DOCX glyph when another glyph is still visible', () => {
    const probes = textInkProbes([{...run,docx:{clusterBoxes:[
      {start:0,end:1,x:0,width:2,rtl:false},{start:1,end:2,x:2,width:2,rtl:false},
    ]}}],1,clip);
    inspectTextInkTile(probes,tile(),0,0);
    const white = tile(); white.data.fill(255);
    inspectTextInkTile(probes,white,2,0);
    expect(probes).toHaveLength(2);
    expect(textInkWarnings(probes).join(' ')).toContain('글리프');
  });
  it('treats fully transparent paint as invisible and never asserts success without samples', () => {
    const probes = textInkProbes([run],1,clip);
    expect(textInkWarnings(probes)).toEqual([]);
    inspectTextInkTile(probes,tile(0,0),0,0);
    expect(textInkWarnings(probes)).toHaveLength(1);
    expect(textInkProbes([{...run,angle:1},{...run,unverifiedGeometry:true},{...run,x:NaN}],1,clip)).toEqual([]);
  });
});
