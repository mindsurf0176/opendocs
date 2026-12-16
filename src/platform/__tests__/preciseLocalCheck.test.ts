import { afterEach, describe, expect, it, vi } from 'vitest';
import type { OfficeLayout, PrintTextRun } from '../officeLayout';
import { checkLocalDetail, compareLocalTile, localPlan, LOCAL_PIXEL_BUDGET, LOCAL_TILE, renderedTextChanges, renderedTextRisks } from '../preciseLocalCheck';

const size = { widthPt: 595.28, heightPt: 841.89 };
const box = { left: 100, top: 100, right: 120, bottom: 120 };
const bitmap = (value = 255) => ({ width: 1, height: 1, data: Uint8ClampedArray.of(value, value, value, 255) }) as ImageData;
const run: PrintTextRun = { text: '수정', x: 52, y: 52, width: 6, height: 6 };

afterEach(() => { vi.unstubAllGlobals(); });

describe('bounded 300 dpi local comparison', () => {
  it('preserves physical resolution, pixel-inclusive masks and a 3pt halo with bounded tile readbacks', () => {
    const p = localPlan(size, 2, box);
    expect(p.width / size.widthPt * 72).toBeGreaterThanOrEqual(300);
    expect((p.width + 1) * (p.height + 1) + p.retainedPixels + LOCAL_TILE ** 2).toBe(LOCAL_PIXEL_BUDGET);
    expect(p.selected.left).toBe(Math.floor(50 * p.width / size.widthPt));
    expect(p.selected.right).toBe(Math.ceil(60.5 * p.width / size.widthPt) - 1);
    expect(p.clip.left).toBe(p.selected.left - 13);
    expect(() => localPlan({widthPt: 2000, heightPt: 2000},2,box)).toThrow('메모리 한도');
    expect(() => localPlan(size,NaN,box)).toThrow('메모리 한도');
  });
  it('catches a single subpixel channel or alpha change outside the selection', () => {
    const selected = {left: 10, top: 10, right: 22, bottom: 22};
    expect(() => compareLocalTile(bitmap(),bitmap(254),9,10,selected)).toThrow('범위 밖');
    const alpha = bitmap(); alpha.data[3] = 254;
    expect(() => compareLocalTile(bitmap(),alpha,23,10,selected)).toThrow('범위 밖');
    expect(compareLocalTile(bitmap(),bitmap(0),10,10,selected)).toEqual({changed:1,edgeInk:true});
    expect(compareLocalTile(bitmap(),bitmap(0),16,16,selected)).toEqual({changed:1,edgeInk:false});
  });
  it('blocks page and cell overflow, warns for missing or rotated rendered text', () => {
    const region = {left:0,top:0,right:595,bottom:842};
    expect(() => renderedTextRisks([{...run,x:-1}],size,region)).toThrow('경계');
    expect(() => renderedTextRisks([{...run,cell:{x:52,y:52,width:4,height:6}}],size,region)).toThrow('경계');
    expect(() => renderedTextRisks([run],size,region,'수정 전체')).toThrow('누락·잘림');
    expect(renderedTextRisks([{...run,angle:1}],size,region,'수정').join(' ')).toContain('회전');
    expect(renderedTextRisks([],size,region,'수정').join(' ')).toContain('이미지·윤곽선');
    expect(renderedTextRisks([run],size,region,'수 정').join(' ')).not.toContain('문구 전체');
  });

  function environment(changeOutside = false, pageSize = size, selection = box) {
    const canvases: HTMLCanvasElement[] = [];
    const reads: number[] = [];
    const usage: number[] = [];
    let retained = 0;
    const editedCanvases = new WeakMap<HTMLCanvasElement, boolean>();
    vi.stubGlobal('document', { createElement: () => {
      const canvas = { width:0, height:0, getContext: () => ({ getImageData: (x:number,y:number,w:number,h:number) => {
        reads.push(w*h);
        const data = new Uint8ClampedArray(w*h*4).fill(255);
        if (!editedCanvases.get(canvas)) retained += w * h;
        usage.push(canvas.width * canvas.height + retained + (editedCanvases.get(canvas) ? w * h : 0));
        const selected = localPlan(pageSize,2,selection).selected;
        const px = changeOutside ? selected.left - 1 : selected.left + 10, py = selected.top + 10;
        if (editedCanvases.get(canvas) && px >= x && px < x+w && py >= y && py < y+h) data[((py-y)*w+px-x)*4] = 0;
        return {width:w,height:h,data};
      } }) } as unknown as HTMLCanvasElement;
      canvases.push(canvas);
      return canvas;
    } });
    const layout = (edited = false): OfficeLayout => ({count:1,aspectRatio:()=>1,pageSize:()=>pageSize,destroy:vi.fn(),
      textRuns:()=>[run], render:vi.fn(async (canvas,_index,width) => {
        if (!edited) retained = 0;
        editedCanvases.set(canvas, edited);
        canvas.width = width; canvas.height = Math.ceil(pageSize.heightPt * width / pageSize.widthPt);
      })});
    return {a:layout(),b:layout(true),canvases,reads,usage};
  }
  it.each([{widthPt:841.89,heightPt:1190.55},{widthPt:1190.55,heightPt:841.89}])('supports A3 at real 300 dpi in either orientation without two backing canvases: %o', async paper => {
    const env = environment(false,paper);
    const plan = localPlan(paper,2,box);
    expect(2 * plan.width * plan.height + 2 * LOCAL_TILE ** 2).toBeGreaterThan(LOCAL_PIXEL_BUDGET);
    await expect(checkLocalDetail(env.a,env.b,0,2,box,new AbortController().signal,'수정')).resolves.toMatchObject({dpi:300,changed:1});
    expect(plan.width / paper.widthPt * 72).toBeGreaterThanOrEqual(300);
    expect(env.canvases).toHaveLength(1);
    expect(Math.max(...env.usage)).toBeLessThanOrEqual(LOCAL_PIXEL_BUDGET);
  });
  it('processes a full A3 selection in bounded sequential batches without dropping any tiles', async () => {
    const paper = {widthPt:841.89,heightPt:1190.55};
    const selection = {left:0,top:0,right:Math.ceil(paper.widthPt*2)-1,bottom:Math.ceil(paper.heightPt*2)-1};
    const env = environment(false,paper,selection);
    const plan = localPlan(paper,2,selection);
    await expect(checkLocalDetail(env.a,env.b,0,2,selection,new AbortController().signal,'수정')).resolves.toMatchObject({dpi:300,changed:1});
    expect(vi.mocked(env.a.render).mock.calls.length).toBeGreaterThan(1);
    expect(vi.mocked(env.a.render).mock.calls.length).toBe(vi.mocked(env.b.render).mock.calls.length);
    expect(env.reads.reduce((a,b)=>a+b,0)).toBe(2 * (plan.clip.right+1) * (plan.clip.bottom+1));
    expect(Math.max(...env.usage)).toBeLessThanOrEqual(LOCAL_PIXEL_BUDGET);
    expect(env.canvases.every(c=>!c.width&&!c.height)).toBe(true);
  });
  it('compares clipped tiles, reports warnings and frees every backing canvas', async () => {
    const env = environment();
    const result = await checkLocalDetail(env.a,env.b,0,2,box,new AbortController().signal,'수정');
    expect(result).toMatchObject({dpi:300,changed:1});
    expect(result.warnings).toEqual([]);
    expect(env.canvases).toHaveLength(1);
    expect(env.reads.every(n => n <= LOCAL_TILE ** 2)).toBe(true);
    expect(env.canvases.every(c => !c.width && !c.height)).toBe(true);
  });
  it('blocks outside changes and releases the buffers on failure', async () => {
    const env = environment(true);
    await expect(checkLocalDetail(env.a,env.b,0,2,box,new AbortController().signal)).rejects.toThrow('범위 밖');
    expect(env.canvases.every(c => !c.width && !c.height)).toBe(true);
  });
  it('accepts one reserved rounding pixel, but blocks larger sizes, low resolution and mismatched outputs', async () => {
    const env = environment();
    const originalA = env.a.render, originalB = env.b.render;
    const render = (original: OfficeLayout['render'], dx: number, dy = 0) => vi.fn(async (canvas: HTMLCanvasElement, index: number, width: number, dpr: number) => {
      await original(canvas,index,width,dpr);
      canvas.width += dx; canvas.height += dy;
    });
    env.a.render = render(originalA,1,1); env.b.render = render(originalB,1,1);
    await expect(checkLocalDetail(env.a,env.b,0,2,box,new AbortController().signal,'수정')).resolves.toMatchObject({dpi:300,changed:1});
    for (const dx of [-1,2]) {
      env.a.render = render(originalA,dx);
      await expect(checkLocalDetail(env.a,env.b,0,2,box,new AbortController().signal)).rejects.toThrow('출력 크기');
    }
    env.a.render = render(originalA,0); env.b.render = render(originalB,1);
    await expect(checkLocalDetail(env.a,env.b,0,2,box,new AbortController().signal)).rejects.toThrow('원본과 편집본');
    expect(env.canvases.every(c => !c.width && !c.height)).toBe(true);
  });
  it('blocks incomplete renders, cancellation and no visible change', async () => {
    const env = environment();
    env.b.hasMissingParts = () => true;
    await expect(checkLocalDetail(env.a,env.b,0,2,box,new AbortController().signal)).rejects.toThrow('누락 요소');
    env.b.hasMissingParts = () => false;
    const controller = new AbortController(); controller.abort();
    await expect(checkLocalDetail(env.a,env.b,0,2,box,controller.signal)).rejects.toMatchObject({name:'AbortError'});
    await expect(checkLocalDetail(env.a,env.a,0,2,box,new AbortController().signal)).rejects.toThrow('변화를 확인');
    expect(env.canvases.every(c => !c.width && !c.height)).toBe(true);
  });
  it('blocks missing expected text through the actual checker and releases the canvas', async () => {
    const env = environment();
    env.b.textRuns = () => [{...run,text:'수'}];
    await expect(checkLocalDetail(env.a,env.b,0,2,box,new AbortController().signal,'수정')).rejects.toThrow('누락·잘림');
    expect(env.canvases.every(c=>!c.width&&!c.height)).toBe(true);
  });
  it('reports visually absent text even if the renderer reports the complete expected string', async () => {
    const env = environment();
    env.a.textRuns = env.b.textRuns = () => [{...run,x:56,width:2}];
    const result = await checkLocalDetail(env.a,env.b,0,2,box,new AbortController().signal,'수정');
    expect(result.warnings.join(' ')).toContain('누락·잘림·가림');
  });
  it('validates malformed geometry before overlap filtering and exposes overlap and complex clip risks', () => {
    const region = {left:50,top:50,right:65,bottom:65};
    for (const patch of [{x:NaN},{width:Infinity},{height:0},{angle:NaN},{cell:{x:0,y:0,width:NaN,height:1}}])
      expect(()=>renderedTextRisks([{...run,...patch}],size,region)).toThrow('경계');
    expect(renderedTextRisks([run,{...run,x:53,text:'가림'}],size,region).join(' ')).toContain('가림·겹침');
    expect(renderedTextRisks([{...run,unverifiedGeometry:true}],size,region).join(' ')).toContain('복합 클리핑');
    expect(renderedTextRisks([{...run,text:'\u1112\u1161\u11ab'}],size,region,'한')).toEqual([]);
    expect(renderedTextRisks([{...run,text:'□'}],size,region).join(' ')).toContain('글리프 누락');
  });
  it('detects out-of-selection text disappearance, duplicates and movement even with identical bitmaps', () => {
    const region = {left:50,top:50,right:65,bottom:65};
    const elsewhere = {...run,x:100,text:'다른 글자'};
    for (const next of [[],[{...elsewhere,x:101}],[elsewhere,elsewhere]])
      expect(()=>renderedTextChanges([elsewhere],next,region)).toThrow('범위 밖 글자');
    expect(renderedTextChanges([run,elsewhere],[run,elsewhere],region)).toEqual([]);
    expect(renderedTextChanges([run],[{...run,x:53}],region).join(' ')).toContain('위치 이동');
    expect(renderedTextChanges([run,{...run,x:60}],[run,{...run,x:60}],region)).toEqual([]);
  });
});

it('accounts for installed A4/A3 HWP/HWPX native rounding without rescaling the rendered output', async () => {
  const { readFileSync } = await import('node:fs');
  const { HwpDocument, initSync } = await import('@rhwp/core');
  const { serializeHwpx } = await import('../../formats/hwpx');
  initSync({module:readFileSync('node_modules/@rhwp/core/rhwp_bg.wasm')});
  const a4 = await serializeHwpx('<p>본문</p>');
  for (const [width,height] of [[59528,84188],[84189,119055]]) {
    const initial = new HwpDocument(a4);
    initial.setPageDef(0,JSON.stringify({...JSON.parse(initial.getPageDef(0)),width,height}));
    const sources = [initial.exportHwpx(),initial.exportHwp()];
    initial.free();
    for (const source of sources) {
      const doc = new HwpDocument(source);
      try {
        const info = JSON.parse(doc.getPageInfo(0));
        const nativeSize = {widthPt:info.width * .75, heightPt:info.height * .75};
        expect(Math.abs(nativeSize.widthPt - width/100)).toBeLessThan(.1);
        const plan = localPlan(nativeSize,2,box);
        const canvas = document.createElement('canvas');
        // Stop before drawing; use the real WASM's backing-size calculation.
        vi.spyOn(canvas,'getContext').mockImplementation(() => { throw Error('probe'); });
        expect(() => doc.renderPageToCanvas(0,canvas,plan.width/info.width)).toThrow('probe');
        expect(canvas.width).toBeGreaterThanOrEqual(plan.width);
        expect(canvas.width).toBeLessThanOrEqual(plan.width + 1);
        expect(Math.abs(canvas.height - plan.height)).toBeLessThanOrEqual(1);
        expect(canvas.width * canvas.height + 2 * LOCAL_TILE ** 2).toBeLessThanOrEqual(LOCAL_PIXEL_BUDGET);
      } finally { doc.free(); }
    }
  }
});
