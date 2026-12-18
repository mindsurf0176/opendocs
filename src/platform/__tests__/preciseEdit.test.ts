import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { OpenDocument } from '../../types/document';
import type { OfficeLayout } from '../officeLayout';
import { checkLocalDetail } from '../preciseLocalCheck';
import { raster } from '../layoutComparison';
import { openPrintLayout } from '../printExport';
import { checkRegion, fieldOperation, sheetField, startEdit, verifyEdit,
  type EditPage, type EditSnapshot } from '../preciseEdit';

vi.mock('../preciseLocalCheck', () => ({ checkLocalDetail: vi.fn() }));
const detail = { dpi: 300, changed: 8, warnings: ['직접 확인'] };

vi.mock('../printSource', () => ({
  getOriginalPrintSource: () => ({ format: 'docx', bytes: Uint8Array.of(1) }),
  currentPrintSource: () => ({ format: 'docx', bytes: Uint8Array.of(1) }),
}));
vi.mock('../printExport', () => ({
  openPrintLayout: vi.fn(),
}));
vi.mock('../layoutComparison', async importOriginal => ({
  ...await importOriginal<typeof import('../layoutComparison')>(), raster: vi.fn(),
}));

function image(...channels: number[]) {
  const data = new Uint8ClampedArray(24);
  for (const at of channels) data[at] = 1;
  return { width: 3, height: 2, data } as ImageData;
}
const box = { left: 1, right: 2, top: 1, bottom: 1 };
const doc = { name:'source.docx', format:'docx', payload:{ kind:'rich', data:{
  layoutLocked:true, native:{ revision:'one', paragraphs:[{ id:'A', text:'신청 😀' }] },
} } } as unknown as OpenDocument;
const before: EditSnapshot = { doc, source: { format:'docx', bytes:Uint8Array.of(1) } };
const after: EditSnapshot = { doc, source: { format:'docx', bytes:Uint8Array.of(2) } };
const page: EditPage = { count:2, index:0, image:image(), hits:[], fields:[] };

describe('precise source editing', () => {
  it('matches the original text and UTF-16 revision before choosing the narrowest patch', () => {
    const field = { label:'', value:'신청 😀', address:{ kind:'rich' as const, id:'A', revision:'one' } };
    expect(fieldOperation(doc,field,'신청 😃')).toMatchObject({
      op:'replace_range', target:'A', start:3, end:5, expectedText:'😀', text:'😃',
    });
    expect(() => fieldOperation(doc,{...field, value:'신청'},'수정')).toThrow('달라졌습니다');
    expect(() => fieldOperation(doc,{...field, address:{...field.address,revision:'older'}},'수정')).toThrow('달라졌습니다');
  });

  it('excludes covered cells, out-of-bounds cells, formulas and new formulas', () => {
    const sheet = { payload:{kind:'spreadsheet',data:{sheets:[{name:'A',rowCount:3,colCount:2,
      cells:{'0:0':{raw:'Cost'},'1:0':{raw:'=1'}},merges:[{sRow:0,eRow:0,sCol:0,eCol:1}]}]}} } as unknown as OpenDocument;
    const value = sheetField(sheet,'A','$a$1')!;
    expect(value).toMatchObject({label:'A!A1',value:'Cost'});
    expect(sheetField(sheet,'A','B2')?.value).toBe('');
    for (const address of ['B1','A2','A4','C3','A0']) expect(sheetField(sheet,'A',address)).toBeUndefined();
    expect(() => fieldOperation(sheet,value,'=3')).toThrow('수식');
    expect(fieldOperation(sheet,value,'Value')).toMatchObject({ op:'set_cell', sheet:'A',
      cell:'A1', expectedValue:'Cost', value:'Value' });
  });

  it('cannot use a standalone PDF, an unlinked file or a different provider', async () => {
    const output = { origin:'bundle' as const, engine:'office' as const, source:before.source, pdf:Uint8Array.of(1) };
    await expect(startEdit(doc, { ...output, origin:'reference' })).rejects.toThrow('연결된');
    await expect(startEdit(doc, { ...output, source:after.source })).rejects.toThrow('연결된');
    await expect(startEdit(doc, output)).resolves.toMatchObject({source:before.source});
    await expect(verifyEdit({...before,output}, {...after,output:{ ...output, source:after.source, engine:'libreoffice' }},
      page,box,0,new AbortController().signal,vi.fn())).rejects.toThrow('같은 앱');
  });

  it('counts individual changed pixels, including alpha, and fails on one channel outside the box', () => {
    expect(checkRegion(image(), image(16,17,23), box)).toBe(2);
    for (const at of [0,3,9,15]) expect(() => checkRegion(image(), image(at,16), box)).toThrow('범위 밖');
    expect(() => checkRegion(image(),image(),box)).toThrow('변화가 보이지');
    for (const right of [1.5,NaN,3,-1]) expect(() => checkRegion(image(),image(16),{...box,right})).toThrow('다시 지정');
  });
});

describe('complete comparison', () => {
  const layout = (): OfficeLayout => ({ count:2, pageSize:() => ({widthPt:72, heightPt:90}),
    aspectRatio:() => 0.8, render:vi.fn(), destroy:vi.fn() });
  let a: OfficeLayout;
  let b: OfficeLayout;
  let controller: AbortController;
  const verify = () => verifyEdit(before,after,page,box,1234,controller.signal,vi.fn());
  beforeEach(() => {
    vi.resetAllMocks();
    vi.mocked(checkLocalDetail).mockResolvedValue(detail);
    controller = new AbortController();
    a = layout();
    b = layout();
    vi.mocked(openPrintLayout).mockResolvedValueOnce(a).mockResolvedValueOnce(b);
    vi.mocked(raster).mockImplementation(async (out, index) => out === b && index === 0 ? image(16) : image());
  });

  it('reports only after comparing every page with one frozen date', async () => {
    await expect(verify()).resolves.toEqual({ changed:1, page:0, pages:2, detail });
    expect(vi.mocked(openPrintLayout).mock.calls.map(args => args[5])).toEqual([1234,1234]);
    expect(raster).toHaveBeenCalledTimes(4);
    expect(checkLocalDetail).toHaveBeenCalledOnce();
    expect(vi.mocked(checkLocalDetail).mock.invocationCallOrder[0]).toBeGreaterThan(vi.mocked(raster).mock.invocationCallOrder[3]);
    expect(checkLocalDetail).toHaveBeenCalledWith(a,b,0,2,box,controller.signal,undefined);
    expect(a.destroy).toHaveBeenCalledOnce();
    expect(b.destroy).toHaveBeenCalledOnce();
  });
  it('blocks the edit and releases layouts when the local high-resolution check fails', async () => {
    vi.mocked(checkLocalDetail).mockRejectedValueOnce(Error('300 dpi 범위 밖'));
    await expect(verify()).rejects.toThrow('300 dpi 범위 밖');
    expect(a.destroy).toHaveBeenCalledOnce();
    expect(b.destroy).toHaveBeenCalledOnce();
  });
  it('runs the real 300dpi missing-text guard after all-page comparison in the apply path', async () => {
    const actual = await vi.importActual<typeof import('../preciseLocalCheck')>('../preciseLocalCheck');
    vi.mocked(checkLocalDetail).mockImplementation(actual.checkLocalDetail);
    let edited = false;
    const canvas = {width:0,height:0,getContext:()=>({getImageData:(x:number,y:number,w:number,h:number)=>{
      const data = new Uint8ClampedArray(w*h*4).fill(255);
      if (edited && x <= 3 && 3 < x+w && y <= 3 && 3 < y+h) data[((3-y)*w+3-x)*4]=0;
      return {width:w,height:h,data};
    }})};
    vi.stubGlobal('document',{createElement:()=>canvas});
    for (const [layout,isEdited] of [[a,false],[b,true]] as const) {
      layout.render = vi.fn(async (target,_index,width)=>{
        edited=isEdited; target.width=width; target.height=Math.ceil(width*90/72);
      });
      layout.textRuns = ()=>[{text:isEdited?'검':'원본',x:.6,y:.6,width:.2,height:.2}];
    }
    try {
      await expect(verifyEdit(before,after,page,box,1234,controller.signal,vi.fn(),'검사')).rejects.toThrow('누락·잘림');
      expect(raster).toHaveBeenCalledTimes(4);
      expect(a.render).toHaveBeenCalledOnce();
      expect(b.render).toHaveBeenCalledOnce();
      expect(a.destroy).toHaveBeenCalledOnce();
      expect(b.destroy).toHaveBeenCalledOnce();
      expect(canvas.width+canvas.height).toBe(0);
    } finally {
      vi.unstubAllGlobals();
    }
  });
  it('rejects a single different channel on another page and releases both renderers', async () => {
    vi.mocked(raster).mockImplementation(async (out,index) => out === a ? image() : image(index ? 0 : 16));
    await expect(verify()).rejects.toThrow('2쪽도');
    expect(a.destroy).toHaveBeenCalledOnce();
    expect(b.destroy).toHaveBeenCalledOnce();
  });
  it('rejects a page that no longer matches what the user selected', async () => {
    vi.mocked(raster).mockResolvedValueOnce(image(12));
    await expect(verify()).rejects.toThrow('원본 표시');
  });
  it('rejects a fractional paper change even if the rounded canvas size would agree', async () => {
    b.pageSize = () => ({widthPt:72.001, heightPt:90});
    await expect(verify()).rejects.toThrow('용지 크기');
    expect(raster).not.toHaveBeenCalled();
  });
  it('rejects a new page', async () => {
    b.count++;
    await expect(verify()).rejects.toThrow('쪽 수');
  });
  it('disposes both layouts if the user cancels before the last result', async () => {
    vi.mocked(raster).mockImplementationOnce(async () => { controller.abort(); return image(); });
    await expect(verify()).rejects.toMatchObject({name:'AbortError'});
    expect(a.destroy).toHaveBeenCalledOnce();
    expect(b.destroy).toHaveBeenCalledOnce();
  });
});
