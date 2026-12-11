import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import { parsePptx, serializePptx } from '../pptx';
import { mapPptxEditTargets, patchPptxTargetText, updatePptxTargetModel } from '../../components/PptxWysiwygOverlay';

async function fixture() {
  const deck = new PptxGenJS();
  deck.layout = 'LAYOUT_WIDE';
  deck.defineSlideMaster({ title: 'Original', objects: [{ rect: {
    x: 0, y: 0, w: 13.33, h: 0.25, fill: { color: '1268A8' },
  } }] });
  const slide = deck.addSlide({ masterName: 'Original' });
  slide.addShape(deck.ShapeType.rect, { x: 1, y: 1, w: 1, h: 1, fill: { color: 'AB1234' } });
  slide.addText('First text', { x: 2, y: 1, w: 4, h: 1, fontSize: 24 });
  slide.addText('Second text', { x: 7, y: 1, w: 4, h: 1, fontSize: 20 });
  slide.addTable([['A', 'B'], ['C', 'D']].map((row) => row.map((text) => ({ text }))), { x: 1, y: 3, w: 6, colW: [2, 4], rowH: 0.4 });
  slide.addTable([[{ text: 'Other' }, { text: 'Table' }]], { x: 8, y: 3, w: 4, colW: [1, 3], rowH: 0.4 });
  slide.addChart(deck.ChartType.bar, [{ name: 'Series', labels: ['A', 'B'], values: [2, 3] }], { x: 1, y: 5, w: 4, h: 2 });
  slide.addNotes('Notes must survive');
  const bytes = new Uint8Array(await deck.write({ outputType: 'arraybuffer' }) as ArrayBuffer);
  const model = await parsePptx(bytes);
  const targets = await mapPptxEditTargets(bytes, model);
  return { bytes, model, targets: targets[0] };
}

describe('PPTX original-layout live editing', () => {
  it('maps text to XML shape ordinals even with preceding non-text shapes', async () => {
    const { targets } = await fixture();
    const first = targets.find((target) => target.text === 'First text')!;
    expect(first.shapeIndex).toBe(1);
    expect(first.x).toBeCloseTo(15, 1);
    expect(first.w).toBeCloseTo(30, 1);
    expect(first.fontSize).toBe(24);
  });

  it('uses authored nonuniform table column widths for cell hit regions', async () => {
    const { targets } = await fixture();
    const a = targets.find((target) => target.text === 'A')!;
    const b = targets.find((target) => target.text === 'B')!;
    expect(a.w).toBeGreaterThan(10);
    expect(a.h).toBeGreaterThan(0);
    expect(a.x).toBeGreaterThan(0);
    expect(b.w).toBeCloseTo(a.w * 2);
    expect(b.x).toBeCloseTo(a.x + a.w);
    expect([a.row, a.col, a.tableIndex]).toEqual([0, 0, 0]);
  });

  it('patches only the addressed shape without changing its geometry', async () => {
    const { bytes, targets } = await fixture();
    const target = targets.find((item) => item.text === 'Second text')!;
    const patched = await patchPptxTargetText(bytes, [{ target, text: '직접 편집한 내용' }]);
    const reopened = await parsePptx(patched);
    expect(reopened.slides[0].elements.find((el) => el.id === target.elementId)?.text).toBe('직접 편집한 내용');
    expect(reopened.slides[0].elements.some((el) => el.text === 'First text')).toBe(true);
    const mapped = (await mapPptxEditTargets(patched, reopened))[0].find((item) => item.shapeIndex === target.shapeIndex)!;
    expect([mapped.x, mapped.y, mapped.w, mapped.h]).toEqual([target.x, target.y, target.w, target.h]);
  });

  it('addresses the second table without editing the first table', async () => {
    const { bytes, targets } = await fixture();
    const target = targets.find((item) => item.text === 'Table')!;
    expect(target.tableIndex).toBe(1);
    const reopened = await parsePptx(await patchPptxTargetText(bytes, [{ target, text: '두 번째 표' }]));
    const tables = reopened.slides[0].elements.filter((el) => el.type === 'table');
    expect(tables[0].tableRows).toEqual([['A', 'B'], ['C', 'D']]);
    expect(tables[1].tableRows).toEqual([['Other', '두 번째 표']]);
  });

  it('creates actual DrawingML paragraphs for multiline edits and removes old lines', async () => {
    const { bytes, targets } = await fixture();
    const target = targets.find((item) => item.text === 'First text')!;
    const multiline = await patchPptxTargetText(bytes, [{ target, text: '줄 하나\n줄 둘\n줄 셋' }]);
    expect((await parsePptx(multiline)).slides[0].elements.find((el) => el.id === target.elementId)?.text)
      .toBe('줄 하나\n줄 둘\n줄 셋');
    const shortened = await patchPptxTargetText(multiline, [{ target, text: '한 줄' }]);
    expect((await parsePptx(shortened)).slides[0].elements.find((el) => el.id === target.elementId)?.text).toBe('한 줄');
  });

  it('can add text to an initially empty shape', async () => {
    const { bytes, targets } = await fixture();
    const target = targets.find((item) => item.shapeIndex === 0)!;
    expect(target.text).toBe('');
    const reopened = await parsePptx(await patchPptxTargetText(bytes, [{ target, text: '새 도형 텍스트' }]));
    expect(reopened.slides[0].elements.find((el) => el.id === target.elementId)?.text).toBe('새 도형 텍스트');
  });

  it('preserves masters, themes, charts, relationships and untouched ZIP parts', async () => {
    const { bytes, targets } = await fixture();
    const target = targets.find((item) => item.text === 'First text')!;
    const before = await JSZip.loadAsync(bytes);
    const after = await JSZip.loadAsync(await patchPptxTargetText(bytes, [{ target, text: 'Updated' }]));
    expect(Object.keys(after.files)).toEqual(Object.keys(before.files));
    for (const path of Object.keys(before.files).filter((path) => !before.files[path].dir && path !== target.slidePath)) {
      expect(await after.file(path)!.async('uint8array'), path).toEqual(await before.file(path)!.async('uint8array'));
    }
  });

  it('updates the controlled model immediately without mutating the previous model', async () => {
    const { model, targets } = await fixture();
    const target = targets.find((item) => item.text === 'B')!;
    const next = updatePptxTargetModel(model, target, 'Live cell');
    expect(next.slides[0].elements.find((el) => el.id === target.elementId)?.tableRows?.[0][1]).toBe('Live cell');
    expect(model.slides[0].elements.find((el) => el.id === target.elementId)?.tableRows?.[0][1]).toBe('B');
    expect(next.originalBytes).toBe(model.originalBytes);
  });

  it('combines rapid edits across multiple targets into the latest lossless bytes', async () => {
    const { bytes, model, targets } = await fixture();
    const shape = targets.find((item) => item.text === 'First text')!;
    const cell = targets.find((item) => item.text === 'D')!;
    const latest = updatePptxTargetModel(updatePptxTargetModel(model, shape, 'Latest text'), cell, 'Latest cell');
    const patched = await patchPptxTargetText(bytes, [{ target: shape, text: 'Latest text' }, { target: cell, text: 'Latest cell' }]);
    const reopened = await parsePptx(patched);
    expect(reopened.slides[0].elements).toEqual(latest.slides[0].elements);
  });

  it('returns lossless originalBytes from serializePptx when inPlaceLayoutPatched is true', async () => {
    const { bytes, model, targets } = await fixture();
    const shape = targets.find((item) => item.text === 'First text')!;
    const patched = await patchPptxTargetText(bytes, [{ target: shape, text: 'Saved lossless' }]);
    const saved = await serializePptx({ ...model, originalBytes: patched, inPlaceLayoutPatched: true });
    expect(saved).toBe(patched);
  });
});
