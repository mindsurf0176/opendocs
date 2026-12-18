import { expect, it } from 'vitest';
import type { TextItem } from 'pdfjs-dist/types/src/display/api';
import { uniquePdfText } from './pdfText';

function item(x: number, width = 4, height = 18): TextItem {
  return { str:'1', dir:'ltr', fontName:'test', hasEOL:false, width, height,
    transform:[height,0,0,height,x,30] };
}

it('keeps adjacent narrow cells and only collapses overlapping copies', () => {
  const first = item(15), second = item(20);
  expect(uniquePdfText([first,item(16),second,item(21)])).toEqual([first,second]);
});

it('keeps a small label near a larger one regardless of their extraction order', () => {
  const small = item(10,15,6), large = item(13,15,24);
  for (const pair of [[small,large],[large,small]]) expect(uniquePdfText(pair)).toEqual(pair);
});

it('removes a combined OCR row in either layer order and keeps the next row', () => {
  const parts = [{...item(10,24),str:'본인'}, {...item(36,24),str:'서명'}];
  const copy = {...item(11,50),str:'본인 서명'};
  const other = {...copy, transform:[18,0,0,18,11,55]};
  for (const runs of [[copy,...parts,other],[...parts,copy,other]])
    expect(uniquePdfText(runs)).toEqual([...parts,other]);
});
