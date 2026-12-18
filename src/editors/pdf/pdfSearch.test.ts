import { expect, it } from 'vitest';
import { findPdfHits, spanHighlights } from './pdfSearch';

it('matches composed and decomposed Korean across PDF runs with original UTF-16 offsets', () => {
  const split = [...'한글'.normalize('NFD')].join(' ');
  const text = '😀 한글 ' + split + ' 끝';
  const hits = findPdfHits(text, '한글'.normalize('NFD'));
  expect(hits.map(hit => text.slice(hit.start, hit.end))).toEqual(['한글', split]);
  expect(findPdfHits(text, '한글')).toEqual(hits);
  expect(spanHighlights(split.split(' '), findPdfHits(split, '한글')).flat()).toHaveLength(6);
  expect(findPdfHits('한글', '하')).toEqual([]);
});

it('retains combining marks in a match and treats symbols as literals', () => {
  expect(findPdfHits('cafe\u0301 [+]', 'CAFÉ')).toEqual([{ start: 0, end: 5 }]);
  expect(findPdfHits('cafe\u0301 ［＋］', '[+]')).toEqual([{ start: 6, end: 9 }]);
});

it('measures narrow and wide letters instead of assuming equal advances', () => {
  const measure = (_: number, text: string) => text.replaceAll('W', 'iii').length;
  const hits = findPdfHits('iWWi', 'WW');
  expect(spanHighlights(['iWWi'], hits, measure)[0]).toEqual([{ index: 0, left: 1/8, width: 6/8 }]);
  expect(spanHighlights(['iWWi'], hits, () => 0)).toEqual(spanHighlights(['iWWi'], hits));
});

it('maps both hits to their own runs and preserves original context offsets', () => {
  const strings = ['😀 앞 서', '명 서명 뒤'];
  const text = strings.join(' ');
  const hits = findPdfHits(text, '서명');
  expect(hits.map(hit => text.slice(hit.start,hit.end))).toEqual(['서 명','서명']);
  const marks = spanHighlights(strings,hits);
  expect(marks[0][0].index).toBe(0);
  expect(marks[1]).toEqual([{index:0,left:0,width:1/6},{index:1,left:2/6,width:2/6}]);
});

it('matches full-width text and ligatures while retaining source positions', () => {
  expect(findPdfHits('Ａ ﬃ A ffi', 'affi')).toEqual([{start:0,end:3},{start:4,end:9}]);
  expect(findPdfHits('text', '  ')).toEqual([]);
});
