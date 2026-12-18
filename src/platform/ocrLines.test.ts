import { expect, it } from 'vitest';
import { readOcrLines } from './ocrLines';

const page = '1\t1\t0\t0\t0\t0\t0\t0\t200\t100\t-1\t';
const line = '4\t1\t1\t1\t1\t0\t10\t20\t80\t25\t-1\t';
const word = '5\t1\t1\t1\t1\t1\t10\t20\t30\t25\t95\t';

it('rejects non-finite or fractional pixel coordinates and multiple pages', () => {
  for (const invalid of [page.replace('200','Infinity'),page+'\n'+page,
    page+'\n'+line.replace('80','80.1'), page+'\n'+line.replace('10','')]) {
    expect(()=>readOcrLines(invalid+'\n'+word+'Test')).toThrow();
  }
});

it('retains Korean and English word order and top-left normalized line bounds', () => {
  expect(readOcrLines([page,line,word+'한글',word+'Test',line,line,word+'123'].join('\n'))).toEqual([
    { text:'한글 Test', x:0.05, y:0.2, w:0.4, h:0.25 },
    { text:'123', x:0.05, y:0.2, w:0.4, h:0.25 },
  ]);
  expect(readOcrLines(page)).toEqual([]);
});

it('rejects unpositioned or out-of-page text and oversized results without truncation', () => {
  expect(() => readOcrLines(word+'Test')).toThrow();
  expect(() => readOcrLines([page,line.replace('80','200'),word+'Test'].join('\n'))).toThrow();
  expect(() => readOcrLines([page,line,word+'한'.repeat(513)].join('\n'))).toThrow('limit');
  const row = line+'\n'+word+'문서\n';
  expect(() => readOcrLines(page+'\n'+row.repeat(501))).toThrow('limit');
});
