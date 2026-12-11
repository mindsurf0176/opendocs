import { describe, expect, it } from 'vitest';
import { PrintPageRangeError, selectPrintPageIndices } from '../printPageRange';

describe('print page ranges', () => {
  it('selects pages in source order without duplicates and accepts typographic dashes', () => {
    expect(selectPrintPageIndices('8, 2–5, 3, 9—10', 12)).toEqual([1, 2, 3, 4, 7, 8, 9]);
    expect(selectPrintPageIndices(undefined, 3)).toEqual([0, 1, 2]);
  });

  it.each(['0', '2-1', '2-', '-3', '1,,2', '3.2', '1-999999999', '11'])('rejects invalid or out-of-bounds %s', (value) => {
    expect(() => selectPrintPageIndices(value, 10)).toThrow(PrintPageRangeError);
  });
});
