import { describe, expect, it } from 'vitest';
import {
  parseOrderedPageNumbers,
  PrintPageRangeError,
  selectPrintPageIndices,
} from '../printPageRange';

describe('print page ranges', () => {
  it('selects pages in source order without duplicates and accepts typographic dashes', () => {
    expect(selectPrintPageIndices('8, 2–5, 3, 9—10', 12)).toEqual([1, 2, 3, 4, 7, 8, 9]);
    expect(selectPrintPageIndices(undefined, 3)).toEqual([0, 1, 2]);
  });

  it.each(['0', '2-1', '2-', '-3', '1,,2', '3.2', '1-999999999', '11'])('rejects invalid or out-of-bounds %s', (value) => {
    expect(() => selectPrintPageIndices(value, 10)).toThrow(PrintPageRangeError);
  });

  it('parses ordered 1-based page numbers including reverse ranges without duplicates', () => {
    expect(parseOrderedPageNumbers('4-2, 1, 3, 5', 6)).toEqual([4, 3, 2, 1, 5]);
    expect(parseOrderedPageNumbers('2–4', 5)).toEqual([2, 3, 4]);
    expect(() => parseOrderedPageNumbers('5-1', 4)).toThrow(PrintPageRangeError);
    expect(() => parseOrderedPageNumbers('', 4)).toThrow(PrintPageRangeError);
  });
});
