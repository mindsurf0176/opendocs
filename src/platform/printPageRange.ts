export class PrintPageRangeError extends Error {
  constructor(readonly pageCount?: number, message?: string) {
    super(message ?? (pageCount === undefined ? '페이지 번호나 범위를 입력하세요. 예: 2–5, 8' : `1~${pageCount}쪽 사이의 범위를 입력하세요.`));
  }
}

function parseRangeTokens(value: string, allowReverse: boolean): [number, number][] {
  if (!value.trim() || value.length > 256) throw new PrintPageRangeError();
  return value.split(',').map((part) => {
    const match = /^\s*([1-9]\d{0,8})(?:\s*[-–—]\s*([1-9]\d{0,8}))?\s*$/.exec(part);
    if (!match) throw new PrintPageRangeError();
    const start = Number(match[1]);
    const end = Number(match[2] ?? match[1]);
    if (!allowReverse && end < start) throw new PrintPageRangeError();
    return [start, end];
  });
}

export function validatePrintPageRange(value: string): void {
  parseRangeTokens(value, false);
}

/** Page selections are 1-based; output always follows the original document order. */
export function selectPrintPageIndices(value: string | undefined, count: number): number[] {
  if (!value) return Array.from({ length: count }, (_, index) => index);
  const indices = new Set<number>();
  for (const [start, end] of parseRangeTokens(value, false)) {
    if (end > count) throw new PrintPageRangeError(count);
    for (let page = start; page <= end; page++) indices.add(page - 1);
  }
  return [...indices].sort((a, b) => a - b);
}

/** Parses 1-based page selections preserving user-specified order (supports reverse ranges like 4-1). */
export function parseOrderedPageNumbers(value: string, totalPages: number): number[] {
  const seen = new Set<number>();
  const ordered: number[] = [];
  for (const [start, end] of parseRangeTokens(value, true)) {
    if (start > totalPages || end > totalPages) throw new PrintPageRangeError(totalPages);
    const step = start <= end ? 1 : -1;
    for (let p = start; step > 0 ? p <= end : p >= end; p += step) {
      if (!seen.has(p)) {
        seen.add(p);
        ordered.push(p);
      }
    }
  }
  if (ordered.length === 0) throw new PrintPageRangeError();
  return ordered;
}
