export class PrintPageRangeError extends Error {
  constructor(readonly pageCount?: number, message?: string) {
    super(message ?? (pageCount === undefined ? '페이지 번호나 범위를 입력하세요. 예: 2–5, 8' : `1~${pageCount}쪽 사이의 범위를 입력하세요.`));
  }
}

function parseRanges(value: string): [number, number][] {
  if (!value.trim() || value.length > 256) throw new PrintPageRangeError();
  return value.split(',').map((part) => {
    const match = /^\s*([1-9]\d{0,8})(?:\s*[-–—]\s*([1-9]\d{0,8}))?\s*$/.exec(part);
    if (!match) throw new PrintPageRangeError();
    const start = Number(match[1]);
    const end = Number(match[2] ?? match[1]);
    if (end < start) throw new PrintPageRangeError();
    return [start, end];
  });
}

export function validatePrintPageRange(value: string): void {
  parseRanges(value);
}

/** Page selections are 1-based; output always follows the original document order. */
export function selectPrintPageIndices(value: string | undefined, count: number): number[] {
  if (!value) return Array.from({ length: count }, (_, index) => index);
  const indices = new Set<number>();
  for (const [start, end] of parseRanges(value)) {
    if (end > count) throw new PrintPageRangeError(count);
    for (let page = start; page <= end; page++) indices.add(page - 1);
  }
  return [...indices].sort((a, b) => a - b);
}
