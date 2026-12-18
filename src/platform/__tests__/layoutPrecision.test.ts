import { describe, expect, it } from 'vitest';
import { comparePageDetails } from '../layoutSignals';
import type { LayoutPageElement, PrintTextRun } from '../officeLayout';
import { scaleLayoutRun } from '../officeLayout';

describe('layout precision details', () => {
  it('detects per-glyph shifts, column-isolated line breaks, table boundary changes, and image displacement', () => {
    const beforeRuns: PrintTextRun[] = [
      {
        text: '성명',
        x: 40,
        y: 60,
        width: 24,
        height: 12,
        fontFamily: 'Batang',
        docx: { paragraphId: 'p1', sourceRunIndex: 0 },
        cell: { x: 36, y: 56, width: 80, height: 24 },
        charBoxes: [
          { charIndex: 0, text: '성', x: 40, y: 60, width: 12, height: 12 },
          { charIndex: 1, text: '명', x: 52, y: 60, width: 12, height: 12 },
        ],
      },
      { text: '왼쪽단문단입니다', x: 40, y: 120, width: 100, height: 12 },
      { text: '오른쪽단', x: 320, y: 120, width: 60, height: 12 },
    ];
    const afterRuns: PrintTextRun[] = [
      {
        ...beforeRuns[0],
        x: 44.5,
        y: 61,
        fontFamily: 'OpenDocs Myeongjo',
        charBoxes: [
          { charIndex: 0, text: '성', x: 44.5, y: 61, width: 12, height: 12 },
          { charIndex: 1, text: '명', x: 56.5, y: 61, width: 12, height: 12 },
        ],
      },
      { text: '왼쪽단문단', x: 40, y: 120, width: 70, height: 12 },
      { text: '입니다', x: 40, y: 136, width: 40, height: 12 },
      { text: '오른쪽단', x: 320, y: 120, width: 60, height: 12 },
    ];
    const beforeEls: LayoutPageElement[] = [
      { kind: 'table', id: 'tbl1', x: 36, y: 56, width: 400, height: 80 },
      { kind: 'image', id: 'img1', x: 100, y: 200, width: 120, height: 90 },
    ];
    const afterEls: LayoutPageElement[] = [
      { kind: 'table', id: 'tbl1', x: 36, y: 56, width: 412, height: 96 },
      { kind: 'image', id: 'img1', x: 118, y: 215, width: 120, height: 90 },
    ];

    const details = comparePageDetails(beforeRuns, afterRuns, beforeEls, afterEls);
    expect(details.some(d => d.kind === 'glyph-shift' && d.dxPt === 4.5 && d.dyPt === 1)).toBe(true);
    expect(details.some(d => d.kind === 'line-break')).toBe(true);
    expect(details.some(d => d.kind === 'table-boundary' && d.dwPt === 12 && d.dhPt === 16)).toBe(true);
    expect(details.some(d => d.kind === 'image-shift' && d.dxPt === 18 && d.dyPt === 15)).toBe(true);
    expect(details.some(d => d.kind === 'font-change')).toBe(true);
  });

  it('scales charBoxes together with run bounds in scaleLayoutRun', () => {
    const run: PrintTextRun = {
      text: '가',
      x: 10,
      y: 20,
      width: 12,
      height: 12,
      charBoxes: [{ charIndex: 0, text: '가', x: 10, y: 20, width: 12, height: 12 }],
    };
    const scaled = scaleLayoutRun(run, 2);
    expect(scaled.x).toBe(20);
    expect(scaled.charBoxes?.[0]).toEqual({ charIndex: 0, text: '가', x: 20, y: 40, width: 24, height: 24 });
  });
});
