import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, expect, it, vi } from 'vitest';
import { VersionChanges } from '../../components/VersionChanges';
import { ProofDetails } from '../../components/SaveComparison';
import type { RecentDoc } from '../storage';
import { layoutWarnings, runWarnings } from '../layoutSignals';
import type { PageResult } from '../proofLayout';
import { comparePages, type LayoutProof } from '../proofLayout';

function proof(...texts: string[]): LayoutProof {
  return { printed: new Set(), count: texts.length, pages: new Map(texts.map((text, i) => [i+1, {
    size: '90 × 120 pt', text, target: { page: i+1 }, partial: false, risks: [],
    positions: '0,0,30,10,0\n', fonts: 'Batang 10\n', tiles: new Int32Array(1024),
  }])) };
}

it('reports adjacent text movement, font changes and wrap candidates from real comparison records', () => {
  const tail = '다음쪽으로이동하는긴문장';
  const a = proof('첫 문단' + tail + 'footer', '다음 문단');
  const b = proof('첫 문단footer', tail + '다음 문단');
  const p = b.pages.get(2)!;
  p.positions += '0,14,10,10,0 0-1@0+10\n';
  p.fonts = 'OpenDocs Gothic 10\n';
  const warnings = layoutWarnings(comparePages(a,b));
  expect(warnings.map(w => w.label).join(' ')).toContain('Batang → OpenDocs Gothic');
  expect(warnings.some(w => w.label.includes('줄바꿈'))).toBe(true);
  expect(warnings.some(w => w.label.includes('쪽 밀림') && w.target.page === 2)).toBe(true);
  expect(layoutWarnings(comparePages(b,a)).some(w => w.label.includes('2 → 1') && w.target.page === 1)).toBe(true);
  expect(layoutWarnings(comparePages(proof('a'+tail,'b'+tail),proof('c'+tail,'d'+tail)))).toEqual([]);
});

it('ignores baseline jitter, font size alone, and rotated text', () => {
  const run = { x: 0, y: 0, width: 20, height: 10, fontFamily: 'Batang', text: '가' };
  expect(runWarnings([run], [{...run, fontSize: 14}, {...run,y:1}, {...run, angle:1, y:20}])).toEqual([]);
  expect(runWarnings([run], [run, {...run,y:20}])).toHaveLength(1);
  expect(runWarnings([run, {...run,y:20,text:'나다'}], [{...run,text:'가나'}, {...run,y:20,text:'다'}]))
    .toEqual([expect.stringContaining('줄바꿈 위치')]);
});

afterEach(() => { vi.unstubAllGlobals(); vi.restoreAllMocks(); });

it('shows changed bands and expands the page map', async () => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
  const el = document.createElement('div');
  const root = createRoot(el);
  const p: PageResult = { page:1, size:'90 × 120 pt', partial:false, target:{page:1},
    changes:[{ location:'image', before:'a',after:'b' }], regions:'M0 0h1v1h-1zM2 31h1v1h-1z' };
  await act(() => root.render(<ProofDetails result={{state:'compared',changes:[],count:0,pages:[p]}}/>));
  expect(el.textContent).toContain('상단 1 · 하단 1');
  const button = el.querySelector('button')!;
  await act(() => button.click());
  expect(button.getAttribute('aria-expanded')).toBe('true');
  await act(() => root.unmount());
});

it('previews edits beyond 500 characters and progressively shows more', async () => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
  vi.doMock('../recovery', () => ({ recoverDocument: async () => ({doc:{}}) }));
  vi.doMock('../../agent/engine', () => ({ diffDocuments: () => ({changes:Array.from({length:11},(_,i) => ({
    location:'block-'+i, before:'x'.repeat(700)+'원문', after:'x'.repeat(700)+'수정',
  }))}) }));
  const el = document.createElement('div');
  const root = createRoot(el);
  try {
    await act(() => root.render(<VersionChanges doc={{} as RecentDoc} version={1}/>));
    await act(async () => { await vi.dynamicImportSettled(); });
    expect(el.querySelector('mark')?.textContent).toBe('원문');
    expect(el.textContent).toContain('수정');
    expect(el.textContent).not.toContain('block-10');
    await act(() => el.querySelector('button')!.click());
    expect(el.textContent).toContain('block-10');
  } finally {
    await act(() => root.unmount());
    vi.doUnmock('../recovery');
    vi.doUnmock('../../agent/engine');
  }
});
