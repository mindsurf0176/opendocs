import { act } from 'react';
import { flushSync } from 'react-dom';
import { createRoot } from 'react-dom/client';
import { afterEach, expect, it, vi } from 'vitest';
import { DocumentFonts, FontSuggestions } from '../../components/DocumentFonts';
import { getLocale, setLocale } from '../../i18n';
import { resolveHangulFonts } from '../documentFonts';
import { suggestBundledFont, suggestMissingFace } from '../fontSuggestions';
import { compareFontReports, type FontEvidence, type FontReport } from '../fontVerification';
import { fontProbeTexts, getLocalFonts } from '../localFonts';

const locale = getLocale();
afterEach(() => setLocale(locale));

function face(name: string, overrides: Partial<FontEvidence> = {}): FontEvidence {
  return { names: [name], weight: '400', style: 'normal', sha256: name[0].repeat(64),
    version: null, postscriptName: null, widths: [100, 200, 300], missingGlyphs: [], ...overrides };
}
function report(...fonts: FontEvidence[]): FontReport {
  return { fonts, samples: [...fontProbeTexts], schema: 'opendocs-fonts-v1', fontSizePx: 32 };
}

it('uses known aliases, and keeps inferred suggestions outside the rendering plan', () => {
  expect(suggestBundledFont([' CALIBRI '])?.target).toBe('OpenDocs Carlito');
  expect(suggestBundledFont(['Cambria'])?.target).toBe('OpenDocs Caladea');
  expect(suggestBundledFont(['새명조'])?.target).toBe('OpenDocs Myeongjo');
  expect(suggestBundledFont(['Unknown'])).toBeUndefined();
  const plan = { embeddedFamilies: ['바탕'], requests: ['새명조', '바탕', '돋움'].map(source => ({ source, primary: [] })) };
  const result = resolveHangulFonts(plan, name => name === '돋움');
  expect(result.missing).toEqual(['새명조']);
  expect(result.replace.size).toBe(0);
});

it('ranks by the largest relative width difference without modifying reports', () => {
  setLocale('en');
  const reference = report(face('a'));
  const current = report(face('b', { widths: [103, 200, 300] }), face('c', { widths: [100, 200, 306] }));
  const before = JSON.stringify([reference, current]);
  const [comparison] = compareFontReports(reference, current);
  expect(comparison.status).toBe('warning');
  expect(comparison.suggestion?.target).toBe('c');
  expect(comparison.suggestion?.reason).toContain('2.00%');
  expect(JSON.stringify([reference, current])).toBe(before);
});

it('excludes incompatible, incomplete or poorly matched samples and protects existing aliases', () => {
  const candidate = face('b');
  for (const changes of [{ style: 'italic' as const }, { weight: '700' }, { missingGlyphs: ['한'] },
    { widths: null }, { widths: [106, 200, 300] }, { widths: [NaN, 200, 300] }]) {
    expect(suggestMissingFace(face('a'), [{ ...candidate, ...changes }])).toBeUndefined();
    expect(suggestMissingFace(face('a', changes), [candidate])).toBeUndefined();
  }
  expect(suggestMissingFace(face('a'), [candidate, face('c', { names: ['C', ' A '], weight: '700' })])).toBeUndefined();
  expect(suggestMissingFace(face('a'), [candidate, face('a')])).toBeUndefined();
});

it('renders a read-only bilingual explanation, deduplicates names and identifies unknowns', () => {
  const container = document.createElement('div');
  const root = createRoot(container);
  for (const language of ['ko', 'en'] as const) {
    setLocale(language);
    flushSync(() => root.render(<FontSuggestions missing={['맑은 고딕', ' 맑은 고딕 ', 'Unknown']} />));
    const html = container.innerHTML;
    expect(html.match(/OpenDocs Gothic/g)).toHaveLength(1);
    expect(html).toContain(language === 'ko' ? '자동 적용되지 않습니다' : 'not applied automatically');
    expect(html).toContain(language === 'ko' ? '추천 근거가 부족' : 'No reliable match');
    expect(html).not.toContain('<button');
    flushSync(() => root.render(<FontSuggestions missing={[]} />));
    expect(container.innerHTML).toBe('');
  }
  root.unmount();
});

it('shows the fallback after JSON comparison without adding or replacing a font', async () => {
  setLocale('en');
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
  const prototype = HTMLDialogElement.prototype;
  const { showModal, close } = prototype;
  prototype.showModal = vi.fn();
  prototype.close = vi.fn();
  const container = document.createElement('div');
  const root = createRoot(container);
  const original = getLocalFonts();
  try {
    await act(async () => root.render(<DocumentFonts onClose={() => {}} />));
    const picker = container.querySelector<HTMLInputElement>('input[accept*="json"]')!;
    const reference = report(face('Calibri', { sha256: 'a'.repeat(64), widths: null }));
    Object.defineProperty(picker, 'files', { value: [{ size: 512, text: async () => JSON.stringify(reference) }] });
    await act(async () => { picker.dispatchEvent(new Event('change', { bubbles: true })); });
    expect(container.textContent).toContain('OpenDocs Carlito');
    expect(container.textContent).toContain('fallback list');
    expect(container.textContent).toContain('not applied automatically');
    expect(getLocalFonts()).toBe(original);
  } finally {
    await act(async () => root.unmount());
    Object.assign(prototype, { showModal, close });
    vi.unstubAllGlobals();
  }
});
