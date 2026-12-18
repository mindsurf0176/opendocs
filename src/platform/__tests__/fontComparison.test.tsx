import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { DocumentFonts } from '../../components/DocumentFonts';
import { serializeDocx } from '../../formats/docx';
import { openDocumentFromBytes } from '../../formats';
import {
  clearPreviewFontOverrides,
  getPreviewFontOverrides,
  inspectActiveDocumentFonts,
  measureSubstituteMetrics,
  setPreviewFontOverride,
} from '../fontComparison';
import { getLocalFonts } from '../localFonts';

describe('font compatibility comparison', () => {
  afterEach(() => {
    clearPreviewFontOverrides();
    vi.unstubAllGlobals();
  });

  it('inspects fonts from an open DOCX package and measures metrics without mutating localFonts', async () => {
    const originalCatalog = getLocalFonts();
    const bytes = await serializeDocx('<p style="font-family:함초롬바탕">가나다라 계약서 본문</p>');
    const doc = await openDocumentFromBytes('sample.docx', bytes);
    const list = await inspectActiveDocumentFonts(doc);
    expect(Array.isArray(list)).toBe(true);
    const metrics = measureSubstituteMetrics('함초롬바탕', 'OpenDocs Myeongjo', '계약서 본문 테스트 1234', 16, 200);
    expect(metrics.beforeWidthPx).toBeGreaterThan(0);
    expect(metrics.afterWidthPx).toBeGreaterThan(0);
    expect(metrics.beforeLines).toBeGreaterThanOrEqual(1);
    expect(getLocalFonts()).toBe(originalCatalog);
  });

  it('toggles non-destructive live preview overrides in DocumentFonts UI', async () => {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    const prototype = HTMLDialogElement.prototype;
    const { showModal, close } = prototype;
    prototype.showModal = vi.fn();
    prototype.close = vi.fn();

    const container = document.createElement('div');
    const root = createRoot(container);
    try {
      await act(async () => root.render(<DocumentFonts onClose={() => {}} />));
      expect(container.querySelector('[data-testid="font-live-compare"]')).not.toBeNull();
      const applyBtn = container.querySelector<HTMLButtonElement>('[data-testid="font-preview-apply"]')!;
      await act(async () => { applyBtn.click(); });
      expect(getPreviewFontOverrides().length).toBe(1);
      await act(async () => { applyBtn.click(); });
      expect(getPreviewFontOverrides().length).toBe(0);
      setPreviewFontOverride('함초롬바탕', 'OpenDocs Myeongjo');
      expect(getPreviewFontOverrides()).toHaveLength(1);
      clearPreviewFontOverrides();
      expect(getPreviewFontOverrides()).toHaveLength(0);
    } finally {
      await act(async () => root.unmount());
      Object.assign(prototype, { showModal, close });
    }
  });
});
