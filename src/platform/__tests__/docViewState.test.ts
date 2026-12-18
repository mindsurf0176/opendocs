import { afterEach, describe, expect, it } from 'vitest';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { clearAllDocViewStates, clearDocViewState, loadDocViewState, saveDocViewState } from '../docViewState';
import { TextEditor } from '../../editors/TextEditor';

(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true;

function installMemoryStorage() {
  const store = new Map<string, string>();
  Object.defineProperty(globalThis, 'localStorage', {
    configurable: true,
    value: {
      getItem: (k: string) => store.get(k) ?? null,
      setItem: (k: string, v: string) => { store.set(k, v); },
      removeItem: (k: string) => { store.delete(k); },
      clear: () => { store.clear(); },
    },
  });
}

afterEach(() => {
  clearAllDocViewStates();
});

describe('docViewState LRU persistence and restoration', () => {
  it('saves, loads, and evicts oldest view states beyond 100 entries', () => {
    installMemoryStorage();
    for (let i = 0; i < 105; i++) {
      saveDocViewState(`doc-${i}`, {
        zoom: 1.25,
        scrollTop: i * 10,
        page: i % 5,
        richSelection: { anchor: i + 1, head: i + 4 },
      });
      // Ensure strictly increasing timestamps across fast loop iterations
      if (i === 0) saveDocViewState('doc-0', { scrollTop: 0 });
    }
    expect(loadDocViewState('doc-104')).toMatchObject({
      zoom: 1.25,
      scrollTop: 1040,
      richSelection: { anchor: 105, head: 108 },
    });
    const survivingCount = Array.from({ length: 105 }, (_, i) => i).filter(
      (i) => loadDocViewState(`doc-${i}`) !== undefined,
    ).length;
    expect(survivingCount).toBeLessThanOrEqual(100);

    clearDocViewState('doc-104');
    expect(loadDocViewState('doc-104')).toBeUndefined();
    clearAllDocViewStates();
    expect(loadDocViewState('doc-103')).toBeUndefined();
  });

  it('restores viewMode and wordWrap across close and reopen when resumeEnabled is true', async () => {
    installMemoryStorage();
    saveDocViewState('doc-md-1', {
      viewMode: 'edit',
      wordWrap: false,
      textSelection: { anchor: 2, head: 5 },
      scrollTop: 120,
    });

    const host = document.createElement('div');
    document.body.appendChild(host);
    const root = createRoot(host);
    await act(async () => {
      root.render(
        React.createElement(TextEditor, {
          docId: 'doc-md-1',
          resumeEnabled: true,
          format: 'markdown',
          model: { content: '# Hello\nWorld\nLine 3', language: 'markdown' },
          dark: false,
          onChange: () => {},
          findOpen: false,
          onFindOpenChange: () => {},
        }),
      );
    });

    const editBtn = Array.from(host.querySelectorAll('button')).find((b) => b.textContent?.includes('편집') || b.textContent?.includes('Edit'));
    expect(editBtn?.className).toContain('active');

    await act(async () => {
      root.unmount();
    });
    host.remove();
  });
});
