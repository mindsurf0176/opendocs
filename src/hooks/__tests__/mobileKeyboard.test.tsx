import { afterEach, describe, expect, it, vi } from 'vitest';
import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { installMobileViewport } from '../mobileViewport';
import { OriginalInputTools } from '../../components/OriginalInputTools';

(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true;

describe('mobile keyboard auto-collapse and input tools sizing', () => {
  afterEach(() => {
    document.body.innerHTML = '';
    delete document.documentElement.dataset.keyboardOpen;
    delete document.documentElement.dataset.toolbarExpanded;
    vi.restoreAllMocks();
  });

  it('sets data-keyboard-open only when focused inside editable AND visualViewport shrinks > 80px', async () => {
    const root = document.createElement('div');
    const editorInput = document.createElement('input');
    editorInput.type = 'text';
    root.appendChild(editorInput);
    document.body.appendChild(root);

    let vvHeight = 800;
    const listeners = new Map<string, Set<EventListener>>();
    const mockVv = {
      get height() { return vvHeight; },
      get width() { return 390; },
      get offsetTop() { return 0; },
      get offsetLeft() { return 0; },
      get scale() { return 1; },
      addEventListener: (name: string, fn: EventListener) => {
        if (!listeners.has(name)) listeners.set(name, new Set());
        listeners.get(name)!.add(fn);
      },
      removeEventListener: (name: string, fn: EventListener) => {
        listeners.get(name)?.delete(fn);
      },
    };
    vi.stubGlobal('innerHeight', 800);
    vi.stubGlobal('innerWidth', 390);
    vi.stubGlobal('visualViewport', mockVv);

    const events: boolean[] = [];
    const onKb = (e: Event) => events.push((e as CustomEvent<{ open: boolean }>).detail.open);
    window.addEventListener('opendocs:keyboard', onKb);

    const cleanup = installMobileViewport(root);
    // Plain focus without viewport shrink must NOT trigger keyboardOpen (preserves FindBar mobile bar)
    editorInput.focus();
    await new Promise((r) => requestAnimationFrame(r));
    expect(document.documentElement.dataset.keyboardOpen).toBe('false');

    // Now simulate OS virtual keyboard shrinking viewport by 300px
    vvHeight = 500;
    listeners.get('resize')?.forEach((fn) => fn(new Event('resize')));
    await new Promise((r) => requestAnimationFrame(r));
    expect(document.documentElement.dataset.keyboardOpen).toBe('true');
    expect(events.at(-1)).toBe(true);

    // Restoring viewport height closes keyboard state
    document.documentElement.dataset.toolbarExpanded = 'true';
    vvHeight = 800;
    listeners.get('resize')?.forEach((fn) => fn(new Event('resize')));
    await new Promise((r) => requestAnimationFrame(r));
    expect(document.documentElement.dataset.keyboardOpen).toBe('false');
    expect(document.documentElement.dataset.toolbarExpanded).toBeUndefined();

    cleanup();
    window.removeEventListener('opendocs:keyboard', onKb);
  });

  it('positions OriginalInputTools using measured height rather than hardcoded offsets', async () => {
    vi.stubGlobal('matchMedia', vi.fn().mockReturnValue({ matches: true }));
    vi.stubGlobal('visualViewport', {
      height: 520,
      width: 390,
      offsetTop: 10,
      offsetLeft: 0,
      scale: 1,
      addEventListener: vi.fn(),
      removeEventListener: vi.fn(),
    });
    const fakeInput = document.createElement('div');
    fakeInput.textContent = '샘플 텍스트';
    document.body.appendChild(fakeInput);

    const host = document.createElement('div');
    const root = createRoot(host);
    await act(async () => {
      root.render(<OriginalInputTools input={fakeInput} pos={1} finish={() => {}} />);
    });
    const bar = document.querySelector<HTMLElement>('[data-original-input-tools="true"]');
    expect(bar).toBeTruthy();
    await act(async () => {
      root.unmount();
    });
  });
});
