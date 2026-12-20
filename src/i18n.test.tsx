import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

beforeEach(() => {
  vi.resetModules();
  const data = new Map<string, string>();
  vi.stubGlobal('localStorage', {
    getItem: (key: string) => data.get(key) ?? null,
    setItem: (key: string, value: string) => data.set(key, value),
  });
  vi.spyOn(navigator, 'language', 'get').mockReturnValue('en-US');
});

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  document.documentElement.lang = 'ko';
});

it.each(['ios', 'android', 'desktop', 'web'])('defaults to English only on English mobile shells (%s)', async platform => {
  if (platform !== 'web') vi.stubGlobal('__TAURI_INTERNALS__', {});
  vi.stubGlobal('__OPENDOCS_OS__', platform);
  const { isEnglish } = await import('./i18n');
  expect(isEnglish()).toBe(['ios', 'android'].includes(platform));
});

it('restores an explicit choice and handles unavailable storage', async () => {
  const { setLocale } = await import('./i18n');
  setLocale('en');
  vi.resetModules();
  const next = await import('./i18n');
  expect(next.isEnglish()).toBe(true);
  vi.spyOn(localStorage, 'setItem').mockImplementation(() => { throw new Error('blocked'); });
  next.setLocale('ko');
  expect(next.isEnglish()).toBe(false);
});

it('updates both home layouts and follows system changes without replacing inputs or touching recents', async () => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
  const { useLocale } = await import('./hooks/useLocale');
  const { WelcomeView } = await import('./components/WelcomeView');
  const { FindBar } = await import('./components/FindBar');
  const action = vi.fn();
  const host = document.createElement('div');
  const root = createRoot(host);
  function App() {
    useLocale();
    return <>
      <WelcomeView recentDocs={[{ id: 'a', name: '파일 열기.docx', format: 'docx', updatedAt: 1, version: 1, fileSize: 12, versions: [] }]}
        prefs={{ hidden: false, days: 0 }} onPreferences={action} onPickFiles={action}
        onOpenRecent={action} onDeleteRecent={action} onCreateSample={action} busy={false} picking={false} />
      <FindBar open onClose={action} query="문서" onQueryChange={action} matchCount={0}
        activeMatchIndex={0} onPrev={action} onNext={action} />
    </>;
  }
  try {
    act(() => root.render(<App />));
    const selectors = host.querySelectorAll<HTMLSelectElement>('select[aria-label="언어"]');
    expect(selectors.length).toBe(2);
    const input = host.querySelector<HTMLInputElement>('input[type=text]')!;
    const change = (index: number, value: string) => act(() => {
      selectors[index].value = value;
      selectors[index].dispatchEvent(new Event('change', { bubbles: true }));
    });
    change(0, 'en');
    expect(document.documentElement.lang).toBe('en');
    expect(selectors[1].value).toBe('en');
    expect(host.textContent).toContain('Word document');
    expect(host.textContent).toContain('파일 열기.docx');
    expect(input.placeholder).toBe('Find in document…');
    change(1, 'system');
    vi.spyOn(navigator, 'language', 'get').mockReturnValue('ko-KR');
    act(() => { window.dispatchEvent(new Event('languagechange')); });
    expect(document.documentElement.lang).toBe('ko');
    expect(host.querySelector('input[type=text]')).toBe(input);
    expect(input.value).toBe('문서');
    expect(action).not.toHaveBeenCalled();
  } finally {
    act(() => root.unmount());
  }
});
