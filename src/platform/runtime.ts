export type AppPlatform = 'web' | 'desktop' | 'ios' | 'android';

export function isTauriRuntime(): boolean {
  return typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window;
}

export function detectAppPlatform(env?: {
  tauri?: boolean;
  nativeOS?: string;
  userAgent?: string;
  maxTouchPoints?: number;
}): AppPlatform {
  if (!(env?.tauri ?? isTauriRuntime())) return 'web';

  const os = env?.nativeOS ?? (globalThis as { __OPENDOCS_OS__?: string }).__OPENDOCS_OS__;
  if (os) return os === 'ios' || os === 'android' ? os : 'desktop';

  // Older shells can report desktop Safari on a multi-touch iPad.
  const ua = env?.userAgent ?? globalThis.navigator?.userAgent ?? '';
  const touches = env?.maxTouchPoints ?? globalThis.navigator?.maxTouchPoints ?? 0;
  if (/android/i.test(ua)) return 'android';
  if (/iPhone|iPad|iPod/i.test(ua) || (/Macintosh/i.test(ua) && touches > 1)) return 'ios';
  return 'desktop';
}

export function isIosTauriRuntime(): boolean {
  return detectAppPlatform() === 'ios';
}
