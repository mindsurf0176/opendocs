import { useEffect, useSyncExternalStore } from 'react';
import { detectAppPlatform } from './platform/runtime';

export type Locale = 'ko' | 'en' | 'system';
const key = 'opendocs.locale';
const listeners = new Set<() => void>();

function initialLocale(): Locale {
  try {
    const saved = globalThis.localStorage?.getItem(key);
    if (saved === 'ko' || saved === 'en' || saved === 'system') return saved;
  } catch {
    // Private browsing can block storage.
  }
  const platform = detectAppPlatform();
  return platform === 'ios' || platform === 'android' ? 'system' : 'ko';
}

let locale = initialLocale();

export function getLocale(): Locale {
  return locale;
}

export function isEnglish(): boolean {
  return locale === 'system' ? /^en(?:-|$)/i.test(globalThis.navigator?.language ?? '') : locale === 'en';
}

export function t(ko: string, en: string): string {
  return isEnglish() ? en : ko;
}

function notify() {
  listeners.forEach(listener => listener());
}

export function setLocale(value: Locale) {
  locale = value;
  try {
    globalThis.localStorage?.setItem(key, value);
  } catch {
    // Keep the selection for this session.
  }
  notify();
}

function subscribe(listener: () => void) {
  listeners.add(listener);
  if (listeners.size === 1) window.addEventListener('languagechange', notify);
  return () => {
    listeners.delete(listener);
    if (!listeners.size) window.removeEventListener('languagechange', notify);
  };
}

function snapshot() {
  return locale + ':' + t('ko', 'en');
}

export function useLocale(): void {
  const current = useSyncExternalStore(subscribe, snapshot, snapshot);
  useEffect(() => {
    document.documentElement.lang = t('ko', 'en');
  }, [current]);
}
