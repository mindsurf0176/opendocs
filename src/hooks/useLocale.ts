import { useEffect, useSyncExternalStore } from 'react';
import { localeSnapshot, subscribeLocale, t } from '../i18n';

export function useLocale(): void {
  const current = useSyncExternalStore(subscribeLocale, localeSnapshot, localeSnapshot);
  useEffect(() => {
    document.documentElement.lang = t('ko', 'en');
  }, [current]);
}
