import { useSyncExternalStore } from 'react';
import { getLocalFonts, subscribeFonts } from '../platform/localFonts';

export function useDocumentFonts() {
  return useSyncExternalStore(subscribeFonts, getLocalFonts);
}
