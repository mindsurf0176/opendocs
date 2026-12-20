import { useSyncExternalStore } from 'react';
import { getPreviewFontVersion, subscribePreviewFonts } from '../platform/fontComparison';

export function useFontPreviewVersion(): number {
  return useSyncExternalStore(subscribePreviewFonts, getPreviewFontVersion, () => 0);
}
