// Keep this module independent of PDF.js, UI and localization. The OCR
// worker, native bridge and PDF writer must enforce the same limits.
export const maxScanLines = 500;
export const maxScanCharacters = 512;

export interface ScanLine {
  text: string;
  x: number;
  y: number;
  w: number;
  h: number;
  confidence?: number;
  vertical?: boolean;
}

export function scanLineError(value: unknown): 'invalid' | 'limit' | undefined {
  if (!Array.isArray(value)) return 'invalid';
  if (value.length > maxScanLines) return 'limit';
  for (const line of value) {
    if (!line || typeof line !== 'object' || typeof line.text !== 'string') return 'invalid';
    const {text, x, y, w, h} = line;
    if (text.length > maxScanCharacters) return 'limit';
    if (!text.trim() || /[\r\n\t]/.test(text) || ![x,y,w,h].every(Number.isFinite) ||
        x < 0 || y < 0 || w <= 0 || h <= 0 || x+w > 1.000001 || y+h > 1.000001) return 'invalid';
  }
}
