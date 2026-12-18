import * as pdfjsLib from 'pdfjs-dist';
import type { PDFPageProxy } from 'pdfjs-dist';
import type { TextItem } from 'pdfjs-dist/types/src/display/api';

export interface ComputedSpanBox {
  str: string;
  family?: string;
  left: number;
  top: number;
  fontSize: number;
  width: number;
  angle: number;
  dir: 'ltr' | 'rtl' | 'ttb';
  vertical: boolean;
}

export interface PdfTextStyleMeta {
  fontFamily?: string;
  ascent?: number;
  descent?: number;
  vertical?: boolean;
}

export function computeTextSpanBox(
  rawItem: TextItem,
  viewport: { transform: number[]; scale: number },
  style: PdfTextStyleMeta | undefined,
  userUnit = 1,
): ComputedSpanBox {
  const tx = pdfjsLib.Util.transform(viewport.transform, rawItem.transform);
  const vpScale = Number.isFinite(viewport.scale) && viewport.scale > 0 ? viewport.scale : 1;
  const det = tx[0] * tx[3] - tx[1] * tx[2];
  const normX = Math.hypot(tx[0], tx[1]) || 1;
  const perpHeight = Math.abs(det) / normX;
  const fallbackH = Math.hypot(tx[2], tx[3]) || 12 * vpScale;
  const fontHeight = Number.isFinite(perpHeight) && perpHeight > 0.5 ? perpHeight : fallbackH;

  const vertical = Boolean(style?.vertical || rawItem.dir === 'ttb');
  const angle = Math.atan2(tx[1], tx[0]) + (vertical ? Math.PI / 2 : 0);
  const ascent = typeof style?.ascent === 'number' && Number.isFinite(style.ascent) && style.ascent > 0 && style.ascent <= 1.25
    ? style.ascent
    : 0.88;
  const descent = typeof style?.descent === 'number' && Number.isFinite(style.descent) && style.descent <= 0 && style.descent >= -0.45
    ? -style.descent
    : 0.12;
  const lineBoxHeight = Math.max(1, fontHeight * (ascent + descent));
  // In standard upright PDF->viewport transforms, Y flips so det < 0.
  const flipSign = det > 0 ? -1 : 1;
  const baselineOffset = fontHeight * ascent * flipSign;
  const rawSpan = vertical ? rawItem.height : rawItem.width;
  const width = Math.max(1, rawSpan * vpScale * (userUnit || 1));

  return {
    str: rawItem.str,
    family: style?.fontFamily,
    left: tx[4] + Math.sin(angle) * baselineOffset,
    top: tx[5] - Math.cos(angle) * baselineOffset,
    angle,
    fontSize: lineBoxHeight,
    width,
    dir: vertical ? 'ttb' : rawItem.dir === 'rtl' ? 'rtl' : 'ltr',
    vertical,
  };
}

interface GlyphOpRun {
  text: string;
  cumulative: number[];
}

export async function extractPageGlyphAdvances(
  page: PDFPageProxy,
  spans: ReadonlyArray<{ str: string }>,
): Promise<Map<number, number[]>> {
  const result = new Map<number, number[]>();
  if (!spans.length) return result;
  try {
    const ops = await page.getOperatorList();
    const { OPS } = pdfjsLib;
    const stateStack: Array<{ charSpacing: number; wordSpacing: number; hScale: number; fontSize: number }> = [];
    let state = { charSpacing: 0, wordSpacing: 0, hScale: 1, fontSize: 12 };
    const opRuns: GlyphOpRun[] = [];

    for (let i = 0; i < ops.fnArray.length; i++) {
      const fn = ops.fnArray[i];
      const args = ops.argsArray[i];
      if (fn === OPS.save) {
        stateStack.push({ ...state });
      } else if (fn === OPS.restore) {
        state = stateStack.pop() ?? state;
      } else if (fn === OPS.setCharSpacing && typeof args?.[0] === 'number') {
        state.charSpacing = args[0];
      } else if (fn === OPS.setWordSpacing && typeof args?.[0] === 'number') {
        state.wordSpacing = args[0];
      } else if (fn === OPS.setHScale && typeof args?.[0] === 'number') {
        state.hScale = (args[0] || 100) / 100;
      } else if (fn === OPS.setFont && typeof args?.[1] === 'number') {
        state.fontSize = Math.abs(args[1]) || 12;
      } else if ((fn === OPS.showText || fn === OPS.showSpacedText) && Array.isArray(args?.[0])) {
        const glyphs = args[0] as Array<number | { unicode?: string; width?: number; isSpace?: boolean }>;
        let text = '';
        const positions: number[] = [0];
        let cursor = 0;
        let pendingKerning = 0;
        for (const entry of glyphs) {
          if (typeof entry === 'number') {
            pendingKerning += (-entry / 1000) * state.fontSize * state.hScale;
            continue;
          }
          if (!entry || typeof entry !== 'object') continue;
          const unicode = typeof entry.unicode === 'string' ? entry.unicode : '';
          const advance = ((entry.width ?? 500) / 1000) * state.fontSize * state.hScale
            + state.charSpacing * state.hScale
            + (entry.isSpace ? state.wordSpacing * state.hScale : 0);
          cursor += pendingKerning;
          pendingKerning = 0;
          if (!unicode) {
            cursor += advance;
            continue;
          }
          text += unicode;
          const startPos = cursor;
          cursor += advance;
          for (let c = 0; c < unicode.length; c++) {
            positions.push(startPos + ((c + 1) / unicode.length) * advance);
          }
        }
        const total = Math.max(cursor, positions[positions.length - 1] || 0);
        if (text && total > 0 && positions.length === text.length + 1) {
          opRuns.push({
            text,
            cumulative: positions.map((p) => Math.max(0, Math.min(1, p / total))),
          });
        }
      }
    }

    if (!opRuns.length) return result;
    const norm = (s: string) => s.normalize('NFKC').replace(/\s+/g, '');
    let opCursor = 0;
    for (let sIdx = 0; sIdx < spans.length && opCursor < opRuns.length; sIdx++) {
      const target = norm(spans[sIdx].str);
      if (!target) continue;
      for (let probe = opCursor; probe < Math.min(opRuns.length, opCursor + 8); probe++) {
        if (norm(opRuns[probe].text) === target && opRuns[probe].text.length === spans[sIdx].str.length) {
          result.set(sIdx, opRuns[probe].cumulative);
          opCursor = probe + 1;
          break;
        }
      }
    }
  } catch {
    // Fall back safely to Canvas measureText if operator list inspection fails.
  }
  return result;
}
