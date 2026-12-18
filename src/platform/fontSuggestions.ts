import { t } from '../i18n';
import { bundledFontFor } from './documentFonts';
import type { FontEvidence } from './fontVerification';
import { fontKey, fontProbeTexts } from './localFonts';

export interface FontSuggestion {
  target: string;
  reason: string;
}

// Read-only advice. Never feed guesses back into the renderer's substitution table.
export function suggestBundledFont(names: readonly string[]): FontSuggestion | undefined {
  for (const name of names) {
    const target = bundledFontFor(name);
    if (target) return { target, reason: t('앱의 기본 대체 목록에 등록된 이름입니다.', 'This name is in the app’s fallback list.') };
  }
  for (const name of names) {
    const key = fontKey(name);
    if (/명조|바탕|myeongjo|batang/.test(key))
      return { target: 'OpenDocs Myeongjo', reason: t('이름에 명조·바탕 계열 표시가 있습니다.', 'The name suggests a Korean serif face.') };
    if (/고딕|돋움|굴림|dotum|gulim|sans kr/.test(key))
      return { target: 'OpenDocs Gothic', reason: t('이름에 고딕·돋움·굴림 계열 표시가 있습니다.', 'The name suggests a Korean sans serif face.') };
  }
}

function usableWidths(face: FontEvidence) {
  const widths = face.widths;
  return !face.missingGlyphs.length && widths?.length === fontProbeTexts.length &&
    widths.every(w => Number.isFinite(w) && w > 0) ? widths : undefined;
}

export function suggestMissingFace(expected: FontEvidence, current: readonly FontEvidence[]): FontSuggestion | undefined {
  if (current.some(face => face.sha256 === expected.sha256 ||
    face.names.some(n => expected.names.some(e => fontKey(e) === fontKey(n))))) return;
  const reference = usableWidths(expected);
  let best: { name: string; difference: number } | undefined;
  if (reference) {
    for (const face of current) {
      if (face.style !== expected.style || face.weight !== expected.weight) continue;
      const widths = usableWidths(face);
      if (!widths) continue;
      const difference = Math.max(...reference.map((w, i) => Math.abs(widths[i] - w) / w));
      // Reject a poor match even if it is the only imported face.
      if (difference <= 0.05 && (!best || difference < best.difference))
        best = { name: face.names[0], difference };
    }
  }
  if (!best) return suggestBundledFont(expected.names);
  const percent = (best.difference * 100).toFixed(2);
  return { target: best.name, reason: t(
    `굵기와 기울임이 같고 32px 예문 폭 차이가 최대 ${percent}%입니다.`,
    `Same weight and style. Sample widths at 32 px differ by up to ${percent}%.`) };
}
