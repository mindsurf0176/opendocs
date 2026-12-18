import { suggestMissingFace, type FontSuggestion } from './fontSuggestions';
import { t } from '../i18n';
import { activateFont, fontKey, fontProbeTexts, getLocalFonts, verifyLocalFont, type LocalFont } from './localFonts';

export const maxFontReportBytes = 256 * 1024;
export interface FontEvidence {
  names: string[];
  weight: string;
  style: 'normal' | 'italic';
  sha256: string;
  version: string | null;
  postscriptName: string | null;
  missingGlyphs: string[];
  widths: number[] | null;
}
export interface FontReport {
  schema: 'opendocs-fonts-v1';
  fontSizePx: 32;
  samples: string[];
  fonts: FontEvidence[];
}

/** Browser CSS pixels, no document text or font bytes are exported. */
export async function measureFont(font: LocalFont): Promise<number[] | null> {
  await activateFont(font);
  try {
    const ctx = document.createElement('canvas').getContext('2d');
    if (!ctx) return null;
    ctx.font = `${font.style} ${font.weight} 32px "${font.family}"`;
    ctx.direction = 'ltr';
    ctx.fontKerning = 'normal';
    const widths = fontProbeTexts.map(text => ctx.measureText(text).width);
    return widths.every(width => Number.isFinite(width) && width > 0) ? widths : null;
  } catch { return null; }
}

export async function createFontReport(): Promise<FontReport> {
  const fonts: FontEvidence[] = [];
  for (const entry of getLocalFonts()) {
    const font = await verifyLocalFont(entry);
    fonts.push({ names: font.names, weight: font.weight, style: font.style, sha256: font.id,
      version: font.version ?? null, postscriptName: font.postscriptName ?? null,
      missingGlyphs: font.missingProbeGlyphs ?? [], widths: await measureFont(font) });
  }
  return { schema: 'opendocs-fonts-v1', fontSizePx: 32, samples: [...fontProbeTexts], fonts };
}

export function parseFontReport(text: string): FontReport {
  const invalid = () => { throw Error('지원하지 않거나 손상된 글꼴 검증 JSON입니다.'); };
  if (new TextEncoder().encode(text).byteLength > maxFontReportBytes) invalid();
  let value: unknown;
  try { value = JSON.parse(text); } catch { return invalid(); }
  if (!value || typeof value !== 'object') return invalid();
  const report = value as Partial<FontReport>;
  const strings = (v: unknown, max: number): v is string[] => Array.isArray(v) && v.length <= max &&
    v.every(s => typeof s === 'string' && !!s.trim() && s.length <= 256 && !/[\p{Cc}]/u.test(s));
  if (report.schema !== 'opendocs-fonts-v1' || report.fontSizePx !== 32 ||
      JSON.stringify(report.samples) !== JSON.stringify(fontProbeTexts) || !Array.isArray(report.fonts) || report.fonts.length > 24)
    return invalid();
  const hashes = new Set<string>();
  for (const f of report.fonts) {
    if (!f || typeof f !== 'object' || !strings(f.names, 12) || !f.names.length ||
        typeof f.weight !== 'string' || !/^(?:[1-9]\d{0,2}|1000)$/.test(f.weight) ||
        !['normal', 'italic'].includes(f.style) || typeof f.sha256 !== 'string' || !/^[a-f0-9]{64}$/.test(f.sha256) ||
        hashes.has(f.sha256) || !strings(f.missingGlyphs, 256) ||
        ![f.version, f.postscriptName].every(v => v === null || (typeof v === 'string' && !!v.trim() && v.length <= 256 && !/[\p{Cc}]/u.test(v))) ||
        !(f.widths === null || (Array.isArray(f.widths) && f.widths.length === fontProbeTexts.length &&
          f.widths.every(w => typeof w === 'number' && Number.isFinite(w) && w > 0 && w < 1e6)))) return invalid();
    hashes.add(f.sha256);
  }
  return report as FontReport;
}

export interface FontComparison { name: string; status: 'same' | 'warning'; details: string[]; suggestion?: FontSuggestion }
/** The imported report is a user-selected reference, not proof of the original document's font. */
export function compareFontReports(reference: FontReport, current: FontReport): FontComparison[] {
  return reference.fonts.map(expected => {
    const name = `${expected.names[0]} · ${expected.weight}${expected.style === 'italic' ? t(' 기울임', ' italic') : ''}`;
    const candidates = current.fonts.filter(actual => actual.weight === expected.weight && actual.style === expected.style &&
      actual.names.some(n => expected.names.some(e => fontKey(e) === fontKey(n))));
    const actual = candidates.find(f => f.sha256 === expected.sha256) ?? candidates[0];
    if (!actual) return { name, status: 'warning', suggestion: suggestMissingFace(expected, current.fonts),
      details: [t('추가한 글꼴 중 이름·굵기·기울임이 같은 글꼴이 없습니다. 대체 글꼴로 표시될 수 있습니다.',
        'No added font matches the name, weight and style. A fallback font may be displayed.')] };
    const details: string[] = [];
    if (actual.sha256 !== expected.sha256) details.push(t('같은 이름의 다른 파일입니다. SHA-256 지문이 다릅니다.',
      'Different files share this name. Their SHA-256 fingerprints differ.'));
    if (actual.version === null || expected.version === null) details.push(t('파일에 버전 정보가 없어 버전 비교를 확인할 수 없습니다.',
      'Version information is missing. Versions cannot be compared.'));
    else if (actual.version !== expected.version) details.push(t(`버전 불일치: 기준 ${expected.version} / 이 기기 ${actual.version}`,
      `The reference version is ${expected.version}. This device has ${actual.version}.`));
    if (actual.missingGlyphs.length || expected.missingGlyphs.length)
      details.push(t('측정 문구의 일부 글자가 파일에 없습니다. 해당 폭에는 대체 글꼴이 포함될 수 있습니다.',
      'Some sample glyphs are missing. Widths may include fallback fonts.'));
    if (!actual.widths || !expected.widths) details.push(t('글자 폭을 측정하지 못해 기기 간 폭을 비교할 수 없습니다.',
      'Widths could not be measured for comparison.'));
    else {
      const delta = Math.max(...actual.widths.map((width, i) => Math.abs(width - expected.widths![i])));
      if (delta > 0.05) details.push(t(`32px 측정 문구 폭이 최대 ${delta.toFixed(3)}px 다릅니다. 줄바꿈을 확인하세요.`,
      `Sample widths at 32 px differ by up to ${delta.toFixed(3)} px. Check line breaks.`));
    }
    return { name, status: details.length ? 'warning' : 'same',
      details: details.length ? details : [t('파일 지문과 측정 문구 폭이 기준과 같습니다 (폭 허용 오차 0.05px). 전체 문서 배치는 별도 확인이 필요합니다.',
      'Fingerprint and sample widths match within 0.05 px. Check the document layout separately.')] };
  });
}
