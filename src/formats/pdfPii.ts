import { t } from '../i18n';
import { compactText } from './pdfText';

export type PiiCategory = 'rrn' | 'phone' | 'email' | 'card' | 'bizno' | 'account' | 'custom';

export interface RedactionBox {
  id: string;
  pageIndex: number;
  /** Normalized 0..1 coordinates on the visible upright page. */
  x: number;
  y: number;
  w: number;
  h: number;
  category?: PiiCategory;
  matchedText?: string;
}

export interface PiiTextMatch {
  start: number;
  end: number;
  category: PiiCategory;
  matchedText: string;
}

export interface PiiScanOptions {
  categories?: ReadonlyArray<PiiCategory>;
  customTerms?: ReadonlyArray<string>;
}

export function piiCategoryLabel(category: PiiCategory): string {
  switch (category) {
    case 'rrn': return t('주민등록번호', 'National ID (RRN)');
    case 'phone': return t('전화번호', 'Phone');
    case 'email': return t('이메일', 'Email');
    case 'card': return t('카드번호', 'Card');
    case 'bizno': return t('사업자등록번호', 'Business Reg. No.');
    case 'account': return t('계좌번호', 'Bank Account');
    case 'custom': return t('지정 문구', 'Custom');
  }
}

function luhnValid(digits: string): boolean {
  if (digits.length < 13 || digits.length > 19) return false;
  let sum = 0;
  let dbl = false;
  for (let i = digits.length - 1; i >= 0; i--) {
    let n = digits.charCodeAt(i) - 48;
    if (n < 0 || n > 9) return false;
    if (dbl) {
      n *= 2;
      if (n > 9) n -= 9;
    }
    sum += n;
    dbl = !dbl;
  }
  return sum % 10 === 0;
}

function validBizNo(digits: string): boolean {
  if (digits.length !== 10) return false;
  const weights = [1, 3, 7, 1, 3, 7, 1, 3, 5];
  let sum = 0;
  for (let i = 0; i < 9; i++) sum += Number(digits[i]) * weights[i];
  sum += Math.floor((Number(digits[8]) * 5) / 10);
  const check = (10 - (sum % 10)) % 10;
  return check === Number(digits[9]);
}

function validRrn(raw: string): boolean {
  const digits = raw.replace(/\D/g, '');
  if (digits.length !== 13) return false;
  const month = Number(digits.slice(2, 4));
  const day = Number(digits.slice(4, 6));
  const gender = Number(digits[6]);
  if (month < 1 || month > 12 || day < 1 || day > 31 || gender < 1 || gender > 8) return false;
  const maxDay = month === 2 ? 29 : [4, 6, 9, 11].includes(month) ? 30 : 31;
  return day <= maxDay;
}

export function detectPdfPiiInText(text: string, options: PiiScanOptions = {}): PiiTextMatch[] {
  const active = new Set<PiiCategory>(options.categories?.length
    ? options.categories
    : ['rrn', 'phone', 'email', 'card', 'bizno', 'account']);
  const candidates: PiiTextMatch[] = [];

  const pushMatches = (
    regex: RegExp,
    category: PiiCategory,
    validate?: (matched: string, full: string, index: number) => boolean,
  ) => {
    for (const match of text.matchAll(regex)) {
      const matchedText = match[0];
      const start = match.index ?? -1;
      if (start < 0 || !matchedText.trim()) continue;
      if (validate && !validate(matchedText, text, start)) continue;
      candidates.push({ start, end: start + matchedText.length, category, matchedText });
    }
  };

  if (active.has('rrn')) {
    pushMatches(/(?<!\d)\d{6}\s*[-\u2013\u2014]?\s*[1-8]\d{6}(?!\d)/g, 'rrn', validRrn);
  }
  if (active.has('card')) {
    pushMatches(/(?<!\d)(?:\d{4}[-\s]?){3}\d{4}(?!\d)/g, 'card', (m) => luhnValid(m.replace(/\D/g, '')));
  }
  if (active.has('bizno')) {
    pushMatches(/(?<!\d)\d{3}-\d{2}-\d{5}(?!\d)/g, 'bizno', (m) => validBizNo(m.replace(/\D/g, '')));
  }
  if (active.has('phone')) {
    pushMatches(
      /(?<!\d)(?:\+82[-\s]?10|01[016789]|02|0[3-6][1-5]|070|080|1[568]\d{2})[-\s.]\d{3,4}[-\s.]\d{4}(?!\d)/g,
      'phone',
    );
  }
  if (active.has('email')) {
    pushMatches(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, 'email');
  }
  if (active.has('account')) {
    pushMatches(/(?<!\d)\d{3,4}-\d{2,6}-\d{4,7}(?:-\d{1,3})?(?!\d)/g, 'account', (m, full, idx) => {
      // Avoid double-classifying phones or RRNs as accounts
      if (/^01[016789]-/.test(m) || validRrn(m)) return false;
      const windowText = full.slice(Math.max(0, idx - 24), Math.min(full.length, idx + m.length + 24));
      return m.split('-').length >= 3 || /계좌|은행|입금|송금|예금주|account|bank/i.test(windowText);
    });
  }
  for (const term of options.customTerms ?? []) {
    const clean = term.trim();
    if (!clean) continue;
    const escaped = clean.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    pushMatches(new RegExp(escaped, 'giu'), 'custom');
  }

  // Also check space-stripped compact text for split PDF runs (e.g. "9 0 0 1 0 1 - 1 2 3 4 5 6 7")
  const folded = compactText(text);
  if (folded.length && (options.customTerms?.length ?? 0) > 0) {
    // Only add custom terms on compact form if exact scan missed due to split glyphs
    for (const term of options.customTerms ?? []) {
      const target = compactText(term).toLowerCase();
      if (!target) continue;
      const lowerFolded = folded.toLowerCase();
      if (!lowerFolded.includes(target)) continue;
      // Map non-whitespace character offsets back to `text`
      const nonWsIndices: number[] = [];
      for (let i = 0; i < text.length; i++) {
        if (!/\s/u.test(text[i])) nonWsIndices.push(i);
      }
      const noWs = nonWsIndices.map(i => text[i]).join('');
      const normNoWs = noWs.normalize('NFKC').toLowerCase();
      if (normNoWs.length === nonWsIndices.length) {
        let pos = normNoWs.indexOf(target);
        while (pos >= 0) {
          const start = nonWsIndices[pos];
          const end = nonWsIndices[pos + target.length - 1] + 1;
          candidates.push({ start, end, category: 'custom', matchedText: text.slice(start, end) });
          pos = normNoWs.indexOf(target, pos + target.length);
        }
      }
    }
  }

  // Deduplicate overlapping ranges preferring higher-specificity categories
  const priority: Record<PiiCategory, number> = {
    rrn: 7,
    card: 6,
    bizno: 5,
    email: 4,
    phone: 3,
    account: 2,
    custom: 1,
  };
  candidates.sort((a, b) => a.start - b.start || priority[b.category] - priority[a.category] || (b.end - b.start) - (a.end - a.start));
  const accepted: PiiTextMatch[] = [];
  for (const cand of candidates) {
    const overlaps = accepted.some(prev => !(cand.end <= prev.start || cand.start >= prev.end));
    if (!overlaps) accepted.push(cand);
  }
  return accepted;
}

export interface NormalizedSpanBox {
  str: string;
  /** Normalized 0..1 coordinates on visible upright page */
  x: number;
  y: number;
  w: number;
  h: number;
}

export function detectPdfPiiOnPage(
  spans: ReadonlyArray<NormalizedSpanBox>,
  pageIndex: number,
  options: PiiScanOptions = {},
): RedactionBox[] {
  if (!spans.length) return [];
  const joined = spans.map(s => s.str).join(' ');
  const matches = detectPdfPiiInText(joined, options);
  if (!matches.length) return [];

  const boxes: RedactionBox[] = [];
  const spanRanges: Array<{ start: number; end: number; span: NormalizedSpanBox }> = [];
  let cursor = 0;
  for (const span of spans) {
    const start = cursor;
    const end = start + span.str.length;
    spanRanges.push({ start, end, span });
    cursor = end + 1;
  }

  matches.forEach((m, idx) => {
    const rects: Array<{ x: number; y: number; w: number; h: number }> = [];
    for (const { start, end, span } of spanRanges) {
      if (end <= m.start || start >= m.end || !span.str.length) continue;
      const localStart = Math.max(0, m.start - start) / span.str.length;
      const localEnd = Math.min(span.str.length, m.end - start) / span.str.length;
      if (localEnd <= localStart) continue;
      rects.push({
        x: Math.max(0, span.x + localStart * span.w),
        y: Math.max(0, span.y),
        w: Math.max(0.004, (localEnd - localStart) * span.w),
        h: Math.max(0.008, span.h),
      });
    }
    if (!rects.length) return;
    // Merge rects on the same horizontal row, otherwise keep separate boxes per wrapped line
    const grouped: Array<{ x: number; y: number; w: number; h: number }> = [];
    for (const r of rects) {
      const last = grouped[grouped.length - 1];
      if (last && Math.abs(last.y - r.y) <= Math.max(last.h, r.h) * 0.6) {
        const right = Math.max(last.x + last.w, r.x + r.w);
        const bottom = Math.max(last.y + last.h, r.y + r.h);
        last.x = Math.min(last.x, r.x);
        last.y = Math.min(last.y, r.y);
        last.w = right - last.x;
        last.h = bottom - last.y;
      } else {
        grouped.push({ ...r });
      }
    }
    grouped.forEach((rect, partIdx) => {
      boxes.push({
        id: `pii-${pageIndex}-${idx}-${partIdx}-${m.category}`,
        pageIndex,
        x: Math.max(0, Math.min(0.995, rect.x)),
        y: Math.max(0, Math.min(0.995, rect.y)),
        w: Math.min(1 - Math.max(0, rect.x), rect.w),
        h: Math.min(1 - Math.max(0, rect.y), rect.h),
        category: m.category,
        matchedText: m.matchedText,
      });
    });
  });

  return boxes;
}
