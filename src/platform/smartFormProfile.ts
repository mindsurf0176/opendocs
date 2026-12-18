import { t } from '../i18n';
import type { FormFieldGroup } from './formCandidates';

const STORAGE_KEY = 'opendocs.smartFormProfile.v1';

// Exclude high-risk identifiers from persistent quick-fill storage by default.
const NON_PERSISTENT_GROUPS = new Set<FormFieldGroup>(['idNumber', 'bank']);

export type SmartFormProfile = Partial<Record<FormFieldGroup, string>>;

export function groupDisplayLabel(group: string): string {
  switch (group as FormFieldGroup) {
    case 'name': return t('성명', 'Name');
    case 'phone': return t('연락처', 'Phone');
    case 'email': return t('이메일', 'Email');
    case 'address': return t('주소', 'Address');
    case 'org': return t('소속·기관', 'Organization');
    case 'dept': return t('부서', 'Department');
    case 'title': return t('직위·직책', 'Title / Role');
    case 'date': return t('날짜', 'Date');
    case 'birthdate': return t('생년월일', 'Birth date');
    case 'idNumber': return t('등록번호', 'ID Number');
    case 'bank': return t('계좌정보', 'Bank Account');
    case 'fax': return t('팩스', 'Fax');
    case 'zip': return t('우편번호', 'ZIP / Postal');
    default: return group;
  }
}

export function isPersistentFormGroup(group: string): boolean {
  return !NON_PERSISTENT_GROUPS.has(group as FormFieldGroup);
}

export function loadSmartFormProfile(): SmartFormProfile {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, unknown>;
    if (!parsed || typeof parsed !== 'object') return {};
    const out: SmartFormProfile = {};
    for (const [k, v] of Object.entries(parsed)) {
      if (!isPersistentFormGroup(k)) continue;
      if (typeof v === 'string' && v.trim() && v.length <= 200) {
        out[k as FormFieldGroup] = v.trim();
      }
    }
    return out;
  } catch {
    return {};
  }
}

export function saveSmartFormProfile(values: Record<string, string>): void {
  try {
    const current = loadSmartFormProfile();
    const next: Record<string, string> = { ...current };
    for (const [k, v] of Object.entries(values)) {
      if (!isPersistentFormGroup(k)) continue;
      const trimmed = v.trim();
      if (trimmed) next[k] = trimmed.slice(0, 200);
      else delete next[k];
    }
    if (!Object.keys(next).length) localStorage.removeItem(STORAGE_KEY);
    else localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
  } catch {
    // Ignore storage quota or private-mode errors
  }
}

export function clearSmartFormProfile(): void {
  try {
    localStorage.removeItem(STORAGE_KEY);
  } catch {
    // Ignore
  }
}
