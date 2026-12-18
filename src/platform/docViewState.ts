export interface DocViewState {
  updatedAt: number;
  zoom?: number | 'fit' | 'width';
  viewMode?: string;
  wordWrap?: boolean;
  scrollTop?: number;
  scrollLeft?: number;
  page?: number;
  pageOffset?: number;
  richSelection?: { anchor: number; head: number };
  textSelection?: { anchor: number; head: number };
  sheet?: number;
  cell?: { row: number; col: number };
  rangeEnd?: { row: number; col: number };
  slide?: number;
  selectedElId?: string | null;
  notesOpen?: boolean;
  activePageId?: string;
  selectedAnnotId?: string | null;
}

const STORAGE_KEY = 'opendocs.docViewState.v1';
const MAX_DOCS = 100;

function validId(id: string): boolean {
  return typeof id === 'string' && id.length > 0 && id.length <= 200;
}

function readStore(): Record<string, DocViewState> {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, unknown>;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return {};
    const out: Record<string, DocViewState> = {};
    for (const [k, v] of Object.entries(parsed)) {
      if (validId(k) && v && typeof v === 'object' && !Array.isArray(v)) {
        out[k] = v as DocViewState;
      }
    }
    return out;
  } catch {
    return {};
  }
}

function writeStore(store: Record<string, DocViewState>): void {
  try {
    const entries = Object.entries(store);
    if (!entries.length) {
      localStorage.removeItem(STORAGE_KEY);
      return;
    }
    entries.sort((a, b) => (b[1].updatedAt ?? 0) - (a[1].updatedAt ?? 0));
    const trimmed = Object.fromEntries(entries.slice(0, MAX_DOCS));
    localStorage.setItem(STORAGE_KEY, JSON.stringify(trimmed));
  } catch {
    // Ignore storage quota or private-mode restrictions
  }
}

export function loadDocViewState(docId: string): DocViewState | undefined {
  if (!validId(docId)) return undefined;
  return readStore()[docId];
}

export function saveDocViewState(docId: string, patch: Partial<Omit<DocViewState, 'updatedAt'>>): void {
  if (!validId(docId)) return;
  const store = readStore();
  const prev = store[docId] ?? { updatedAt: Date.now() };
  const next: DocViewState = {
    ...prev,
    ...patch,
    updatedAt: Date.now(),
  };
  store[docId] = next;
  writeStore(store);
}

export function clearDocViewState(docId: string): void {
  if (!validId(docId)) return;
  const store = readStore();
  if (!(docId in store)) return;
  delete store[docId];
  writeStore(store);
}

export function clearAllDocViewStates(): void {
  try {
    localStorage.removeItem(STORAGE_KEY);
  } catch {
    // Ignore
  }
}
