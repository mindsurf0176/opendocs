import { t } from '../i18n';
import type { DocumentFormat, DocumentPayload } from '../types/document';
import { detectDocumentFormat, getExtension, replaceExtension } from '../formats/registry';

export interface SnapshotInfo {
  id: string;
  name: string;
  format: DocumentFormat;
  updatedAt: number;
  fileSize: number;
  draft?: boolean;
  convertedHangulCopy?: boolean;
}
export interface StoredDocRecord extends SnapshotInfo {
  bytes: Uint8Array;
  /** The baseline never grants permission to write the original file. */
  source?: Uint8Array;
  edits?: DocumentPayload;
  layoutLocked?: boolean;
  checksum?: string;
  version?: number;
}
export interface VersionInfo extends SnapshotInfo {
  version: number;
}
export interface RecentDoc extends VersionInfo {
  versions: VersionInfo[];
}

const DB_NAME = 'opendocs_workspace_v1';
const DOCS = 'documents';
const INDEX = 'catalog';
const HISTORY = 'history';
const MAX_HISTORY = 5;
const CHECKPOINT_MS = 60_000;

function metadata(row: StoredDocRecord): SnapshotInfo {
  const { id, name, format, updatedAt, fileSize, draft, convertedHangulCopy } = row;
  return { id, name, format, updatedAt, fileSize, draft, convertedHangulCopy };
}

// Only index the old snapshot. Never rewrite its original bytes or name.
function legacyInfo(row: StoredDocRecord): SnapshotInfo {
  const info = metadata(row);
  if (row.edits) return info;
  const ext = getExtension(info.name);
  if ((ext === 'hwp' || ext === 'hwpx') && (info.format === 'hwpx' || info.format === 'hwp')) {
    if (row.bytes[0] === 0xd0 && row.bytes[1] === 0xcf) info.format = 'hwp';
    else if (row.bytes[0] === 0x50 && row.bytes[1] === 0x4b) info.format = 'hwpx';
    if (info.format !== ext) {
      info.name = replaceExtension(info.name, info.format);
      info.convertedHangulCopy = ext === 'hwp';
    }
  }
  return info;
}

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, 2);
    let blocked = false;
    req.onblocked = () => {
      blocked = true;
      reject(new Error(t('다른 OpenDocs 창을 닫고 다시 시도해 주세요.', 'Close other OpenDocs windows and try again.')));
    };
    req.onupgradeneeded = () => {
      const db = req.result;
      const catalog = db.createObjectStore(INDEX, { keyPath: 'id' });
      db.createObjectStore(HISTORY);
      if (!db.objectStoreNames.contains(DOCS)) {
        db.createObjectStore(DOCS, { keyPath: 'id' });
        return;
      }
      const cursor = req.transaction!.objectStore(DOCS).openCursor();
      cursor.onsuccess = () => {
        const current = cursor.result;
        if (!current) return;
        catalog.put({ ...legacyInfo(current.value), version: 1, versions: [] });
        current.continue();
      };
    };
    req.onsuccess = () => {
      const db = req.result;
      if (blocked) { db.close(); return; }
      db.onversionchange = () => db.close();
      resolve(db);
    };
    req.onerror = () => reject(req.error);
  });
}

async function read<T>(store: string, issue: (s: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const db = await openDb();
  try {
    return await new Promise<T>((resolve, reject) => {
      const tx = db.transaction(store, 'readonly');
      const req = issue(tx.objectStore(store));
      tx.oncomplete = () => resolve(req.result);
      tx.onabort = () => reject(tx.error ?? new Error(t('기기 저장소에서 읽지 못했습니다.', 'Could not read from device storage.')));
    });
  } finally { db.close(); }
}

export async function listWorkspaceDocs(): Promise<RecentDoc[]> {
  const rows = await read<RecentDoc[]>(INDEX, store => store.getAll());
  return rows.sort((a, b) => b.updatedAt - a.updatedAt);
}

export async function readWorkspaceDoc(id: string, version?: number): Promise<StoredDocRecord> {
  const row = await read<StoredDocRecord | undefined>(version === undefined ? DOCS : HISTORY,
    store => store.get(version === undefined ? id : [id, version]));
  if (!row) throw new Error(t('보관된 문서를 찾을 수 없습니다. 최근 문서 목록을 새로 열어 주세요.', 'Stored document not found. Reopen recent documents.'));
  if (row.id !== id || (version !== undefined && row.version !== undefined && row.version !== version) ||
      !(row.bytes instanceof Uint8Array) || row.bytes.byteLength !== row.fileSize ||
      (row.source !== undefined && !(row.source instanceof Uint8Array)) ||
      (row.edits && (!row.draft || !row.checksum)) ||
      ((row.version !== undefined || row.checksum !== undefined) && row.checksum !== fingerprint(row))) {
    throw new Error(t('저장 기록이 손상되었습니다. 다른 버전을 선택하세요.', 'Damaged workspace entry. Choose another version.'));
  }
  const info = legacyInfo(row);
  if (info.name === row.name && info.format === row.format) return row;
  const format = await detectDocumentFormat(row.name, row.bytes);
  if (format !== 'hwp' && format !== 'hwpx') throw new Error(t('한글 문서의 형식을 확인해 주세요.', 'Check the Hangul document format.'));
  return { ...row, ...info, format };
}

// Detect accidental corruption of either the model or its binary baseline.
// Hash typed arrays directly instead of materializing millions of JSON keys.
function fingerprint(row: StoredDocRecord) {
  let hash = 2166136261;
  const seen = new Map<Uint8Array, number>();
  const json = JSON.stringify([metadata(row), row.layoutLocked, row.bytes, row.source, row.edits], (_, value) => {
    if (!(value instanceof Uint8Array)) return value;
    if (!seen.has(value)) {
      seen.set(value, seen.size);
      for (let i = 0; i < value.length; i++) hash = Math.imul(hash ^ value[i], 16777619);
    }
    return [seen.get(value), value.length];
  });
  for (let i = 0; i < json.length; i++) hash = Math.imul(hash ^ json.charCodeAt(i), 16777619);
  return (hash >>> 0).toString(16);
}

function sameBytes(a: Uint8Array, b: Uint8Array) {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

// The document, its light-weight catalog entry and its history commit together.
// A successful put request alone does not mean a quota-limited transaction committed.
async function change(id: string, next?: StoredDocRecord, expireBefore?: number, expectedVersion?: number): Promise<void> {
  const db = await openDb();
  try {
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction([DOCS, INDEX, HISTORY], 'readwrite', { durability: 'strict' });
      const docs = tx.objectStore(DOCS);
      const catalog = tx.objectStore(INDEX);
      const history = tx.objectStore(HISTORY);
      let failure: unknown;
      tx.oncomplete = () => resolve();
      tx.onabort = () => reject(failure ?? tx.error ?? new DOMException(t('기기 저장이 중단되었습니다.', 'Saving to this device was interrupted.'), 'AbortError'));
      const guarded = (fn: () => void) => () => {
        try { fn(); } catch (error) { failure = error; tx.abort(); }
      };
      const request = catalog.get(id);
      request.onsuccess = guarded(() => {
        const previous: RecentDoc | undefined = request.result;
        if (expectedVersion !== undefined && expectedVersion !== (previous?.version ?? 0)) {
          throw new Error(t('다른 창에서 기록을 변경하거나 삭제했습니다.', 'Another window changed or deleted this entry.'));
        }
        if (!next) {
          if (expireBefore !== undefined) {
            if (!previous || previous.draft) return;
            if (previous.updatedAt >= expireBefore) {
              const keep = previous.versions.filter(v => v.updatedAt >= expireBefore);
              for (const v of previous.versions) if (v.updatedAt < expireBefore) history.delete([id, v.version]);
              catalog.put({ ...previous, versions: keep });
              return;
            }
          }
          docs.delete(id);
          catalog.delete(id);
          history.delete(IDBKeyRange.bound([id, 0], [id, Number.MAX_SAFE_INTEGER]));
          return;
        }
        // A slow encoder in another window may have started before the
        // current snapshot. Check inside the same transaction as the put.
        if (previous && next.updatedAt < previous.updatedAt) {
          throw new Error(t('더 최근에 저장한 문서가 있습니다.', 'A newer workspace snapshot already exists.'));
        }
        const versions = previous?.versions ?? [];
        const commit = () => {
          while (versions.length > MAX_HISTORY) {
            // Keep the most recent file save as a stable point during long typing sessions.
            const base = next.draft ? versions.find(v => !v.draft) : undefined;
            const remove = versions.at(-1) === base ? versions.length - 2 : versions.length - 1;
            const [expired] = versions.splice(remove, 1);
            history.delete([id, expired.version]);
          }
          docs.put({ ...next, version: (previous?.version ?? 0) + 1 });
          catalog.put({ ...metadata(next), version: (previous?.version ?? 0) + 1, versions });
        };
        if (!previous || (previous.draft && next.draft &&
            next.updatedAt - (versions[0]?.updatedAt ?? previous.updatedAt) < CHECKPOINT_MS && versions.length)) {
          commit();
          return;
        }
        const old = docs.get(id);
        old.onsuccess = guarded(() => {
          // A manual save of the current draft should not evict a distinct version.
          if (old.result && ((next.draft && !previous.draft) || old.result.edits || next.edits || old.result.format !== next.format ||
              !sameBytes(old.result.bytes, next.bytes))) {
            history.put(old.result, [id, previous.version]);
            versions.unshift({ ...legacyInfo(old.result), version: previous.version });
          }
          commit();
        });
      });
    });
  } finally { db.close(); }
}

export async function saveWorkspaceDoc(record: StoredDocRecord, expectedVersion?: number) {
  if (!(record.bytes instanceof Uint8Array) || record.fileSize !== record.bytes.byteLength ||
      (record.source !== undefined && !(record.source instanceof Uint8Array)) ||
      (record.edits && !record.draft)) throw new Error(t('잘못된 저장 데이터입니다.', 'Invalid workspace data.'));
  return change(record.id, { ...record, checksum: fingerprint(record) }, undefined, expectedVersion);
}
export const deleteWorkspaceDoc = (id: string, expireBefore?: number, expectedVersion?: number) =>
  change(id, undefined, expireBefore, expectedVersion);
