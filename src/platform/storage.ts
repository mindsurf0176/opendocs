import type { DocumentFormat } from '../types/document';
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
      reject(new Error('다른 OpenDocs 창을 닫고 다시 시도해 주세요.'));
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
      tx.onabort = () => reject(tx.error ?? new Error('기기 저장소에서 읽지 못했습니다.'));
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
  if (!row) throw new Error('보관된 문서를 찾을 수 없습니다. 최근 문서 목록을 새로 열어 주세요.');
  const info = legacyInfo(row);
  if (info.name === row.name && info.format === row.format) return row;
  const format = await detectDocumentFormat(row.name, row.bytes);
  if (format !== 'hwp' && format !== 'hwpx') throw new Error('한글 문서의 형식을 확인해 주세요.');
  return { ...row, ...info, format };
}

function sameBytes(a: Uint8Array, b: Uint8Array) {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

// The document, its light-weight catalog entry and its history commit together.
// A successful put request alone does not mean a quota-limited transaction committed.
async function change(id: string, next?: StoredDocRecord, expireBefore?: number): Promise<void> {
  const db = await openDb();
  try {
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction([DOCS, INDEX, HISTORY], 'readwrite', { durability: 'strict' });
      const docs = tx.objectStore(DOCS);
      const catalog = tx.objectStore(INDEX);
      const history = tx.objectStore(HISTORY);
      let failure: unknown;
      tx.oncomplete = () => resolve();
      tx.onabort = () => reject(failure ?? tx.error ?? new Error('기기 저장이 중단되었습니다.'));
      const guarded = (fn: () => void) => () => {
        try { fn(); } catch (error) { failure = error; tx.abort(); }
      };
      const request = catalog.get(id);
      request.onsuccess = guarded(() => {
        const previous: RecentDoc | undefined = request.result;
        if (!next) {
          if (expireBefore !== undefined && (!previous || previous.draft || previous.updatedAt >= expireBefore)) return;
          docs.delete(id);
          catalog.delete(id);
          history.delete(IDBKeyRange.bound([id, 0], [id, Number.MAX_SAFE_INTEGER]));
          return;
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
          docs.put(next);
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
          if (old.result && ((next.draft && !previous.draft) || old.result.format !== next.format ||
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

export const saveWorkspaceDoc = (record: StoredDocRecord) => change(record.id, record);
export const deleteWorkspaceDoc = (id: string, expireBefore?: number) => change(id, undefined, expireBefore);
