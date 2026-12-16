import { fileSha256 } from './fileSystem';

// This store contains only fonts the user explicitly selected. Never install
// them system-wide, look them up on the network, or embed them in the source.
export const maxFontBytes = 20 * 1024 * 1024;
const maxTotal = 64 * 1024 * 1024;
type FaceStyle = 'normal' | 'italic';
export interface LocalFont {
  id: string;
  family: string;
  names: string[];
  label: string;
  weight: string;
  style: FaceStyle;
  size: number;
  /** Read from the selected file, never inferred from the family name. */
  version?: string;
  postscriptName?: string;
  missingProbeGlyphs?: string[];
}
export const fontProbeTexts = ['한글 양식 가나다 읽기', 'Hamburgefonts Wwi1 0123456789', '금액 1,234,567 원 · (서명)'];
export const fontKey = (name: string) => name.trim().normalize('NFC').toLowerCase();
let catalog: readonly LocalFont[] = [];
const listeners = new Set<() => void>();
const active = new Map<string, Promise<{ data: ArrayBuffer; face: FontFace }>>();
export function getLocalFonts() { return catalog; }
export function subscribeFonts(listener: () => void) {
  listeners.add(listener);
  return () => { listeners.delete(listener); };
}
export function localFamily(name: string) {
  const key = fontKey(name);
  return catalog.find(f => f.names.some(n => fontKey(n) === key))?.family;
}

// Use font-internal names, including the localized family. A filename is
// neither the document's typeface name nor a trustworthy CSS identifier.
export async function inspectFont(data: ArrayBuffer): Promise<LocalFont> {
  if (!data.byteLength || data.byteLength > maxFontBytes) throw Error('글꼴 하나당 20MB까지 추가할 수 있습니다.');
  const signature = data.byteLength >= 12 && new DataView(data).getUint32(0);
  if (signature !== 0x00010000 && signature !== 0x4f54544f) throw Error('단일 TTF 또는 OTF 글꼴을 선택하세요.');
  const { default: fontkit } = await import('@pdf-lib/fontkit');
  const font = fontkit.create(new Uint8Array(data));
  type Names = Record<string, string>;
  const records = (font as unknown as {name: { records: {fontFamily?: Names; preferredFamily?: Names} }}).name.records;
  const family = records.preferredFamily ?? records.fontFamily ?? {};
  const names = [...new Set([family.ko, family.en, font.familyName, ...Object.values(family),
    ...Object.values(records.fontFamily ?? {})].filter((name): name is string =>
      typeof name === 'string' && !!name.trim() && name.length <= 100 && !/[\p{Cc}"'\\;{}<>]/u.test(name))
    .map(name => name.trim().normalize('NFC')))].slice(0, 12);
  if (!names.length) throw Error('글꼴의 이름을 읽을 수 없습니다.');
  const primary = names.includes(family.en) ? family.en : names[0];
  const key = await fileSha256(new TextEncoder().encode(fontKey(primary)).buffer);
  const os = font['OS/2'] as unknown as {usWeightClass?: number; fsSelection?: {italic?: boolean}};
  const weight = Math.min(1000, Math.max(1, os?.usWeightClass || 400));
  const metadata = (value: unknown) => typeof value === 'string' && value.trim()
    ? value.replace(/[\p{Cc}]/gu, '').trim().slice(0, 256) || undefined : undefined;
  return { id: await fileSha256(data), names, family: 'OpenDocs Local ' + key.slice(0, 20),
    label: names[0], weight: String(weight), style: os?.fsSelection?.italic || font.italicAngle ? 'italic' : 'normal',
    size: data.byteLength, version: metadata(font.version), postscriptName: metadata(font.postscriptName),
    missingProbeGlyphs: [...new Set(fontProbeTexts.join(''))].filter(char =>
      !/\s/u.test(char) && !font.hasGlyphForCodePoint(char.codePointAt(0)!)) };
}

function openLibrary(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open('opendocs_local_fonts', 1);
    request.onupgradeneeded = () => {
      request.result.createObjectStore('metadata', { keyPath: 'id' });
      request.result.createObjectStore('data');
    };
    let blocked = false;
    request.onblocked = () => {
      blocked = true;
      reject(Error('다른 창의 글꼴 작업이 끝나면 다시 시도하세요.'));
    };
    request.onsuccess = () => {
      const db = request.result;
      if (blocked) { db.close(); return; }
      db.onversionchange = () => db.close();
      resolve(db);
    };
    request.onerror = () => reject(request.error);
  });
}

async function read<T>(store: string, id?: string): Promise<T> {
  const db = await openLibrary();
  try {
    return await new Promise<T>((resolve, reject) => {
      const table = db.transaction(store).objectStore(store);
      const request = id ? table.get(id) : table.getAll();
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
  } finally { db.close(); }
}

async function refresh() {
  const next = await read<LocalFont[]>('metadata');
  for (const [id, pending] of active) {
    if (next.some(f => f.id === id)) continue;
    active.delete(id);
    void pending.then(({ face }) => document.fonts.delete(face), () => {});
  }
  catalog = next;
  listeners.forEach(listener => listener());
}

let startup: Promise<void> | undefined;
export function restoreLocalFonts() {
  return startup ??= refresh().catch(() => { /* Private browsing can disable IndexedDB. */ });
}

async function update(face: LocalFont, data?: ArrayBuffer) {
  const db = await openLibrary();
  try {
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(['metadata', 'data'], 'readwrite');
      const metadata = tx.objectStore('metadata');
      const bytes = tx.objectStore('data');
      let reason = '기기 저장 공간을 확인하세요.';
      tx.oncomplete = () => resolve();
      tx.onabort = () => reject(Error(reason));
      if (!data) {
        metadata.delete(face.id);
        bytes.delete(face.id);
        return;
      }
      const all = metadata.getAll();
      all.onsuccess = () => {
        const fonts: LocalFont[] = all.result;
        if (fonts.some(f => f.id === face.id ||
            (f.family === face.family && f.weight === face.weight && f.style === face.style))) {
          const existing = fonts.find(f => f.id === face.id ||
            (f.family === face.family && f.weight === face.weight && f.style === face.style))!;
          reason = existing.id === face.id ? '이미 추가한 파일입니다. SHA-256 지문이 같습니다.' :
            `같은 이름·굵기의 다른 파일입니다. 기존 ${existing.version ?? '버전 미확인'} / 새 파일 ${face.version ?? '버전 미확인'}. 기존 글꼴을 보호하기 위해 추가하지 않았습니다. 교체하려면 기존 글꼴을 직접 삭제하세요.`;
          tx.abort();
        } else if (fonts.reduce((sum, f) => sum + f.size, data.byteLength) > maxTotal || fonts.length >= 24) {
          reason = '기기 글꼴은 총 64MB, 24개까지 보관할 수 있습니다.';
          tx.abort();
        } else {
          metadata.add(face);
          bytes.add(data, face.id);
        }
      };
    });
  } finally { db.close(); }
  await refresh();
}

export async function addLocalFont(data: ArrayBuffer) {
  await restoreLocalFonts();
  if (!data.byteLength || data.byteLength > maxFontBytes) throw Error('글꼴 하나당 20MB까지 추가할 수 있습니다.');
  try {
    await new FontFace('OpenDocs Test', data).load();
  } catch { throw Error('열 수 없는 글꼴입니다. 유효한 TTF 또는 OTF 파일을 선택하세요.'); }
  const info = await inspectFont(data);
  await update(info, data);
  return info;
}
export function removeLocalFont(face: LocalFont) { return update(face); }

// Re-read stored bytes so older catalog records also get real file metadata.
export async function verifyLocalFont(font: LocalFont) {
  const { data } = await activateFont(font);
  return inspectFont(data);
}

// Load bytes only when the document requests a matching family. The renderer
// works with isolated names so a font cannot replace the UI or a system face.
export function activateFont(font: LocalFont) {
  let pending = active.get(font.id);
  if (!pending) {
    pending = read<ArrayBuffer>('data', font.id).then(async data => {
      if (!data || data.byteLength !== font.size || await fileSha256(data) !== font.id)
        throw Error('저장한 글꼴을 다시 추가하세요.');
      const face = await new FontFace(font.family, data, { weight: font.weight, style: font.style }).load();
      if (!catalog.some(f => f.id === font.id)) throw Error('기기에서 삭제한 글꼴입니다.');
      document.fonts.add(face);
      return { data, face };
    }).catch(error => {
      active.delete(font.id);
      throw error;
    });
    active.set(font.id, pending);
  }
  return pending;
}
