import { isTauriRuntime } from './runtime';

export const MAX_NATIVE_ZIP_BYTES = 128 * 1024 * 1024;
const FRAME_MAGIC = [0x4f, 0x44, 0x5a, 0x50]; // "ODZP"

export interface NativeZipPartUpdate {
  path: string;
  data: Uint8Array;
  store?: boolean;
}

export interface NativeZipEntryMeta {
  name: string;
  size: number;
  compressedSize: number;
  isDir: boolean;
}

function toUint8Array(value: unknown): Uint8Array | null {
  if (value instanceof Uint8Array) return value;
  if (value instanceof ArrayBuffer) return new Uint8Array(value);
  if (ArrayBuffer.isView(value)) {
    return new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
  }
  return null;
}

/**
 * Encodes a binary ODZP request frame for raw Tauri IPC (`InvokeBody::Raw`).
 * Layout: "ODZP" | origLen:u32LE | orig | updateCount:u32LE |
 *         (pathLen:u32LE | pathUtf8 | store:u8 | dataLen:u32LE | data)*
 */
export function encodePatchFrame(
  originalBytes: Uint8Array,
  updates: NativeZipPartUpdate[],
): Uint8Array {
  const encoder = new TextEncoder();
  const encodedUpdates = updates.map((u) => ({
    pathBytes: encoder.encode(u.path),
    store: u.store ? 1 : 0,
    data: u.data,
  }));

  let total = 4 + 4 + originalBytes.byteLength + 4;
  for (const u of encodedUpdates) {
    total += 4 + u.pathBytes.byteLength + 1 + 4 + u.data.byteLength;
  }
  if (total > MAX_NATIVE_ZIP_BYTES) {
    throw new RangeError('ZIP patch frame exceeds 128 MiB limit');
  }

  const out = new Uint8Array(total);
  const view = new DataView(out.buffer);
  let offset = 0;

  out.set(FRAME_MAGIC, offset);
  offset += 4;
  view.setUint32(offset, originalBytes.byteLength, true);
  offset += 4;
  out.set(originalBytes, offset);
  offset += originalBytes.byteLength;
  view.setUint32(offset, encodedUpdates.length, true);
  offset += 4;

  for (const u of encodedUpdates) {
    view.setUint32(offset, u.pathBytes.byteLength, true);
    offset += 4;
    out.set(u.pathBytes, offset);
    offset += u.pathBytes.byteLength;
    out[offset] = u.store;
    offset += 1;
    view.setUint32(offset, u.data.byteLength, true);
    offset += 4;
    out.set(u.data, offset);
    offset += u.data.byteLength;
  }

  return out;
}

/**
 * Offloads selective ZIP part replacement to the native Rust backend when
 * running inside Tauri using raw binary IPC. Untouched entries are raw-copied
 * without decompression. Returns `null` on web/CLI, over the 128 MiB limit,
 * or if the native call fails so callers fall back to JSZip.
 */
export async function patchZipPartsNative(
  originalBytes: Uint8Array,
  updates: NativeZipPartUpdate[],
): Promise<Uint8Array | null> {
  if (
    !isTauriRuntime() ||
    updates.length === 0 ||
    originalBytes.byteLength > MAX_NATIVE_ZIP_BYTES
  ) {
    return null;
  }
  try {
    const frame = encodePatchFrame(originalBytes, updates);
    const { invoke } = await import('@tauri-apps/api/core');
    const result = await invoke<unknown>('patch_zip_parts', frame);
    return toUint8Array(result);
  } catch {
    return null;
  }
}

/**
 * Reads ZIP central-directory metadata via Rust without decompressing payloads.
 * Returns `null` outside Tauri, over the 128 MiB limit, or on error.
 */
export async function inspectZipManifestNative(
  bytes: Uint8Array,
): Promise<NativeZipEntryMeta[] | null> {
  if (!isTauriRuntime() || bytes.byteLength > MAX_NATIVE_ZIP_BYTES) return null;
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    const result = await invoke<NativeZipEntryMeta[]>('inspect_zip_manifest', bytes);
    return Array.isArray(result) ? result : null;
  } catch {
    return null;
  }
}
