import { ALL_ACCEPTED_EXTENSIONS } from '../formats/registry';
import { isIosTauriRuntime, isTauriRuntime } from './runtime';
export { isIosTauriRuntime, isTauriRuntime };

export interface OpenedLocalFile {
  name: string;
  bytes: Uint8Array;
  handle?: unknown;
  nativePath?: string;
}

interface FileSystemWritable {
  write(data: Uint8Array | Blob | string): Promise<void>;
  close(): Promise<void>;
}

interface BrowserFileHandle {
  isSameEntry?(other: BrowserFileHandle): Promise<boolean>;
  name: string;
  getFile(): Promise<File>;
  createWritable(): Promise<FileSystemWritable>;
}

interface WindowWithFS extends Window {
  __TAURI_INTERNALS__?: unknown;
  showOpenFilePicker?: (options?: Record<string, unknown>) => Promise<BrowserFileHandle[]>;
  showSaveFilePicker?: (options?: Record<string, unknown>) => Promise<BrowserFileHandle>;
}

// Tauri custom origins may lack Web Crypto. Both paths compute the digest locally.
export async function fileSha256(input: ArrayBuffer | Uint8Array) {
  const bytes = input instanceof Uint8Array ? Uint8Array.from(input) : new Uint8Array(input);
  if (globalThis.crypto?.subtle) {
    const data = await crypto.subtle.digest('SHA-256', bytes);
    return Array.from(new Uint8Array(data), (b) => b.toString(16).padStart(2, '0')).join('');
  }
  if (!isTauriRuntime()) throw Error('이 환경에서는 파일의 해시를 확인할 수 없습니다.');
  const { invoke } = await import('@tauri-apps/api/core');
  return invoke<string>('render_sha256', bytes);
}

// A copied Inbox URL is never a write target. The native picker independently
// asks for the actual file and checks its fingerprint under file coordination.
export async function updateIosOriginal(name: string, original: Uint8Array, bytes: Uint8Array) {
  if (!isIosTauriRuntime() || original.length > 64 * 1024 * 1024 || bytes.length > 64 * 1024 * 1024) {
    throw Error('원본을 안전하게 교체할 수 없습니다. 사본으로 저장하세요.');
  }
  const { invoke } = await import('@tauri-apps/api/core');
  const headers = { 'x-opendocs-name': encodeURIComponent(name), 'x-opendocs-sha256': await fileSha256(original) };
  const saved = await invoke<boolean>('update_ios_original', bytes, { headers })
    .catch(error => {
      const message = error instanceof Error ? error.message : String(error);
      if (/열었을 때와 내용이 다릅니다|원본 내용이 달라졌습니다/.test(message)) {
        throw new DOMException(message, 'InvalidModificationError');
      }
      throw error instanceof Error ? error : Error(message);
    });
  if (saved === false) throw new DOMException('Save cancelled', 'AbortError');
  if (saved !== true) throw Error('원본 저장 결과를 확인하지 못했습니다.');
  return { savedName: name, handle: undefined, nativePath: undefined };
}

export function basenameFromPath(filePath: string): string {
  const uri = /^(file|content):\/\//i.test(filePath);
  let target = filePath;
  if (uri) {
    try { target = decodeURIComponent(new URL(filePath).pathname); }
    catch { /* A malformed provider path can still have a usable basename. */ }
  }
  const parts = target.split(/[/\\]/);
  const base = parts[parts.length - 1] || '문서';
  return filePath.startsWith('content://') ? base.slice(base.lastIndexOf(':') + 1) || base : base;
}

export async function readNativeFilePath(filePath: string, maxBytes?: number): Promise<OpenedLocalFile> {
  if (filePath.startsWith('content://')) {
    const { readFile } = await import('@tauri-apps/plugin-fs');
    const raw = await readFile(filePath);
    return {
      name: basenameFromPath(filePath),
      bytes: new Uint8Array(raw),
      nativePath: filePath,
    };
  }
  const { invoke } = await import('@tauri-apps/api/core');
  const raw = await invoke<ArrayBuffer | number[]>('read_local_file', { path: filePath, maxBytes });
  return {
    name: basenameFromPath(filePath),
    bytes: new Uint8Array(raw instanceof ArrayBuffer ? raw : Array.from(raw)),
    nativePath: isIosTauriRuntime() || filePath.startsWith('file://') ? undefined : filePath,
  };
}

export async function statNativeFile(
  filePath: string,
): Promise<{ mtimeMs: number; size: number } | null> {
  if (!isTauriRuntime()) return null;
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    return await invoke<{ mtimeMs: number; size: number }>('stat_local_file', { path: filePath });
  } catch {
    return null;
  }
}

export async function subscribeNativeOpenFiles(
  onPaths: (paths: string[]) => void,
  signal?: AbortSignal,
): Promise<() => void> {
  if (!isTauriRuntime() || signal?.aborted) return () => {};
  const [{ invoke }, { listen }] = await Promise.all([
    import('@tauri-apps/api/core'),
    import('@tauri-apps/api/event'),
  ]);

  // Notifications only wake up the queue. Reading the queue also handles
  // cold starts without reopening URLs that arrive while the listener mounts.
  let stopped = false;
  let pending = Promise.resolve();
  const drain = () => {
    pending = pending.then(async () => {
      if (stopped || signal?.aborted) return;
      const paths = await invoke<string[]>('take_pending_open_files');
      if (!stopped && !signal?.aborted && Array.isArray(paths) && paths.length) onPaths(paths);
    }).catch(() => {});
  };
  const unlisten = await listen('opendocs://open-files', drain);
  drain();
  return () => { stopped = true; unlisten(); };
}

export interface LocalFileSelection {
  name: string;
  read: () => Promise<OpenedLocalFile>;
}

export function selectNativeFile(path: string): LocalFileSelection {
  return { name: basenameFromPath(path), read: () => readNativeFilePath(path) };
}

function selectBrowserFile(file: File, handle?: BrowserFileHandle): LocalFileSelection {
  return { name: file.name, read: async () => ({ name: file.name, bytes: new Uint8Array(await file.arrayBuffer()), handle }) };
}

export async function pickLocalFiles(): Promise<LocalFileSelection[]> {
  // Android's WebView document chooser resolves provider display names even when its
  // content URI ends in a numeric ID, and does not expose it as an overwrite target.
  const android = /Android/i.test(navigator.userAgent);
  if (isTauriRuntime() && !android) {
    const { open } = await import('@tauri-apps/plugin-dialog');
    const selected = await open({
      multiple: true,
      directory: false,
      ...(isIosTauriRuntime() ? { pickerMode: 'document', fileAccessMode: 'copy' } as const : {
        filters: [{ name: 'OpenDocs 지원 문서', extensions: ALL_ACCEPTED_EXTENSIONS.split(',').map((ext) => ext.slice(1)) }],
      }),
    });
    return (selected ?? []).map(selectNativeFile);
  }

  const win = window as WindowWithFS;

  // 1. Desktop Browser File System Access API (supports direct save-back)
  if (!android && typeof win.showOpenFilePicker === 'function') {
    try {
      const handles = await win.showOpenFilePicker({
        multiple: true,
        types: [
          {
            description: 'OpenDocs 지원 문서',
            accept: {
              'application/octet-stream': ALL_ACCEPTED_EXTENSIONS.split(','),
            },
          },
        ],
        excludeAcceptAllOption: false,
      });
      return handles.map((handle) => ({ name: handle.name, read: async () => selectBrowserFile(await handle.getFile(), handle).read() }));
    } catch (err) {
      if ((err as DOMException)?.name === 'AbortError') return [];
    }
  }

  // 2. Universal fallback (iOS Safari, Android Chrome, Firefox, WebView)
  return new Promise<LocalFileSelection[]>((resolve, reject) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.multiple = true;
    if (!android) input.accept = ALL_ACCEPTED_EXTENSIONS;
    input.style.display = 'none';
    document.body.appendChild(input);

    const cleanup = () => {
      if (input.parentNode) input.parentNode.removeChild(input);
    };

    input.addEventListener('change', () => {
      const files = Array.from(input.files ?? [], (file) => selectBrowserFile(file));
      cleanup();
      resolve(files);
    }, { once: true });

    input.addEventListener('cancel', () => {
      cleanup();
      resolve([]);
    }, { once: true });

    try { input.click(); } catch (error) { cleanup(); reject(error); }
  });
}

export async function readDroppedFiles(fileList: FileList): Promise<OpenedLocalFile[]> {
  const results: OpenedLocalFile[] = [];
  for (const file of Array.from(fileList)) {
    const buf = await file.arrayBuffer();
    results.push({
      name: file.name,
      bytes: new Uint8Array(buf),
    });
  }
  return results;
}

export interface SavedFileReadBack {
  source: 'disk' | 'handle' | 'unavailable';
  bytes?: Uint8Array;
}

export async function readSavedFileBack(target: { nativePath?: string; handle?: unknown }): Promise<SavedFileReadBack> {
  if (target.nativePath && !target.nativePath.startsWith('content://') && isTauriRuntime() && !isIosTauriRuntime()) {
    const file = await readNativeFilePath(target.nativePath);
    return { source: 'disk', bytes: file.bytes };
  }
  const handle = target.handle as BrowserFileHandle | undefined;
  if (handle?.getFile) {
    const file = await handle.getFile();
    return { source: 'handle', bytes: new Uint8Array(await file.arrayBuffer()) };
  }
  return { source: 'unavailable' };
}

export async function readCurrentFile(doc: { name: string; nativePath?: string; nativeHandle?: unknown }) {
  if (doc.nativePath) return (await readNativeFilePath(doc.nativePath)).bytes;
  const handle = doc.nativeHandle as BrowserFileHandle | undefined;
  if (!handle?.getFile) throw Error('이 파일은 다시 선택해야 합니다.');
  return new Uint8Array(await (await handle.getFile()).arrayBuffer());
}

export async function saveBytesToDisk(
  filename: string,
  bytes: Uint8Array,
  options?: {
    handle?: unknown;
    nativePath?: string;
    forceSaveAs?: boolean;
    protectedPath?: string;
    protectedHandle?: unknown;
    expectedBytes?: Uint8Array;
    mimeType?: string;
  },
): Promise<{ savedName: string; handle?: unknown; nativePath?: string }> {
  const verifyOriginal = (current: Uint8Array) => {
    const expected = options?.expectedBytes;
    if (expected && (current.length !== expected.length || current.some((v,i)=>v !== expected[i]))) {
      throw new DOMException('원본 파일이 변경되었습니다. 다시 열거나 다른 이름으로 저장하세요.', 'InvalidModificationError');
    }
  };
  // iOS exports a populated copy through Files, never a temporary import path.
  if (isIosTauriRuntime()) {
    const { invoke } = await import('@tauri-apps/api/core');
    const savedName = await invoke<string | null>('export_ios_file', { name: filename, bytes: Array.from(bytes) });
    if (!savedName) throw new DOMException('Save cancelled', 'AbortError');
    return { savedName };
  }

  // 0. Tauri native desktop/Android direct save / Save As
  if (isTauriRuntime()) {
    const { invoke } = await import('@tauri-apps/api/core');
    let targetPath = !options?.forceSaveAs ? options?.nativePath : undefined;

    if (!targetPath) {
      const { save } = await import('@tauri-apps/plugin-dialog');
      const ext = filename.includes('.') ? filename.split('.').pop()! : 'bin';
      const chosen = await save({
        defaultPath: filename,
        filters: [{ name: '문서 파일', extensions: [ext] }],
      });
      if (!chosen) {
        const abortErr = new DOMException('Save cancelled', 'AbortError');
        throw abortErr;
      }
      targetPath = chosen;
    }

    if (options?.protectedPath && targetPath.normalize().toLowerCase() === options.protectedPath.normalize().toLowerCase()) {
      throw Error('원본 파일과 다른 저장 위치를 선택하세요.');
    }
    const expected = options?.nativePath === targetPath ? options?.expectedBytes : undefined;
    if (expected) verifyOriginal((await readNativeFilePath(targetPath)).bytes);
    if (targetPath.startsWith('content://')) {
      const { writeFile } = await import('@tauri-apps/plugin-fs');
      await writeFile(targetPath, new Uint8Array(bytes));
    } else {
      await invoke('write_local_file', {
        path: targetPath,
        bytes: Array.from(bytes),
        expectedSha256: expected ? await fileSha256(expected) : null,
      }).catch((error: unknown) => {
        if (/ORIGINAL_CHANGED|저장 중 원본 파일이 변경/.test(String(error))) {
          throw new DOMException('원본 파일이 변경되었습니다. 변경 내용을 비교하세요.', 'InvalidModificationError');
        }
        throw error;
      });
    }
    // Android's document provider may return an opaque URI and may not retain
    // the write grant across sessions. Keep the user-visible name, not the URI.
    return targetPath.startsWith('content://')
      ? { savedName: filename }
      : { savedName: basenameFromPath(targetPath), nativePath: targetPath };
  }

  const win = window as WindowWithFS;
  const existingHandle = options?.handle as BrowserFileHandle | undefined;

  // 1. Browser FileSystemFileHandle direct overwrite
  if (
    existingHandle &&
    !options?.forceSaveAs &&
    typeof existingHandle.createWritable === 'function'
  ) {
    if (options?.expectedBytes) verifyOriginal(new Uint8Array(await (await existingHandle.getFile()).arrayBuffer()));
    try {
      const writable = await existingHandle.createWritable();
      await writable.write(new Uint8Array(bytes));
      await writable.close();
      return { savedName: existingHandle.name, handle: existingHandle };
    } catch {
      // Fallback to Save As / download
    }
  }

  if (options?.forceSaveAs && typeof win.showSaveFilePicker === 'function') {
    try {
      const ext = filename.includes('.') ? `.${filename.split('.').pop()}` : '.bin';
      const handle = await win.showSaveFilePicker({
        suggestedName: filename,
        types: [
          {
            description: '문서 파일',
            accept: { [options.mimeType ?? 'application/octet-stream']: [ext] },
          },
        ],
      });
      const protectedFile = options?.protectedHandle as BrowserFileHandle | undefined;
      if (protectedFile && (handle === protectedFile || await handle.isSameEntry?.(protectedFile))) {
        throw new DOMException('원본 파일과 다른 저장 위치를 선택하세요.', 'InvalidModificationError');
      }
      if (options?.expectedBytes && existingHandle && (handle === existingHandle || await handle.isSameEntry?.(existingHandle))) {
        verifyOriginal(new Uint8Array(await (await handle.getFile()).arrayBuffer()));
      }
      const writable = await handle.createWritable();
      await writable.write(new Uint8Array(bytes));
      await writable.close();
      return { savedName: handle.name, handle };
    } catch (err) {
      if (['AbortError','InvalidModificationError'].includes((err as DOMException)?.name)) {
        throw err;
      }
    }
  }

  // 2. Standard browser / mobile download
  const safeBytes = new Uint8Array(bytes.byteLength);
  safeBytes.set(bytes);
  const blob = new Blob([safeBytes], {
    type: options?.mimeType ?? 'application/octet-stream',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    URL.revokeObjectURL(url);
    if (a.parentNode) a.parentNode.removeChild(a);
  }, 500);
  return { savedName: filename };
}
