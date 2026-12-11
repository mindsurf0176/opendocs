import { ALL_ACCEPTED_EXTENSIONS } from '../formats/registry';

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
  name: string;
  getFile(): Promise<File>;
  createWritable(): Promise<FileSystemWritable>;
}

interface WindowWithFS extends Window {
  __TAURI_INTERNALS__?: unknown;
  showOpenFilePicker?: (options?: Record<string, unknown>) => Promise<BrowserFileHandle[]>;
  showSaveFilePicker?: (options?: Record<string, unknown>) => Promise<BrowserFileHandle>;
}

export function isTauriRuntime(): boolean {
  return typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window;
}

export function isIosTauriRuntime(): boolean {
  return isTauriRuntime() && (/iPhone|iPad|iPod/i.test(navigator.userAgent) ||
    (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1));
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

export async function readNativeFilePath(filePath: string): Promise<OpenedLocalFile> {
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
  const raw = await invoke<ArrayBuffer | number[]>('read_local_file', { path: filePath });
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

export async function saveBytesToDisk(
  filename: string,
  bytes: Uint8Array,
  options?: {
    handle?: unknown;
    nativePath?: string;
    forceSaveAs?: boolean;
    mimeType?: string;
  },
): Promise<{ savedName: string; handle?: unknown; nativePath?: string }> {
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

    if (targetPath.startsWith('content://')) {
      const { writeFile } = await import('@tauri-apps/plugin-fs');
      await writeFile(targetPath, new Uint8Array(bytes));
    } else {
      await invoke('write_local_file', {
        path: targetPath,
        bytes: Array.from(bytes),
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
      const writable = await handle.createWritable();
      await writable.write(new Uint8Array(bytes));
      await writable.close();
      return { savedName: handle.name, handle };
    } catch (err) {
      if ((err as DOMException)?.name === 'AbortError') {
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
