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

function basenameFromPath(filePath: string): string {
  let target = filePath;
  if (target.startsWith('content://')) {
    try {
      target = decodeURIComponent(target);
    } catch {
      // Keep raw URI when percent-decoding fails
    }
  }
  const parts = target.split(/[/\\]/);
  let base = parts[parts.length - 1] || filePath;
  if (filePath.startsWith('content://') && base.includes(':')) {
    const colonParts = base.split(':');
    base = colonParts[colonParts.length - 1] || base;
  }
  return base;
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
  const raw = await invoke<number[]>('read_local_file', { path: filePath });
  return {
    name: basenameFromPath(filePath),
    bytes: new Uint8Array(raw),
    nativePath: filePath,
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
): Promise<() => void> {
  if (!isTauriRuntime()) return () => {};
  const [{ invoke }, { listen }] = await Promise.all([
    import('@tauri-apps/api/core'),
    import('@tauri-apps/api/event'),
  ]);

  const unlisten = await listen<string[]>('opendocs://open-files', (event) => {
    if (Array.isArray(event.payload) && event.payload.length > 0) {
      onPaths(event.payload);
    }
  });

  // Drain any files queued before frontend mounted (CLI args or macOS cold-start double-click)
  try {
    const pending = await invoke<string[]>('take_pending_open_files');
    if (Array.isArray(pending) && pending.length > 0) {
      onPaths(pending);
    }
  } catch {
    // Ignore if command unavailable
  }

  return unlisten;
}

export async function pickLocalFiles(): Promise<OpenedLocalFile[]> {
  // 0. Tauri native desktop/mobile open dialog
  if (isTauriRuntime()) {
    const { open } = await import('@tauri-apps/plugin-dialog');
    const selected = await open({
      multiple: true,
      directory: false,
      filters: [
        {
          name: 'OpenDocs 지원 문서',
          extensions: ALL_ACCEPTED_EXTENSIONS.split(',').map((ext) => ext.replace(/^\./, '')),
        },
      ],
    });
    if (!selected) return [];
    const paths = Array.isArray(selected) ? selected : [selected];
    const results: OpenedLocalFile[] = [];
    for (const p of paths) {
      results.push(await readNativeFilePath(p));
    }
    return results;
  }

  const win = window as WindowWithFS;

  // 1. Desktop Browser File System Access API (supports direct save-back)
  if (typeof win.showOpenFilePicker === 'function') {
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
      const results: OpenedLocalFile[] = [];
      for (const handle of handles) {
        const file = await handle.getFile();
        const buf = await file.arrayBuffer();
        results.push({
          name: file.name,
          bytes: new Uint8Array(buf),
          handle,
        });
      }
      return results;
    } catch (err) {
      if ((err as DOMException)?.name === 'AbortError') return [];
    }
  }

  // 2. Universal fallback (iOS Safari, Android Chrome, Firefox, WebView)
  return new Promise<OpenedLocalFile[]>((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.multiple = true;
    input.accept = ALL_ACCEPTED_EXTENSIONS;
    input.style.display = 'none';
    document.body.appendChild(input);

    const cleanup = () => {
      if (input.parentNode) input.parentNode.removeChild(input);
    };

    input.addEventListener('change', async () => {
      const files = Array.from(input.files ?? []);
      const results: OpenedLocalFile[] = [];
      for (const file of files) {
        const buf = await file.arrayBuffer();
        results.push({
          name: file.name,
          bytes: new Uint8Array(buf),
        });
      }
      cleanup();
      resolve(results);
    });

    input.addEventListener('cancel', () => {
      cleanup();
      resolve([]);
    });

    input.click();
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
  // 0. Tauri native desktop/mobile direct save / Save As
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
    return {
      savedName: basenameFromPath(targetPath),
      nativePath: targetPath,
    };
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
