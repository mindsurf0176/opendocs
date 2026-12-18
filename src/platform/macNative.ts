import { isIosTauriRuntime, isTauriRuntime } from './runtime';

export interface MacServiceAction {
  action: string;
  paths: string[];
}

export function macNativeAvailable(): boolean {
  if (!isTauriRuntime() || isIosTauriRuntime()) return false;
  const win = window as Window & { __OPENDOCS_OS__?: string };
  if (win.__OPENDOCS_OS__) return win.__OPENDOCS_OS__ === 'macos';
  return /Macintosh/.test(navigator.userAgent);
}

export async function noteMacRecentDocument(nativePath?: string): Promise<void> {
  if (!nativePath || !macNativeAvailable()) return;
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    await invoke('mac_note_recent_document', { path: nativePath });
  } catch {
    // Non-fatal in dev or restricted environments
  }
}

export async function listMacRecentDocuments(): Promise<string[]> {
  if (!macNativeAvailable()) return [];
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    return await invoke<string[]>('mac_list_recent_documents');
  } catch {
    return [];
  }
}

export async function clearMacRecentDocuments(): Promise<void> {
  if (!macNativeAvailable()) return;
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    await invoke('mac_clear_recent_documents');
  } catch {
    // Non-fatal
  }
}

export async function syncMacRecentMenu(paths: string[]): Promise<void> {
  if (!macNativeAvailable()) return;
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    await invoke('mac_sync_recent_menu', { paths });
  } catch {
    // Non-fatal
  }
}

export async function quickLookPreviewOnMac(target: { path?: string; name?: string; bytes?: Uint8Array }): Promise<void> {
  if (!macNativeAvailable()) throw new Error('macOS 전용 기능입니다.');
  const { invoke } = await import('@tauri-apps/api/core');
  if (target.path && !target.bytes) {
    await invoke('mac_quicklook_preview', { path: target.path });
    return;
  }
  if (target.bytes) {
    await invoke('mac_quicklook_preview_bytes', {
      name: target.name ?? 'preview.bin',
      bytes: Array.from(target.bytes),
    });
    return;
  }
  if (target.path) {
    await invoke('mac_quicklook_preview', { path: target.path });
  }
}

export async function batchPrintPdfsOnMac(blobs: Array<{ name: string; bytes: Uint8Array }>): Promise<void> {
  if (!macNativeAvailable()) throw new Error('macOS 전용 기능입니다.');
  const { invoke } = await import('@tauri-apps/api/core');
  await invoke('mac_batch_print_pdfs', {
    blobs: blobs.map((b) => [b.name, Array.from(b.bytes)]),
  });
}

export async function takePendingMacServiceActions(): Promise<MacServiceAction[]> {
  if (!macNativeAvailable()) return [];
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    return await invoke<MacServiceAction[]>('mac_take_pending_service_actions');
  } catch {
    return [];
  }
}

export async function subscribeMacNativeEvents(handlers: {
  onMenuAction?: (action: string) => void;
  onServiceAction?: (payload: MacServiceAction) => void;
}): Promise<() => void> {
  if (!macNativeAvailable()) return () => {};
  try {
    const { listen } = await import('@tauri-apps/api/event');
    const unlisteners: Array<() => void> = [];
    if (handlers.onMenuAction) {
      unlisteners.push(
        await listen<string>('opendocs://menu-action', (event) => {
          handlers.onMenuAction?.(event.payload);
        }),
      );
    }
    if (handlers.onServiceAction) {
      unlisteners.push(
        await listen<MacServiceAction>('opendocs://service-action', (event) => {
          handlers.onServiceAction?.(event.payload);
        }),
      );
    }
    return () => {
      for (const unlisten of unlisteners) unlisten();
    };
  } catch {
    return () => {};
  }
}
