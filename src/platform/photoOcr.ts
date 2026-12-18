import { invoke } from '@tauri-apps/api/core';
import { t } from '../i18n';
import { scanLineError, type ScanLine } from '../formats/scanLines';
import { isIosTauriRuntime, isTauriRuntime } from './runtime';
import { readNativeFilePath, saveBytesToDisk } from './fileSystem';

export function isAppleScanAvailable() {
  const os = (globalThis as { __OPENDOCS_OS__?: string }).__OPENDOCS_OS__;
  return isTauriRuntime() && (os === 'macos' || os === 'ios');
}

type Action = 'photo' | 'cancel' | 'save' | 'load' | 'list' | 'remove';

function scanLimit() {
  return Error(t('더 작은 이미지나 글이 적은 쪽을 선택하세요.', 'Choose a smaller image or less dense page.'));
}

// Vision can stall during model compilation on macOS even with CPU-only
// recognition. Use a disposable offline worker there. On iOS prefer Vision,
// but don't let a stuck request block later scans or overwrite a retry.
export async function recognizePage(
  imageBase64: string,
  signal: AbortSignal,
  options?: { psm?: number; dpi?: number },
): Promise<ScanLine[]> {
  if (!isAppleScanAvailable()) throw Error(t('Apple 앱에서 사용할 수 있습니다.', 'Requires the Apple app.'));
  if (!imageBase64 || imageBase64.length > 16 * 1024 * 1024) throw scanLimit();
  if (signal.aborted) throw new DOMException('Cancelled', 'AbortError');
  if (isIosTauriRuntime() && !options?.psm) {
    const key = crypto.randomUUID?.() ?? String(Date.now()) + Math.random();
    let finish!: (result: null) => void;
    const deadline = new Promise<null>(resolve => { finish = resolve; });
    const cancel = () => {
      finish(null);
      void appleScan('cancel', key).catch(() => {});
    };
    const timer = window.setTimeout(cancel, 25000);
    signal.addEventListener('abort', cancel, { once: true });
    let result: ScanLine[] | null = null;
    try {
      result = await Promise.race([
        invoke<ScanLine[]>('apple_scan', { action: 'ocr', key, payload: imageBase64 }),
        deadline,
      ]);
    } catch (error) {
      if (error === 'limit') throw scanLimit();
    } finally {
      window.clearTimeout(timer);
      signal.removeEventListener('abort', cancel);
    }
    const error = scanLineError(result);
    if (error === 'limit') throw scanLimit();
    if (!error && result?.length && !signal.aborted) return result;
  }
  if (signal.aborted) throw new DOMException('Cancelled', 'AbortError');
  try {
    const { localOcr } = await import('./localOcr');
    const result = await (options ? localOcr(imageBase64, signal, options) : localOcr(imageBase64, signal));
    const error = scanLineError(result);
    if (error) throw Error(error);
    return result;
  } catch (error) {
    if (signal.aborted) throw new DOMException('Cancelled', 'AbortError');
    if (error instanceof Error && error.message === 'limit') throw scanLimit();
    throw Error(t('글자 인식을 완료하지 못했습니다. 다시 시도하세요.', 'Could not recognize the page. Try again.'));
  }
}

export async function appleScan<T>(action: Action, key = '', payload = ''): Promise<T> {
  if (!isAppleScanAvailable()) throw Error(t('Apple 앱에서 사용할 수 있습니다.', 'Requires the Apple app.'));
  try {
    return await invoke<T>('apple_scan', { action, key, payload });
  } catch (error) {
    if (error === 'duplicate') throw Error(t('이미 사용 중인 이름입니다.', 'Name already in use.'));
    if (error === 'busy') throw Error(t('이전 인식이 끝나면 다시 시도하세요.', 'Retry after the previous scan finishes.'));
    if (action === 'photo') {
      if (error === 'limit') throw scanLimit();
      throw Error(t('이미지를 읽지 못했습니다. 방향과 파일 형식을 확인하세요.', 'Cannot read image. Check orientation and format.'));
    }
    throw Error(error === 'limit' ? t('서명은 8개까지, 각 256 KB 이내로 보관합니다.', 'Up to 8 signatures, 256 KB each.')
      : t('키체인 작업에 실패했습니다. 기기 잠금과 접근 권한을 확인하세요.', 'Keychain failed. Check device lock and permissions.'));
  }
}

export async function pickPhotoPdf(): Promise<{name:string;bytes:Uint8Array}|null> {
  if (!isAppleScanAvailable()) throw Error(t('Apple 앱에서 사용할 수 있습니다.', 'Requires the Apple app.'));
  const file = await chooseImage();
  if (!file) return null;
  if (file.size > 12 * 1024 * 1024) throw Error(t('12 MB 이하 사진을 선택하세요.', 'Choose a photo up to 12 MB.'));
  const payload = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = reader.onabort = () => reject(Error(t('사진을 읽지 못했습니다.', 'Cannot read photo.')));
    reader.onload = () => resolve(String(reader.result).split(',')[1]);
    reader.readAsDataURL(file);
  });
  const jpeg = await appleScan<string>('photo', '', payload);
  const { PDFDocument } = await import('pdf-lib');
  const pdf = await PDFDocument.create();
  const image = await pdf.embedJpg(jpeg);
  const size = image.scale(792 / Math.max(image.width, image.height));
  pdf.addPage([size.width, size.height]).drawImage(image, size);
  return {name: file.name.replace(/\.[^.]+$/, '') + '-scan.pdf', bytes: await pdf.save()};
}

export async function saveScanCopy(name: string, bytes: Uint8Array, nativePath?: string) {
  if (isIosTauriRuntime()) {
    return (await saveBytesToDisk(name, bytes, { forceSaveAs: true, mimeType: 'application/pdf' })).savedName;
  }
  const { save } = await import('@tauri-apps/plugin-dialog');
  const path = await save({ defaultPath: name, filters: [{ name: 'PDF', extensions: ['pdf'] }] });
  if (!path) throw new DOMException('Cancelled', 'AbortError');
  const error = t('새 PDF 파일 이름을 선택하세요. 기존 파일은 덮어쓸 수 없습니다.', 'Choose a new PDF name. Existing files cannot be replaced.');
  if (path.normalize().toLowerCase() === nativePath?.normalize().toLowerCase()) throw Error(error);
  try {
    await invoke('save_scan_copy', { path, bytes: Array.from(bytes) });
  } catch (reason) {
    throw Error(reason === 'destination' || reason === 'invalid' ? error : t('PDF 사본을 저장하지 못했습니다.', 'Could not save PDF copy.'));
  }
  return path.split('/').pop() ?? name;
}

async function chooseImage() {
  // Older WebKit cannot report cancellation of a file input.
  if (!('oncancel' in document.createElement('input'))) {
    const { open } = await import('@tauri-apps/plugin-dialog');
    const path = await open({multiple:false, pickerMode:'document', fileAccessMode:'scoped',
      filters:[{name:'JPEG / PNG / HEIC',extensions:['jpg','jpeg','png','heic','heif']}]});
    if (!path) return null;
    const selected = await readNativeFilePath(path,12*1024*1024);
    return new File([selected.bytes.slice()],selected.name);
  }
  return new Promise<File | null>((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'image/jpeg,image/png,image/heic,image/heif,.heic,.heif';
    input.onchange = () => resolve(input.files?.[0] ?? null);
    input.oncancel = () => resolve(null);
    input.click();
  });
}
