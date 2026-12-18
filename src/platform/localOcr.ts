import wasmUrl from 'tesseract.js-core/tesseract-core-lstm.wasm?url';
import korUrl from '@tesseract.js-data/kor/4.0.0/kor.traineddata.gz?url';
import engUrl from '@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz?url';
import OcrWorker from './ocr.worker?worker&inline';
import type { ScanLine } from '../formats/pdfOcr';

export interface LocalOcrOptions {
  psm?: number;
  dpi?: number;
}

// Resolve bundled assets on the page. A blob worker has no usable base URL
// for the app's custom Tauri scheme.
export async function localOcr(imageBase64: string, signal: AbortSignal, options?: LocalOcrOptions): Promise<ScanLine[]> {
  return runWorker<ScanLine[]>({ jpeg: imageBase64, ...options }, signal);
}

export async function localOcrBatch(batchImages: string[], signal: AbortSignal, options?: LocalOcrOptions): Promise<ScanLine[][]> {
  return runWorker<ScanLine[][]>({ batchImages, ...options }, signal);
}

export function scoreDirections(images: string[], signal: AbortSignal) {
  return runWorker<number[]>({ images }, signal);
}

async function runWorker<T>(
  input: ({ jpeg: string } | { images: string[] } | { batchImages: string[] }) & LocalOcrOptions,
  signal: AbortSignal,
) {
  if (signal.aborted) throw new DOMException('Cancelled', 'AbortError');
  const [wasm, kor, eng] = await Promise.all([wasmUrl, korUrl, engUrl].map(async url => {
    const response = await fetch(url, { signal });
    if (!response.ok) throw Error('asset');
    return response.arrayBuffer();
  }));
  if (signal.aborted) throw new DOMException('Cancelled', 'AbortError');
  const worker = new OcrWorker();
  let cancel!: () => void;
  try {
    return await new Promise<T>((resolve, reject) => {
      cancel = () => reject(new DOMException('Cancelled', 'AbortError'));
      signal.addEventListener('abort', cancel, { once: true });
      worker.onerror = worker.onmessageerror = () => reject(Error('worker'));
      worker.onmessage = ({ data }) => {
        const result = 'images' in input ? data?.scores : 'batchImages' in input ? data?.batchLines : data?.lines;
        if (Array.isArray(result)) resolve(result as T);
        else reject(Error(data?.error || 'worker'));
      };
      worker.postMessage({ wasm, kor, eng, ...input }, [wasm, kor, eng]);
    });
  } finally {
    signal.removeEventListener('abort', cancel);
    worker.terminate();
  }
}
