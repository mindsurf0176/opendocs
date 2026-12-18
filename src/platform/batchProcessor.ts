import JSZip from 'jszip';
import { openDocumentFromBytes } from '../formats';
import { convertDocumentToTarget } from '../formats/convert';
import { mergePdfBytes } from '../formats/pdf';
import { compressPdfBytes, type PdfCompressionPreset } from '../formats/pdfCompress';
import { replaceExtension } from '../formats/registry';
import { t } from '../i18n';

export type BatchOperation = 'convert-pdf' | 'merge-pdf' | 'compress-pdf' | 'batch-print';

export interface BatchInputItem {
  id: string;
  name: string;
  bytes: Uint8Array;
  nativePath?: string;
}

export interface BatchProgress {
  current: number;
  total: number;
  fileName: string;
  step: string;
}

export interface BatchItemResult {
  id: string;
  name: string;
  ok: boolean;
  outputName?: string;
  bytes?: Uint8Array;
  savedBytes?: number;
  keptOriginal?: boolean;
  error?: string;
  meta?: string;
}

export interface BatchRunResult {
  operation: BatchOperation;
  items: BatchItemResult[];
  mergedBytes?: Uint8Array;
  mergedName?: string;
  successCount: number;
  failCount: number;
  cancelled?: boolean;
}

export interface BatchRunOptions {
  operation: BatchOperation;
  compressPreset?: PdfCompressionPreset;
  unicodeFontBytes?: Uint8Array;
  mergedFileName?: string;
  signal?: AbortSignal;
  onProgress?: (progress: BatchProgress) => void;
}

async function itemToPdfBytes(
  item: BatchInputItem,
  unicodeFontBytes?: Uint8Array,
): Promise<Uint8Array> {
  if (/\.pdf$/i.test(item.name)) {
    return Uint8Array.from(item.bytes);
  }
  const doc = await openDocumentFromBytes(item.name, item.bytes, {
    nativePath: item.nativePath,
  });
  const converted = await convertDocumentToTarget(doc, 'pdf', { unicodeFontBytes });
  return converted.bytes;
}

/**
 * Sequential batch processor.
 * Runs strictly one document at a time to prevent lock contention with the
 * macOS original_renderer (`JOB`) and print queues (`PRINT_QUEUE`).
 */
export async function runBatchOperation(
  inputs: ReadonlyArray<BatchInputItem>,
  options: BatchRunOptions,
): Promise<BatchRunResult> {
  const results: BatchItemResult[] = [];
  const pdfChunksForMerge: Uint8Array[] = [];
  const total = inputs.length;

  for (let i = 0; i < total; i++) {
    if (options.signal?.aborted) {
      return {
        operation: options.operation,
        items: results,
        successCount: results.filter((r) => r.ok).length,
        failCount: results.filter((r) => !r.ok).length,
        cancelled: true,
      };
    }

    const item = inputs[i];
    options.onProgress?.({
      current: i + 1,
      total,
      fileName: item.name,
      step:
        options.operation === 'compress-pdf'
          ? t('PDF 압축 중…', 'Compressing PDF…')
          : options.operation === 'batch-print'
            ? t('인쇄용 PDF 준비 중…', 'Preparing PDF for print…')
            : options.operation === 'merge-pdf'
              ? t('병합할 PDF 준비 중…', 'Preparing PDF to merge…')
              : t('PDF로 변환 중…', 'Converting to PDF…'),
    });

    try {
      const pdfBytes = await itemToPdfBytes(item, options.unicodeFontBytes);
      if (options.signal?.aborted) {
        return {
          operation: options.operation,
          items: results,
          successCount: results.filter((r) => r.ok).length,
          failCount: results.filter((r) => !r.ok).length,
          cancelled: true,
        };
      }

      if (options.operation === 'compress-pdf') {
        const compressed = await compressPdfBytes(pdfBytes, options.compressPreset ?? 'balanced');
        const outName = replaceExtension(item.name, 'pdf').replace(/\.pdf$/i, '-compressed.pdf');
        const pct = compressed.originalBytes
          ? Math.round((compressed.savedBytes / compressed.originalBytes) * 100)
          : 0;
        results.push({
          id: item.id,
          name: item.name,
          ok: true,
          outputName: outName,
          bytes: compressed.bytes,
          savedBytes: compressed.savedBytes,
          keptOriginal: compressed.keptOriginal,
          meta: compressed.keptOriginal
            ? t('이미 최적 크기(원본 유지)', 'Already compact (original kept)')
            : t(`-${pct}% (${(compressed.finalBytes / 1024).toFixed(0)} KB)`, `-${pct}% (${(compressed.finalBytes / 1024).toFixed(0)} KB)`),
        });
      } else if (options.operation === 'merge-pdf') {
        pdfChunksForMerge.push(pdfBytes);
        results.push({
          id: item.id,
          name: item.name,
          ok: true,
          outputName: replaceExtension(item.name, 'pdf'),
          bytes: pdfBytes,
          meta: `${(pdfBytes.byteLength / 1024).toFixed(0)} KB`,
        });
      } else {
        const outName = replaceExtension(item.name, 'pdf');
        results.push({
          id: item.id,
          name: item.name,
          ok: true,
          outputName: outName,
          bytes: pdfBytes,
          meta: `${(pdfBytes.byteLength / 1024).toFixed(0)} KB`,
        });
      }
    } catch (err) {
      results.push({
        id: item.id,
        name: item.name,
        ok: false,
        error: err instanceof Error ? err.message : String(err),
      });
    }
  }

  let mergedBytes: Uint8Array | undefined;
  let mergedName: string | undefined;
  if (options.operation === 'merge-pdf' && pdfChunksForMerge.length > 0 && !options.signal?.aborted) {
    options.onProgress?.({
      current: total,
      total,
      fileName: options.mergedFileName ?? 'merged.pdf',
      step: t('PDF 하나로 병합 중…', 'Merging into one PDF…'),
    });
    mergedBytes = await mergePdfBytes(pdfChunksForMerge);
    mergedName = options.mergedFileName ?? 'merged.pdf';
  }

  return {
    operation: options.operation,
    items: results,
    mergedBytes,
    mergedName,
    successCount: results.filter((r) => r.ok).length,
    failCount: results.filter((r) => !r.ok).length,
  };
}

export async function packageBatchResultsAsZip(result: BatchRunResult): Promise<Uint8Array> {
  const zip = new JSZip();
  const used = new Set<string>();
  const uniqueName = (raw: string) => {
    let candidate = raw;
    let idx = 2;
    while (used.has(candidate.toLowerCase())) {
      candidate = raw.replace(/(\.[^.]+)?$/, `-${idx++}$1`);
    }
    used.add(candidate.toLowerCase());
    return candidate;
  };
  for (const item of result.items) {
    if (!item.ok || !item.bytes) continue;
    zip.file(uniqueName(item.outputName ?? replaceExtension(item.name, 'pdf')), item.bytes);
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
