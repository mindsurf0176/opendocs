import { useEffect, useRef, useState } from 'react';
import { ArrowDown, ArrowUp, Download, FilePlus2, FolderOutput, Layers, Loader2, Printer, Trash2, X } from 'lucide-react';
import { serializeDocumentToBytes } from '../formats';
import type { PdfCompressionPreset } from '../formats/pdfCompress';
import {
  packageBatchResultsAsZip,
  runBatchOperation,
  type BatchInputItem,
  type BatchOperation,
  type BatchProgress,
  type BatchRunResult,
} from '../platform/batchProcessor';
import { pickLocalFiles, saveBytesToDisk } from '../platform/fileSystem';
import { batchPrintPdfsOnMac, macNativeAvailable } from '../platform/macNative';
import { isTauriRuntime } from '../platform/runtime';
import type { OpenDocument } from '../types/document';
import { t } from '../i18n';

export function BatchModal({
  open,
  initialOperation = 'convert-pdf',
  initialFiles = [],
  openDocs = [],
  onClose,
  onNotify,
}: {
  open: boolean;
  initialOperation?: BatchOperation;
  initialFiles?: BatchInputItem[];
  openDocs?: OpenDocument[];
  onClose: () => void;
  onNotify?: (type: 'ok' | 'error', msg: string) => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const abortRef = useRef<AbortController | null>(null);
  const [items, setItems] = useState<BatchInputItem[]>(initialFiles);
  const [operation, setOperation] = useState<BatchOperation>(initialOperation);
  const [preset, setPreset] = useState<PdfCompressionPreset>('balanced');
  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState<BatchProgress | null>(null);
  const [result, setResult] = useState<BatchRunResult | null>(null);

  useEffect(() => {
    if (open) {
      setOperation(initialOperation);
      if (initialFiles.length) setItems(initialFiles);
      setResult(null);
      setProgress(null);
      dialog.current?.showModal();
    } else if (dialog.current?.open) {
      dialog.current.close();
    }
  }, [open, initialOperation, initialFiles]);

  const addPickedFiles = async () => {
    try {
      const picked = await pickLocalFiles();
      const next: BatchInputItem[] = [];
      for (const f of picked) {
        const read = await f.read();
        next.push({
          id: `batch-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
          name: read.name,
          bytes: read.bytes,
          nativePath: read.nativePath,
        });
      }
      if (next.length) {
        setItems((prev) => [...prev, ...next]);
        setResult(null);
      }
    } catch (err) {
      if ((err as Error).name !== 'AbortError') {
        onNotify?.('error', (err as Error).message || t('파일을 불러오지 못했습니다.', 'Could not read files.'));
      }
    }
  };

  const addCurrentlyOpenDocs = async () => {
    const added: BatchInputItem[] = [];
    for (const doc of openDocs) {
      if (items.some((i) => i.name === doc.name && i.nativePath === doc.nativePath)) continue;
      try {
        const { bytes } = await serializeDocumentToBytes(doc);
        added.push({
          id: `open-${doc.id}`,
          name: doc.name,
          bytes,
          nativePath: doc.nativePath,
        });
      } catch {
        // Skip docs that cannot serialize
      }
    }
    if (added.length) {
      setItems((prev) => [...prev, ...added]);
      setResult(null);
    }
  };

  const moveItem = (index: number, delta: -1 | 1) => {
    const target = index + delta;
    if (target < 0 || target >= items.length) return;
    setItems((prev) => {
      const next = [...prev];
      const [item] = next.splice(index, 1);
      next.splice(target, 0, item);
      return next;
    });
    setResult(null);
  };

  const executeBatch = async () => {
    if (!items.length || busy) return;
    abortRef.current?.abort();
    const controller = new AbortController();
    abortRef.current = controller;
    setBusy(true);
    setResult(null);
    try {
      const res = await runBatchOperation(items, {
        operation,
        compressPreset: preset,
        mergedFileName: 'opendocs-merged.pdf',
        signal: controller.signal,
        onProgress: setProgress,
      });
      setResult(res);

      if (operation === 'batch-print' && !res.cancelled && res.successCount > 0) {
        const blobs = res.items
          .filter((r) => r.ok && r.bytes)
          .map((r) => ({ name: r.outputName ?? r.name, bytes: r.bytes! }));
        if (macNativeAvailable()) {
          await batchPrintPdfsOnMac(blobs);
          onNotify?.('ok', t(`PDF ${blobs.length}건 인쇄 창을 열었습니다.`, `Opened macOS print dialog for ${blobs.length} PDFs.`));
        } else {
          const { mergePdfBytes } = await import('../formats/pdf');
          const combined = await mergePdfBytes(blobs.map((b) => b.bytes));
          const url = URL.createObjectURL(new Blob([Uint8Array.from(combined)], { type: 'application/pdf' }));
          const win = window.open(url, '_blank');
          if (!win) {
            await saveBytesToDisk('opendocs-batch-print.pdf', combined, { mimeType: 'application/pdf', forceSaveAs: true });
          } else {
            window.setTimeout(() => URL.revokeObjectURL(url), 60_000);
          }
        }
      }
    } catch (err) {
      onNotify?.('error', (err as Error).message || t('일괄 처리 중 오류가 발생했습니다.', 'Batch processing failed.'));
    } finally {
      setBusy(false);
    }
  };

  const saveResults = async () => {
    if (!result) return;
    try {
      if (result.operation === 'merge-pdf' && result.mergedBytes) {
        await saveBytesToDisk(result.mergedName ?? 'merged.pdf', result.mergedBytes, {
          mimeType: 'application/pdf',
          forceSaveAs: true,
        });
        onNotify?.('ok', t('병합된 PDF를 저장했습니다.', 'Saved merged PDF.'));
        return;
      }

      const okItems = result.items.filter((i) => i.ok && i.bytes);
      if (!okItems.length) return;

      if (okItems.length === 1) {
        const single = okItems[0];
        await saveBytesToDisk(single.outputName ?? 'output.pdf', single.bytes!, {
          mimeType: 'application/pdf',
          forceSaveAs: true,
        });
        onNotify?.('ok', t('결과 PDF를 저장했습니다.', 'Saved PDF result.'));
        return;
      }

      if (isTauriRuntime()) {
        try {
          const dialogMod = await import('@tauri-apps/plugin-dialog');
          const folder = await dialogMod.open({ directory: true, multiple: false, title: t('저장할 폴더 선택', 'Choose output folder') });
          if (typeof folder === 'string' && folder) {
            const { invoke } = await import('@tauri-apps/api/core');
            const used = new Set<string>();
            for (const item of okItems) {
              let outName = item.outputName ?? `${item.name}.pdf`;
              let suffix = 2;
              while (used.has(outName.toLowerCase())) {
                outName = outName.replace(/(\.[^.]+)?$/, `-${suffix++}$1`);
              }
              used.add(outName.toLowerCase());
              const sep = folder.endsWith('/') || folder.endsWith('\\') ? '' : '/';
              await invoke('write_local_file', {
                path: `${folder}${sep}${outName}`,
                bytes: Array.from(item.bytes!),
                expectedSha256: null,
              });
            }
            onNotify?.('ok', t(`${okItems.length}개 파일을 선택한 폴더에 저장했습니다.`, `Saved ${okItems.length} files to the selected folder.`));
            return;
          }
        } catch {
          // Fall back to ZIP download if directory selection is unavailable
        }
      }

      const zipBytes = await packageBatchResultsAsZip(result);
      await saveBytesToDisk('opendocs-batch-results.zip', zipBytes, {
        mimeType: 'application/zip',
        forceSaveAs: true,
      });
      onNotify?.('ok', t('결과 파일을 ZIP으로 내려받았습니다.', 'Downloaded batch results as ZIP.'));
    } catch (err) {
      if ((err as Error).name !== 'AbortError') {
        onNotify?.('error', (err as Error).message || t('결과를 저장하지 못했습니다.', 'Could not save results.'));
      }
    }
  };

  if (!open) return null;

  return (
    <dialog
      ref={dialog}
      aria-labelledby="batch-modal-title"
      data-testid="batch-modal"
      onCancel={(e) => {
        if (busy) {
          e.preventDefault();
          return;
        }
        onClose();
      }}
      className="m-auto w-[min(38rem,95vw)] max-h-[88dvh] overflow-y-auto rounded-xl border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)] p-4 shadow-xl backdrop:bg-black/40 text-sm"
    >
      <div className="flex items-center gap-2 border-b border-[var(--border)] pb-2.5">
        <Layers className="w-4 h-4 text-[var(--accent)]" />
        <h2 id="batch-modal-title" className="font-semibold text-base flex-1">
          {t('문서 일괄 처리', 'Batch document processing')}
        </h2>
        <button
          type="button"
          disabled={busy}
          onClick={onClose}
          className="toolbar-icon-btn"
          aria-label={t('닫기', 'Close')}
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      <div className="mt-3 space-y-3">
        <div className="grid grid-cols-2 sm:grid-cols-4 gap-1.5 text-xs">
          {([
            ['convert-pdf', t('PDF 일괄 변환', 'Convert to PDF')],
            ['merge-pdf', t('하나의 PDF로 병합', 'Merge to PDF')],
            ['compress-pdf', t('PDF 일괄 압축', 'Compress PDF')],
            ['batch-print', t('일괄 인쇄', 'Batch print')],
          ] as Array<[BatchOperation, string]>).map(([op, label]) => (
            <button
              key={op}
              type="button"
              disabled={busy}
              onClick={() => { setOperation(op); setResult(null); }}
              className={`min-h-10 px-2.5 py-1.5 rounded-lg border font-medium ${
                operation === op
                  ? 'border-[var(--accent)] bg-[var(--accent-soft)] text-[var(--accent)]'
                  : 'border-[var(--border)] bg-[var(--surface-muted)]/40'
              }`}
            >
              {label}
            </button>
          ))}
        </div>

        {operation === 'compress-pdf' && (
          <div className="flex flex-wrap items-center gap-2 rounded-lg border border-[var(--border)] bg-[var(--surface-muted)]/30 p-2 text-xs">
            <span className="font-medium text-[var(--text-secondary)]">{t('압축 수준:', 'Compression preset:')}</span>
            {([
              ['lossless', t('무손실 (구조 정리)', 'Lossless')],
              ['balanced', t('균형 (150dpi 추천)', 'Balanced (recommended)')],
              ['compact', t('최소 용량 (110dpi)', 'Compact (smallest)')],
            ] as Array<[PdfCompressionPreset, string]>).map(([p, label]) => (
              <button
                key={p}
                type="button"
                disabled={busy}
                onClick={() => setPreset(p)}
                className={`px-2 py-1 rounded border ${
                  preset === p ? 'border-[var(--accent)] bg-[var(--accent)] text-white' : 'border-[var(--border)] bg-[var(--surface)]'
                }`}
              >
                {label}
              </button>
            ))}
          </div>
        )}

        <div className="flex flex-wrap items-center gap-2">
          <button type="button" disabled={busy} onClick={() => void addPickedFiles()} className="toolbar-btn gap-1">
            <FilePlus2 className="w-3.5 h-3.5" />
            <span>{t('파일 추가…', 'Add files…')}</span>
          </button>
          {openDocs.length > 0 && (
            <button type="button" disabled={busy} onClick={() => void addCurrentlyOpenDocs()} className="toolbar-btn gap-1">
              <FolderOutput className="w-3.5 h-3.5" />
              <span>{t(`열린 문서 추가 (${openDocs.length})`, `Add open docs (${openDocs.length})`)}</span>
            </button>
          )}
          {items.length > 0 && !busy && (
            <button type="button" onClick={() => { setItems([]); setResult(null); }} className="ml-auto text-xs text-[var(--text-secondary)] underline">
              {t('목록 비우기', 'Clear list')}
            </button>
          )}
        </div>

        <div className="rounded-lg border border-[var(--border)] bg-[var(--surface-muted)]/20 max-h-56 overflow-y-auto divide-y divide-[var(--border)]">
          {items.length === 0 ? (
            <p className="p-4 text-center text-xs text-[var(--text-secondary)]">
              {t('PDF, DOCX, HWPX, XLSX, PPTX, Markdown 파일을 추가하세요. 순차 처리되어 안정적으로 동작합니다.', 'Add PDF, DOCX, HWPX, XLSX, PPTX, or Markdown files. Files are processed sequentially.')}
            </p>
          ) : (
            items.map((item, idx) => {
              const resItem = result?.items.find((r) => r.id === item.id);
              return (
                <div key={item.id} className="flex items-center gap-2 px-2.5 py-2 text-xs">
                  <span className="tabular-nums text-[var(--text-secondary)] w-5 shrink-0">{idx + 1}.</span>
                  <div className="min-w-0 flex-1">
                    <div className="truncate font-medium">{item.name}</div>
                    {resItem && (
                      <div className={resItem.ok ? 'text-emerald-700 dark:text-emerald-300' : 'text-rose-600'}>
                        {resItem.ok ? resItem.meta : resItem.error}
                      </div>
                    )}
                  </div>
                  {!busy && (
                    <div className="flex items-center gap-0.5 shrink-0">
                      <button type="button" disabled={idx === 0} onClick={() => moveItem(idx, -1)} className="toolbar-icon-btn w-7 h-7 disabled:opacity-30" aria-label={t('위로', 'Move up')}>
                        <ArrowUp className="w-3.5 h-3.5" />
                      </button>
                      <button type="button" disabled={idx === items.length - 1} onClick={() => moveItem(idx, 1)} className="toolbar-icon-btn w-7 h-7 disabled:opacity-30" aria-label={t('아래로', 'Move down')}>
                        <ArrowDown className="w-3.5 h-3.5" />
                      </button>
                      <button type="button" onClick={() => setItems((prev) => prev.filter((x) => x.id !== item.id))} className="toolbar-icon-btn w-7 h-7 text-rose-600" aria-label={t('제거', 'Remove')}>
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  )}
                </div>
              );
            })
          )}
        </div>

        {progress && busy && (
          <div className="space-y-1 text-xs" role="status">
            <div className="flex justify-between">
              <span className="truncate font-medium">{progress.step} ({progress.fileName})</span>
              <span className="tabular-nums">{progress.current} / {progress.total}</span>
            </div>
            <div className="h-1.5 w-full rounded bg-[var(--surface-muted)] overflow-hidden">
              <div
                className="h-full bg-[var(--accent)] transition-all"
                style={{ width: `${Math.round((progress.current / Math.max(1, progress.total)) * 100)}%` }}
              />
            </div>
          </div>
        )}

        <div className="flex flex-wrap items-center justify-end gap-2 pt-2 border-t border-[var(--border)]">
          {busy ? (
            <button type="button" onClick={() => abortRef.current?.abort()} className="toolbar-btn text-rose-600">
              {t('중단', 'Cancel')}
            </button>
          ) : (
            <>
              <button type="button" onClick={onClose} className="toolbar-btn">
                {t('닫기', 'Close')}
              </button>
              {result && result.successCount > 0 && result.operation !== 'batch-print' && (
                <button type="button" onClick={() => void saveResults()} className="toolbar-btn gap-1 text-emerald-700 dark:text-emerald-300 font-semibold">
                  <Download className="w-3.5 h-3.5" />
                  <span>{t('결과 저장', 'Save outputs')}</span>
                </button>
              )}
              <button
                type="button"
                disabled={!items.length}
                onClick={() => void executeBatch()}
                data-testid="batch-run-btn"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[var(--accent)] text-white text-xs font-semibold disabled:opacity-40"
              >
                {busy ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : operation === 'batch-print' ? <Printer className="w-3.5 h-3.5" /> : <Layers className="w-3.5 h-3.5" />}
                <span>
                  {operation === 'batch-print'
                    ? t(`${items.length}개 인쇄 실행`, `Print ${items.length}`)
                    : t(`${items.length}개 일괄 실행`, `Run batch (${items.length})`)}
                </span>
              </button>
            </>
          )}
        </div>
      </div>
    </dialog>
  );
}
