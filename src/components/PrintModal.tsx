import { t } from '../i18n';
import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { FileOutput, Printer, X, Loader2, Columns2 } from 'lucide-react';
import { LayoutComparison } from './LayoutComparison';
import { OriginalAppOutput } from './OriginalAppOutput';
import { originalApps, supportsOriginalApp, type ApplicationOutput } from '../platform/originalRender';
import type { OpenDocument } from '../types/document';
import {
  buildPdfPrintPreview,
  buildPrintPreview,
  canPrintOriginal,
  getDefaultPrintSettings,
  paginateMacPrintHtml,
  printHtmlViaIframe,
  type PrintPreview,
  type PrintSettings,
} from '../platform/printExport';
import { createOriginalOfficePrintPdf } from '../platform/printPdf';
import { PrintPageRangeError, validatePrintPageRange } from '../platform/printPageRange';
import { isTauriRuntime, isIosTauriRuntime, saveBytesToDisk } from '../platform/fileSystem';

interface PrintModalProps {
  open: boolean;
  initialApplication?: boolean;
  initialCompare?: boolean;
  paired?: boolean;
  pinned?: ApplicationOutput;
  beforeOutput?: ApplicationOutput;
  stale?: boolean;
  onPin?: (output: ApplicationOutput) => void;
  doc: OpenDocument;
  onClose: () => void;
}

export function PrintModal({
  open, doc, onClose, initialCompare = false, initialApplication = false,
  paired = false, pinned, beforeOutput, onPin, stale,
}: PrintModalProps) {
  const [comparing, setComparing] = useState(initialCompare || paired);
  const [compareOutputs, setCompareOutputs] = useState(paired);
  const [application, setApplication] = useState(!initialCompare && (initialApplication || !!pinned || !!stale));
  // Follow a refreshed pin until the user selects another output in this dialog.
  const [result, setResult] = useState<{ doc: OpenDocument; output?: ApplicationOutput }>();
  const appMode = application && supportsOriginalApp(doc);
  const output = appMode ? (result?.doc === doc ? result.output : pinned) : undefined;
  const [settings, setSettings] = useState<PrintSettings>(() => getDefaultPrintSettings(doc));
  const [previewHtml, setPreviewHtml] = useState('');
  const [loading, setLoading] = useState(true);
  const [frameReady, setFrameReady] = useState(false);
  const [originalFallback, setOriginalFallback] = useState(false);
  const [previewFailed, setPreviewFailed] = useState(false);
  const [preview, setPreview] = useState<PrintPreview>();
  const [pageCount, setPageCount] = useState<number>();
  const [rangeInput, setRangeInput] = useState('');
  const [rangeError, setRangeError] = useState('');
  const [confirmedFallback, setConfirmedFallback] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [exportMessage, setExportMessage] = useState('');
  const isMacApp = isTauriRuntime() && !isIosTauriRuntime() && /Macintosh/.test(navigator.userAgent);
  const previewIframeRef = useRef<HTMLIFrameElement>(null);
  const nativePagination = useRef<{ html: string; bytes: Uint8Array } | undefined>(undefined);
  const hasOriginalOffice = canPrintOriginal(doc);
  const useOriginalOffice = hasOriginalOffice && (settings.officeSource === 'original' || settings.officeSource === 'layout');
  const showOriginalOffice = appMode || (useOriginalOffice && !originalFallback);

  useEffect(() => {
    if (!open) return;
    setSettings(getDefaultPrintSettings(doc));
    setRangeInput('');
    setRangeError('');
    setPageCount(undefined);
    nativePagination.current = undefined;
  }, [open, doc.id, doc.dirty]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (comparing && !initialCompare && !paired) setComparing(false);
        else onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose, comparing, initialCompare, paired]);

  useLayoutEffect(() => {
    if (!open) return;
    const controller = new AbortController();
    setLoading(true);
    setFrameReady(false);
    setPreviewHtml('');
    setOriginalFallback(false);
    setConfirmedFallback(false);
    setPreviewFailed(false);
    setPreview(undefined);
    setRangeError('');
    setExportMessage('');
    if ((comparing && (!compareOutputs || (output && beforeOutput))) || (appMode && !output)) {
      setPageCount(undefined);
      setLoading(false);
      return;
    }
    const prepare = async () => {
      if (output) return buildPdfPrintPreview(doc.name, output.pdf, settings.pageRange, controller.signal);
      const built = await buildPrintPreview(doc, settings, controller.signal);
      controller.signal.throwIfAborted();
      if (built.pageCount !== undefined) return built;
      if (!isMacApp) {
        if (settings.pageRange) throw new PrintPageRangeError(undefined, t('이 문서의 페이지 범위는 시스템 인쇄 창에서 지정하세요.', "Choose a page range in the system print dialog."));
        return built;
      }
      const bytes = nativePagination.current?.html === built.html ? nativePagination.current.bytes
        : await paginateMacPrintHtml(built.html, settings, controller.signal);
      controller.signal.throwIfAborted();
      nativePagination.current = { html: built.html, bytes };
      const paginated = await buildPdfPrintPreview(doc.name, bytes, settings.pageRange, controller.signal);
      return { ...paginated, originalOfficeFallback: built.originalOfficeFallback };
    };
    const timer = window.setTimeout(() => {
      void prepare()
        .then((result) => {
          if (controller.signal.aborted) return;
          setOriginalFallback(Boolean(result.originalOfficeFallback));
          setPageCount(result.pageCount);
          setPreview(result);
          setPreviewHtml(result.html);
        })
        .catch((error) => {
          if (controller.signal.aborted) return;
          if (error instanceof PrintPageRangeError) {
            setPageCount(error.pageCount);
            setRangeError(error.message);
          } else {
            setPageCount(undefined);
            setPreviewFailed(true);
          }
        })
        .finally(() => {
          if (!controller.signal.aborted) setLoading(false);
        });
    }, isMacApp || settings.pageRange ? 180 : 0);
    return () => { window.clearTimeout(timer); controller.abort(); };
  }, [open, doc, settings, isMacApp, appMode, output, comparing, compareOutputs, beforeOutput]);

  if (!open) return null;
  if (comparing && (!compareOutputs || (output && beforeOutput))) return (
    <LayoutComparison doc={doc} output={output} beforeOutput={compareOutputs ? beforeOutput : undefined}
      onClose={initialCompare || paired ? onClose : () => setComparing(false)} />
  );

  const officePages = preview?.officePages;
  const pdfBytes = preview?.pdfBytes;
  const canSavePdf = Boolean(pdfBytes || officePages?.length);
  const disabled = loading || !frameReady || !previewHtml || exporting ||
    (appMode && !output) || (originalFallback && !confirmedFallback) || rangeInput.trim() !== (settings.pageRange ?? '');

  const changeOutput = (next?: ApplicationOutput) => {
    setResult({ doc, output: next });
    setRangeInput('');
    setPageCount(undefined);
    setSettings(current => current.pageRange ? { ...current, pageRange: undefined } : current);
  };

  const applyRange = (input: string) => {
    setRangeInput(input);
    const value = input.trim();
    try {
      if (value) validatePrintPageRange(value);
      setRangeError('');
      setSettings((current) => (current.pageRange ?? '') === value ? current : { ...current, pageRange: value || undefined });
    } catch (error) {
      if (error instanceof PrintPageRangeError) setRangeError(error.message);
    }
  };

  const useCurrentPage = () => {
    const frameDocument = previewIframeRef.current?.contentDocument;
    if (!frameDocument) return;
    const middle = (frameDocument.defaultView?.innerHeight ?? 0) / 2;
    const page = Array.from(frameDocument.querySelectorAll<HTMLElement>('[data-page-number]')).reduce<HTMLElement | undefined>((closest, candidate) => {
      const distance = (el: HTMLElement) => {
        const { top, bottom } = el.getBoundingClientRect();
        return Math.max(0, top - middle, middle - bottom);
      };
      return !closest || distance(candidate) < distance(closest) ? candidate : closest;
    }, undefined);
    if (page?.dataset.pageNumber) applyRange(page.dataset.pageNumber);
  };

  const savePdf = async () => {
    if (disabled || !canSavePdf) return;
    setExporting(true);
    setExportMessage('');
    try {
      const bytes = pdfBytes ?? await createOriginalOfficePrintPdf(officePages!);
      const stem = doc.name.replace(/\.[^./]+$/, '');
      const filename = output?.origin === 'reference' ? stem + t('-참고.pdf', "-reference.pdf") : stem + (doc.format === 'pdf' ? '-print' : '') + '.pdf';
      const { nativePath } = await saveBytesToDisk(filename, bytes, {
        forceSaveAs: true,
        protectedPath: doc.nativePath,
        protectedHandle: doc.nativeHandle,
        mimeType: 'application/pdf',
      });
      if (isMacApp && nativePath) {
        try {
          const { invoke } = await import('@tauri-apps/api/core');
          await invoke('open_print_pdf', { path: nativePath });
          setExportMessage(t('PDF를 저장했습니다. 미리보기 앱에서 인쇄할 수 있습니다.', "PDF saved. You can print it in Preview."));
        } catch {
          setExportMessage(t('PDF를 저장했지만 미리보기 앱을 열지 못했습니다. 저장한 PDF를 직접 열어 주세요.', "PDF saved. Open the saved PDF to print it."));
        }
      }
    } catch (error) {
      if (!(error instanceof DOMException && error.name === 'AbortError')) setExportMessage(t('PDF를 저장하지 못했습니다.', "Could not save the PDF."));
    } finally {
      setExporting(false);
    }
  };

  const handlePrintNow = async () => {
    if (disabled) return;
    if (isMacApp) return savePdf();
    if (previewIframeRef.current?.contentWindow) {
      previewIframeRef.current.contentWindow.focus();
      previewIframeRef.current.contentWindow.print();
    } else if (previewHtml) {
      printHtmlViaIframe(previewHtml);
    }
  };

  return (
    <div
      role="dialog"
      aria-label={t("인쇄 미리보기 및 설정", "Print preview and settings")}
      data-testid="print-modal"
      className="fixed inset-0 z-[60] bg-black/45 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-6"
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-5xl h-[86vh] rounded-xl border border-[var(--border)] bg-[var(--surface)] shadow-2xl flex flex-col overflow-hidden"
      >
        <div className="h-12 px-4 border-b border-[var(--border)] flex items-center justify-between shrink-0">
          <div className="flex min-w-0 items-center gap-2">
            <Printer className="w-4 h-4 text-[var(--accent)]" />
            <h2 className="text-sm font-semibold shrink-0">
              {output?.origin === 'reference' ? t('참고 PDF', "Reference PDF") : appMode ? t('원본 앱 출력', "Original app output") : t('인쇄 미리보기 및 설정', "Print preview and settings")}
            </h2>
            <span className="text-xs text-[var(--text-secondary)] truncate max-w-[260px]">
              · {doc.name}
            </span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="toolbar-icon-btn"
            aria-label={t("인쇄 창 닫기", "Close print dialog")}
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 min-h-0 flex flex-col md:flex-row overflow-hidden">
          {/* Live Preview Pane */}
          <div className="flex-1 min-h-0 bg-[var(--canvas)] p-4 sm:p-6 overflow-auto flex items-stretch justify-center relative">
            {loading && (
              <div className="absolute inset-0 z-10 bg-white/60 dark:bg-black/40 flex items-center justify-center gap-2 text-xs text-[var(--text-secondary)]">
                <Loader2 className="w-4 h-4 animate-spin" />
                <span>{t("인쇄 미리보기 준비 중…", "Preparing preview…")}</span>
              </div>
            )}
            {previewFailed && (
              <p role="alert" className="absolute inset-0 z-10 grid place-items-center px-4 text-center text-xs text-[var(--text-secondary)]">
                {t("인쇄 미리보기를 준비할 수 없습니다.", "Preview is unavailable.")}
              </p>
            )}
            {appMode && !output ? (
              <div className="self-center text-center text-sm max-w-xs space-y-2">
                <FileOutput className="mx-auto w-8 h-8 text-[var(--accent)]" />
                <h3 className="font-semibold">
                  {doc.format === 'hwp' || doc.format === 'hwpx' ? originalApps[doc.format].name : t('원본 앱', "Original app")} {t("출력 미리보기", "Output preview")}
                </h3>
                <p className="text-xs leading-relaxed text-[var(--text-secondary)]">
                  {doc.dirty ? t('현재 편집본을 기준으로 확인합니다.', 'Previewing your edits.') : t('원본 문서를 기준으로 확인합니다.', 'Previewing the original.')}<br />
                  {t("PDF를 열어도 작업 중인 문서는 바뀌지 않습니다.", "Opening a PDF does not change your working document.")}
                </p>
              </div>
            ) : (
              <div className="w-full max-w-[780px] h-full min-h-0 rounded-md border border-[var(--border)] bg-white shadow-md overflow-hidden">
                {previewHtml && (
                  <iframe
                    ref={previewIframeRef}
                    title={t("인쇄 미리보기", "Print preview")}
                    srcDoc={previewHtml}
                    onLoad={(event) => {
                      const frame = event.currentTarget;
                      const content = frame.contentDocument;
                      void content?.fonts.ready.then(() => {
                        if (frame === previewIframeRef.current && frame.contentDocument === content) setFrameReady(true);
                      });
                    }}
                    className="w-full h-full border-0 bg-white"
                  />
                )}
              </div>
            )}
          </div>

          {/* Settings Panel */}
          <aside className={`w-full ${appMode ? 'max-h-[54%]' : 'max-h-[48%]'} md:max-h-none md:w-[272px] border-t md:border-t-0 md:border-l border-[var(--border)] bg-[var(--surface)] flex flex-col overflow-hidden shrink-0`}>
            <div className="flex-1 min-h-0 overflow-y-auto p-3 md:p-4 space-y-3 md:space-y-4 text-xs">
              {hasOriginalOffice && (
                <div className="space-y-2">
                  <label className="block font-semibold text-[var(--text-secondary)]" htmlFor="office-print-source">
                    {t("인쇄 기준", "Print source")}
                  </label>
                  <select
                    id="office-print-source"
                    value={appMode ? 'application' : settings.officeSource ?? 'editor'}
                    disabled={exporting}
                    onChange={(e) => {
                      const value = e.target.value;
                      setApplication(value === 'application');
                      changeOutput(value === 'application' ? pinned : undefined);
                      if (value !== 'application') setSettings((s) => ({ ...s, officeSource: value as PrintSettings['officeSource'] }));
                    }}
                    className="w-full h-8 px-2.5 rounded-md border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)]"
                  >
                    <option value="original">{t("원본 양식", "Original layout")}</option>
                    {supportsOriginalApp(doc) && <option value="application">{t("원본 앱 출력", "Original app output")}</option>}
                    {doc.dirty && (supportsOriginalApp(doc) || doc.format === 'pdf') && (
                      <option value="layout">{t("편집한 원본 양식", "Edited layout")}</option>
                    )}
                    <option value="editor">{doc.format === 'pdf' ? t('용지에 맞춰 인쇄', "Fit to page") : t('편집 내용', "Edited content")}</option>
                  </select>
                  {appMode ? (
                    <>
                      {stale && !output && <p className="font-medium" role="status">{t("편집 후 이전 출력을 제외했습니다. 현재 문서의 출력을 다시 준비하세요.", "The preview is out of date. Generate a new one for the current document.")}</p>}
                      <OriginalAppOutput doc={doc} output={output} onOutput={changeOutput} disabled={exporting} />
                      {output && onPin && !previewFailed && (
                        <button type="button" data-testid="pin-output" className="toolbar-btn w-full justify-center gap-1"
                          disabled={disabled} onClick={() => { onPin(output); onClose(); }}>
                          <Columns2 size={14} />{output.origin === 'reference' ? t('참고 PDF 나란히 보기', "Compare with reference PDF") :
                            pinned === output ? t('고정한 출력 보기', "View pinned output") : t('이 문서에 전체 출력 고정', "Pin full output to document")}
                        </button>
                      )}
                      {output?.source && beforeOutput?.source && output !== beforeOutput && doc.dirty && (
                        <button type="button" data-testid="compare-outputs" className="toolbar-btn w-full justify-center gap-1"
                          disabled={disabled} onClick={() => { setCompareOutputs(true); setComparing(true); }}>
                          <Columns2 size={14} />{t("출력 전후 비교", "Compare outputs")}
                        </button>
                      )}
                      {output && !previewFailed && <p className="text-[var(--text-secondary)]">
                        {settings.pageRange ? t('선택한 쪽으로 새 PDF를 만듭니다.', "Create a PDF of the selected pages.") : t('전체 PDF는 받은 파일 그대로 저장합니다.', "Save the full PDF unchanged.")}
                      </p>}
                    </>
                  ) : originalFallback ? (
                    <>
                      <p role="status" className="text-[var(--text-secondary)]">{t("원본 양식을 준비하지 못해 편집 내용으로 표시합니다.", "Showing edited content because the original layout is unavailable.")}</p>
                      <label className="flex items-center gap-2">
                        <input type="checkbox" checked={confirmedFallback} onChange={(e) => setConfirmedFallback(e.target.checked)} />
                        {t("편집 내용을 인쇄합니다", "Printing edited content")}
                      </label>
                    </>
                  ) : showOriginalOffice && (
                    <>
                      <p className="text-[var(--text-secondary)]">
                        {supportsOriginalApp(doc) && t('OpenDocs에서 그린 양식입니다. ', "Layout rendered by OpenDocs. ")}
                        {settings.officeSource === 'layout' ? t('수정한 문서를 원래 용지와 여백으로 인쇄합니다.', "Print your edits on the original paper size with the original margins.") : doc.dirty
                          ? t('마지막 저장본을 인쇄합니다. 저장하지 않은 편집은 포함되지 않습니다.', "Print the last saved version without unsaved edits.")
                          : doc.format === 'pptx'
                            ? t('원본 슬라이드 크기로 한 장씩 인쇄합니다.', "Print one slide per page at its original size.")
                            : doc.payload.kind === 'spreadsheet'
                              ? t('파일에 저장된 인쇄 영역과 용지 설정을 사용합니다.', "Use the print area and paper settings in the file.")
                              : t('문서의 용지 크기·여백·쪽 나눔을 그대로 사용합니다.', "Keep the document’s paper size, margins and page breaks.")}
                      </p>
                      {doc.format === 'pptx' && (
                        <p className="text-[var(--text-secondary)]">{t("발표자 노트를 인쇄하려면 편집 내용을 선택하세요.", "Select edited content to print speaker notes.")}</p>
                      )}
                    </>
                  )}
                </div>
              )}
              {(output || (doc.dirty && (supportsOriginalApp(doc) || doc.format === 'pdf'))) && (
                <button type="button" data-testid="compare-layout" className="toolbar-btn w-full justify-center gap-1"
                  disabled={exporting || (Boolean(output) && (loading || previewFailed))}
                  onClick={() => { setCompareOutputs(false); setComparing(true); }}>
                  <Columns2 size={14} />{output ? t('OpenDocs와 비교', "Compare with OpenDocs") : t('편집 전후 비교', "Compare edits")}
                </button>
              )}
              {(!appMode || output) && (pageCount !== undefined || isMacApp || rangeInput) && (
                <div className="space-y-1.5">
                  <div className="flex items-center justify-between gap-2">
                    <label htmlFor="print-page-range" className="font-semibold text-[var(--text-secondary)]">{t("인쇄 범위", "Page range")}</label>
                    {pageCount !== undefined && <span className="text-[var(--text-secondary)]">{t("총", "Total")} {pageCount}{t("쪽", " pages")}</span>}
                  </div>
                  <div className="flex gap-1.5">
                    <input id="print-page-range" type="text" maxLength={256} value={rangeInput}
                      aria-invalid={Boolean(rangeError)} aria-describedby="print-range-hint"
                      placeholder={t("예: 2–5, 8", "e.g. 2–5, 8")} onChange={(e) => applyRange(e.target.value)}
                      className="w-full min-w-0 h-8 px-2 rounded-md border border-[var(--border)] bg-[var(--surface)]" />
                    <button type="button" disabled={!frameReady || !preview?.pageIndices?.length} onClick={useCurrentPage}
                      className="toolbar-btn shrink-0 h-8 px-2 whitespace-nowrap disabled:opacity-50">{t("현재 페이지", "Current page")}</button>
                  </div>
                  <p id="print-range-hint" role={rangeError ? 'alert' : undefined} className="text-[var(--text-secondary)]">
                    {rangeError || t('비워 두면 전체 페이지를 인쇄합니다.', "Leave blank to print all pages.")}
                  </p>
                </div>
              )}
              {!showOriginalOffice && <>
              <div>
                <label className="block font-semibold text-[var(--text-secondary)] mb-1.5">
                  {t("용지 크기", "Paper size")}
                </label>
                <select
                  aria-label={t("용지 크기", "Paper size")}
                  value={settings.paperSize}
                  onChange={(e) =>
                    setSettings((s) => ({
                      ...s,
                      paperSize: e.target.value as PrintSettings['paperSize'],
                    }))
                  }
                  className="w-full h-8 px-2.5 rounded-md border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)]"
                >
                  <option value="A4">A4 (210 × 297mm)</option>
                  <option value="Letter">Letter (8.5 × 11in)</option>
                  <option value="B5">B5 (176 × 250mm)</option>
                </select>
              </div>

              <div>
                <label className="block font-semibold text-[var(--text-secondary)] mb-1.5">
                  {t("용지 방향", "Orientation")}
                </label>
                <div className="grid grid-cols-2 gap-1.5">
                  {(
                    [
                      ['portrait', t('세로', "Portrait")],
                      ['landscape', t('가로', "Landscape")],
                    ] as const
                  ).map(([val, label]) => (
                    <button
                      key={val}
                      type="button"
                      onClick={() => setSettings((s) => ({ ...s, orientation: val }))}
                      className={`h-8 rounded-md border text-xs font-medium transition-colors ${
                        settings.orientation === val
                          ? 'border-[var(--accent)] bg-[var(--accent-soft)] text-[var(--accent)]'
                          : 'border-[var(--border)] hover:bg-[var(--surface-muted)]'
                      }`}
                    >
                      {label}
                    </button>
                  ))}
                </div>
              </div>

              <div>
                <label className="block font-semibold text-[var(--text-secondary)] mb-1.5">
                  {t("여백", "Margins")}
                </label>
                <select
                  aria-label={t("여백", "Margins")}
                  value={settings.marginMm}
                  onChange={(e) =>
                    setSettings((s) => ({
                      ...s,
                      marginMm: Number(e.target.value) as PrintSettings['marginMm'],
                    }))
                  }
                  className="w-full h-8 px-2.5 rounded-md border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)]"
                >
                  <option value={10}>{t("좁게 (10mm)", "Narrow (10 mm)")}</option>
                  <option value={18}>{t("보통 (18mm)", "Normal (18 mm)")}</option>
                  <option value={25}>{t("넓게 (25mm)", "Wide (25 mm)")}</option>
                </select>
              </div>

              <div>
                <div className="flex items-center justify-between mb-1.5">
                  <label className="font-semibold text-[var(--text-secondary)]">{t("배율", "Scale")}</label>
                  <span className="font-mono tabular-nums">{settings.scalePercent}%</span>
                </div>
                <input
                  type="range"
                  min={60}
                  max={130}
                  step={5}
                  value={settings.scalePercent}
                  onChange={(e) =>
                    setSettings((s) => ({ ...s, scalePercent: Number(e.target.value) }))
                  }
                  className="w-full accent-[var(--accent)]"
                />
                <div className="flex items-center gap-1 mt-1.5">
                  {[75, 90, 100, 115].map((pct) => (
                    <button
                      key={pct}
                      type="button"
                      onClick={() => setSettings((s) => ({ ...s, scalePercent: pct }))}
                      className={`flex-1 py-1 rounded border text-[11px] font-mono ${
                        settings.scalePercent === pct
                          ? 'border-[var(--accent)] bg-[var(--accent-soft)] text-[var(--accent)]'
                          : 'border-[var(--border)] hover:bg-[var(--surface-muted)]'
                      }`}
                    >
                      {pct}%
                    </button>
                  ))}
                </div>
              </div>

              <div className="space-y-2 pt-1 border-t border-[var(--border)]">
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={settings.showHeaderFooter}
                    onChange={(e) =>
                      setSettings((s) => ({ ...s, showHeaderFooter: e.target.checked }))
                    }
                    className="rounded accent-[var(--accent)]"
                  />
                  <span>{t("머리글 / 바닥글 표시", "Show headers and footers")}</span>
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={settings.showPageNumbers}
                    onChange={(e) =>
                      setSettings((s) => ({ ...s, showPageNumbers: e.target.checked }))
                    }
                    className="rounded accent-[var(--accent)]"
                  />
                  <span>{t("페이지 번호 표시", "Show page numbers")}</span>
                </label>
              </div>
              </>}

              {!appMode && doc.payload.kind === 'spreadsheet' && (
                <div className="space-y-2.5 pt-2 border-t border-[var(--border)]">
                  <div className="font-semibold text-[var(--text-secondary)]">{t("시트 인쇄 옵션", "Sheet options")}</div>
                  <div className="grid grid-cols-2 gap-1.5">
                    {(
                      [
                        ['active', t('현재 시트', "Current sheet")],
                        ['all', showOriginalOffice ? t('보이는 시트 전체', "Visible sheets") : t('전체 시트', "All sheets")],
                      ] as const
                    ).map(([val, label]) => (
                      <button
                        key={val}
                        type="button"
                        onClick={() => setSettings((s) => ({ ...s, spreadsheetScope: val }))}
                        className={`h-7 rounded-md border text-[11px] font-medium ${
                          settings.spreadsheetScope === val
                            ? 'border-[var(--accent)] bg-[var(--accent-soft)] text-[var(--accent)]'
                            : 'border-[var(--border)] hover:bg-[var(--surface-muted)]'
                        }`}
                      >
                        {label}
                      </button>
                    ))}
                  </div>
                  {!showOriginalOffice && (
                    <label className="flex items-center gap-2 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={settings.showGridlines}
                        onChange={(e) => setSettings((s) => ({ ...s, showGridlines: e.target.checked }))}
                        className="rounded accent-[var(--accent)]"
                      />
                      <span>{t("셀 눈금선 인쇄", "Print gridlines")}</span>
                    </label>
                  )}
                </div>
              )}

              {doc.payload.kind === 'presentation' && !showOriginalOffice && (
                <div className="space-y-2 pt-2 border-t border-[var(--border)]">
                  <div className="font-semibold text-[var(--text-secondary)]">{t("슬라이드 옵션", "Slide options")}</div>
                  <label className="flex items-center gap-2 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={settings.includeSlideNotes}
                      onChange={(e) =>
                        setSettings((s) => ({ ...s, includeSlideNotes: e.target.checked }))
                      }
                      className="rounded accent-[var(--accent)]"
                    />
                    <span>{t("발표자 노트 함께 인쇄", "Include speaker notes")}</span>
                  </label>
                </div>
              )}
            </div>

            <div className="shrink-0 space-y-2 p-3 border-t border-[var(--border)]">
              {exportMessage && <p role="status" className="text-xs text-[var(--text-secondary)]">{exportMessage}</p>}
              {!isMacApp && canSavePdf && (
                <button type="button" data-testid="print-save-pdf-btn" disabled={disabled} onClick={savePdf}
                  className="toolbar-btn w-full justify-center h-8 disabled:opacity-50">
                  {exporting ? t('PDF 준비 중…', "Preparing PDF…") : t('PDF 저장', "Save PDF")}
                </button>
              )}
              <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                className="toolbar-btn px-3.5 justify-center h-9 shrink-0 whitespace-nowrap"
              >
                {t("닫기", "Close")}
              </button>
              <button
                type="button"
                data-testid="print-confirm-btn"
                disabled={disabled || (isMacApp && !canSavePdf)}
                onClick={handlePrintNow}
                className="flex-1 inline-flex items-center justify-center gap-1.5 h-9 px-3 rounded-md text-xs font-medium bg-[var(--accent)] text-white hover:opacity-92 disabled:opacity-50 whitespace-nowrap"
              >
                <Printer className="w-3.5 h-3.5 shrink-0" />
                <span>{exporting ? t('PDF 준비 중…', "Preparing PDF…") : isMacApp ? t('PDF 저장 후 열기', "Save and open PDF") : canSavePdf ? t('인쇄', "Print") : t('인쇄 / PDF 저장', "Print / Save PDF")}</span>
              </button>
              </div>
            </div>
          </aside>
        </div>
      </div>
    </div>
  );
}
