import { useEffect, useRef, useState } from 'react';
import { Printer, X, Loader2 } from 'lucide-react';
import type { OpenDocument } from '../types/document';
import {
  buildPrintableHtmlAsync,
  getDefaultPrintSettings,
  printHtmlViaIframe,
  type PrintSettings,
} from '../platform/printExport';

interface PrintModalProps {
  open: boolean;
  doc: OpenDocument;
  onClose: () => void;
}

export function PrintModal({ open, doc, onClose }: PrintModalProps) {
  const [settings, setSettings] = useState<PrintSettings>(() => getDefaultPrintSettings(doc));
  const [previewHtml, setPreviewHtml] = useState<string>('');
  const [loading, setLoading] = useState(false);
  const previewIframeRef = useRef<HTMLIFrameElement>(null);

  useEffect(() => {
    setSettings(getDefaultPrintSettings(doc));
  }, [doc.id]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  useEffect(() => {
    if (!open) return;
    let cancelled = false;
    setLoading(true);
    void buildPrintableHtmlAsync(doc, settings)
      .then((html) => {
        if (!cancelled) setPreviewHtml(html);
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [open, doc, settings]);

  if (!open) return null;

  const handlePrintNow = () => {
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
      aria-label="인쇄 미리보기 및 설정"
      data-testid="print-modal"
      className="fixed inset-0 z-50 bg-black/45 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-6"
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-5xl h-[86vh] rounded-xl border border-[var(--border)] bg-[var(--surface)] shadow-2xl flex flex-col overflow-hidden"
      >
        <div className="h-12 px-4 border-b border-[var(--border)] flex items-center justify-between shrink-0">
          <div className="flex items-center gap-2">
            <Printer className="w-4 h-4 text-[var(--accent)]" />
            <h2 className="text-sm font-semibold">인쇄 미리보기 및 설정</h2>
            <span className="text-xs text-[var(--text-secondary)] truncate max-w-[260px]">
              · {doc.name}
            </span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="toolbar-icon-btn"
            aria-label="인쇄 창 닫기"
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
                <span>인쇄 미리보기 준비 중…</span>
              </div>
            )}
            <div className="w-full max-w-[780px] h-full min-h-[420px] rounded-md border border-[var(--border)] bg-white shadow-md overflow-hidden">
              <iframe
                ref={previewIframeRef}
                title="인쇄 미리보기"
                srcDoc={previewHtml}
                className="w-full h-full border-0 bg-white"
              />
            </div>
          </div>

          {/* Settings Panel */}
          <aside className="w-full md:w-[272px] border-t md:border-t-0 md:border-l border-[var(--border)] bg-[var(--surface)] p-4 flex flex-col justify-between gap-4 overflow-y-auto shrink-0">
            <div className="space-y-4 text-xs">
              <div>
                <label className="block font-semibold text-[var(--text-secondary)] mb-1.5">
                  용지 크기
                </label>
                <select
                  aria-label="용지 크기"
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
                  용지 방향
                </label>
                <div className="grid grid-cols-2 gap-1.5">
                  {(
                    [
                      ['portrait', '세로'],
                      ['landscape', '가로'],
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
                  여백
                </label>
                <select
                  aria-label="여백"
                  value={settings.marginMm}
                  onChange={(e) =>
                    setSettings((s) => ({
                      ...s,
                      marginMm: Number(e.target.value) as PrintSettings['marginMm'],
                    }))
                  }
                  className="w-full h-8 px-2.5 rounded-md border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)]"
                >
                  <option value={10}>좁게 (10mm)</option>
                  <option value={18}>보통 (18mm)</option>
                  <option value={25}>넓게 (25mm)</option>
                </select>
              </div>

              <div>
                <div className="flex items-center justify-between mb-1.5">
                  <label className="font-semibold text-[var(--text-secondary)]">배율</label>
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
                  <span>머리글 / 바닥글 표시</span>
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
                  <span>페이지 번호 표시</span>
                </label>
              </div>

              {doc.payload.kind === 'spreadsheet' && (
                <div className="space-y-2.5 pt-2 border-t border-[var(--border)]">
                  <div className="font-semibold text-[var(--text-secondary)]">시트 인쇄 옵션</div>
                  <div className="grid grid-cols-2 gap-1.5">
                    {(
                      [
                        ['active', '현재 시트'],
                        ['all', '전체 시트'],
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
                  <label className="flex items-center gap-2 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={settings.showGridlines}
                      onChange={(e) =>
                        setSettings((s) => ({ ...s, showGridlines: e.target.checked }))
                      }
                      className="rounded accent-[var(--accent)]"
                    />
                    <span>셀 눈금선 인쇄</span>
                  </label>
                </div>
              )}

              {doc.payload.kind === 'presentation' && (
                <div className="space-y-2 pt-2 border-t border-[var(--border)]">
                  <div className="font-semibold text-[var(--text-secondary)]">슬라이드 옵션</div>
                  <label className="flex items-center gap-2 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={settings.includeSlideNotes}
                      onChange={(e) =>
                        setSettings((s) => ({ ...s, includeSlideNotes: e.target.checked }))
                      }
                      className="rounded accent-[var(--accent)]"
                    />
                    <span>발표자 노트 함께 인쇄</span>
                  </label>
                </div>
              )}
            </div>

            <div className="flex items-center gap-2 pt-3 border-t border-[var(--border)] shrink-0">
              <button
                type="button"
                onClick={onClose}
                className="toolbar-btn px-3.5 justify-center h-9 shrink-0 whitespace-nowrap"
              >
                닫기
              </button>
              <button
                type="button"
                data-testid="print-confirm-btn"
                disabled={loading}
                onClick={handlePrintNow}
                className="flex-1 inline-flex items-center justify-center gap-1.5 h-9 px-3 rounded-md text-xs font-medium bg-[var(--accent)] text-white hover:opacity-92 disabled:opacity-50 whitespace-nowrap"
              >
                <Printer className="w-3.5 h-3.5 shrink-0" />
                <span>인쇄 / PDF 저장</span>
              </button>
            </div>
          </aside>
        </div>
      </div>
    </div>
  );
}
