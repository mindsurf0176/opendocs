import { useState } from 'react';
import { ShieldAlert, ScanSearch, Trash2, CheckCircle2, Download, X } from 'lucide-react';
import { t } from '../../i18n';
import { piiCategoryLabel, type PiiCategory, type RedactionBox } from '../../formats/pdfPii';
import type { RedactionResult } from '../../formats/pdfRedaction';

interface PdfRedactionPanelProps {
  boxes: RedactionBox[];
  busy: boolean;
  locked: boolean;
  lastResult: RedactionResult | null;
  onScan: (categories: PiiCategory[], customTerms: string[]) => void;
  onToggleDrawMode: () => void;
  drawMode: boolean;
  onJumpToBox: (box: RedactionBox) => void;
  onRemoveBox: (id: string) => void;
  onClearBoxes: () => void;
  onApplyToDocument: () => void;
  onSaveRedactedCopy: () => void;
  onClose: () => void;
}

const CATEGORIES: PiiCategory[] = ['rrn', 'phone', 'email', 'card', 'bizno', 'account'];

export function PdfRedactionPanel({
  boxes,
  busy,
  locked,
  lastResult,
  onScan,
  onToggleDrawMode,
  drawMode,
  onJumpToBox,
  onRemoveBox,
  onClearBoxes,
  onApplyToDocument,
  onSaveRedactedCopy,
  onClose,
}: PdfRedactionPanelProps) {
  const [selected, setSelected] = useState<Set<PiiCategory>>(() => new Set(['rrn', 'phone', 'email', 'card', 'bizno']));
  const [customInput, setCustomInput] = useState('');

  const toggleCategory = (cat: PiiCategory) => {
    setSelected((prev) => {
      const next = new Set(prev);
      if (next.has(cat)) next.delete(cat);
      else next.add(cat);
      return next;
    });
  };

  const runScan = () => {
    const terms = customInput.split(',').map(s => s.trim()).filter(Boolean);
    onScan([...selected], terms);
  };

  return (
    <section
      aria-label={t('개인정보 영구 가리기', 'Permanent PII Redaction')}
      data-testid="pdf-redaction-panel"
      className="border-b border-[var(--border)] bg-[var(--surface)] px-3 py-2.5 text-xs space-y-2 shrink-0"
    >
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-1.5">
          <ShieldAlert className="w-4 h-4 text-rose-600 shrink-0" />
          <strong className="text-[var(--text-primary)]">{t('개인정보 영구 가리기 (실제 데이터 삭제)', 'Permanent PII Redaction')}</strong>
          <span className="text-[var(--text-secondary)]">
            {t('가린 영역의 글자·이미지·메타데이터까지 영구 제거하고 재열기로 검증합니다.', 'Permanently removes underlying text, pixels, and metadata, then verifies the output.')}
          </span>
        </div>
        <button type="button" onClick={onClose} className="toolbar-icon-btn" aria-label={t('닫기', 'Close')}>
          <X className="w-4 h-4" />
        </button>
      </div>

      <div className="flex flex-wrap items-center gap-2">
        {CATEGORIES.map((cat) => (
          <label key={cat} className="inline-flex items-center gap-1 cursor-pointer px-2 py-1 rounded border border-[var(--border)] bg-[var(--surface-muted)]">
            <input type="checkbox" checked={selected.has(cat)} onChange={() => toggleCategory(cat)} />
            <span>{piiCategoryLabel(cat)}</span>
          </label>
        ))}
        <input
          type="text"
          value={customInput}
          onChange={(e) => setCustomInput(e.target.value)}
          placeholder={t('추가 검색어 (쉼표 구분)', 'Custom terms (comma-separated)')}
          aria-label={t('추가 가리기 검색어', 'Custom redaction terms')}
          className="h-8 px-2 rounded border border-[var(--border)] bg-[var(--surface-muted)] min-w-[170px]"
        />
        <button
          type="button"
          disabled={busy}
          data-testid="pdf-redact-scan"
          onClick={runScan}
          className="toolbar-btn gap-1 bg-[var(--accent)] text-white hover:opacity-90 border-transparent"
        >
          <ScanSearch className="w-3.5 h-3.5" />
          <span>{busy ? t('검사 중…', 'Scanning…') : t('개인정보 찾기', 'Find PII')}</span>
        </button>
        <button
          type="button"
          disabled={busy}
          data-testid="pdf-redact-draw"
          aria-pressed={drawMode}
          onClick={onToggleDrawMode}
          className={`toolbar-btn ${drawMode ? 'active' : ''}`}
        >
          {drawMode ? t('영역 지정 중 (드래그)', 'Drawing redaction box…') : t('직접 영역 지정', 'Draw area')}
        </button>
      </div>

      {boxes.length > 0 && (
        <div className="space-y-1.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <span className="font-medium" data-testid="pdf-redact-count">
              {t(`가리기 후보 ${boxes.length}건`, `${boxes.length} redaction target(s)`)}
            </span>
            <div className="flex flex-wrap items-center gap-1.5">
              <button type="button" disabled={busy} onClick={onClearBoxes} className="toolbar-btn">
                {t('목록 비우기', 'Clear list')}
              </button>
              {!locked && (
                <button
                  type="button"
                  disabled={busy}
                  data-testid="pdf-redact-apply"
                  onClick={onApplyToDocument}
                  className="toolbar-btn bg-rose-700 text-white border-transparent hover:bg-rose-800"
                >
                  {t('영구 삭제 적용', 'Apply permanently')}
                </button>
              )}
              <button
                type="button"
                disabled={busy}
                data-testid="pdf-redact-save-copy"
                onClick={onSaveRedactedCopy}
                className="toolbar-btn gap-1 bg-[var(--accent)] text-white border-transparent"
              >
                <Download className="w-3.5 h-3.5" />
                <span>{t('가린 사본 저장', 'Save redacted copy')}</span>
              </button>
            </div>
          </div>
          <ul className="max-h-28 overflow-y-auto divide-y divide-[var(--border)] rounded border border-[var(--border)] bg-[var(--surface-muted)]/40">
            {boxes.map((box) => (
              <li key={box.id} className="flex items-center justify-between gap-2 px-2 py-1">
                <button type="button" onClick={() => onJumpToBox(box)} className="text-left flex-1 min-w-0 truncate hover:underline">
                  <strong>{t(`${box.pageIndex + 1}쪽`, `Page ${box.pageIndex + 1}`)}</strong>
                  {' · '}
                  <span>{box.category ? piiCategoryLabel(box.category) : t('직접 지정', 'Manual box')}</span>
                  {box.matchedText ? ` · ${box.matchedText}` : ''}
                </button>
                <button
                  type="button"
                  onClick={() => onRemoveBox(box.id)}
                  className="p-1 text-rose-600 hover:bg-rose-100 rounded"
                  aria-label={t('가리기 후보 제외', 'Remove redaction target')}
                >
                  <Trash2 className="w-3 h-3" />
                </button>
              </li>
            ))}
          </ul>
        </div>
      )}

      {lastResult && (
        <div
          role="status"
          data-testid="pdf-redact-result"
          className={`flex items-center gap-1.5 px-2.5 py-1.5 rounded border ${
            lastResult.verified
              ? 'border-emerald-300 bg-emerald-50 text-emerald-900 dark:border-emerald-800 dark:bg-emerald-950/40 dark:text-emerald-200'
              : 'border-rose-300 bg-rose-50 text-rose-900 dark:border-rose-800 dark:bg-rose-950/40 dark:text-rose-200'
          }`}
        >
          <CheckCircle2 className="w-4 h-4 shrink-0" />
          <span>
            {lastResult.verified
              ? t(
                  `가린 쪽(${lastResult.redactedPages.join(', ')}쪽) 재열기 검증 완료 · 남은 개인정보 0건`,
                  `Verified redacted page(s) (${lastResult.redactedPages.join(', ')}) · 0 remaining matches`,
                )
              : t(
                  `일부 문구(${lastResult.remainingLeaks.length}건)가 아직 남아 있어 확인이 필요합니다.`,
                  `${lastResult.remainingLeaks.length} term(s) still detected after redaction.`,
                )}
          </span>
        </div>
      )}
    </section>
  );
}
