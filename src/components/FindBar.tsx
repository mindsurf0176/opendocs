import { t } from '../i18n';
import { useEffect, useRef, useState } from 'react';
import { ChevronDown, ChevronUp, Replace, Search, X } from 'lucide-react';

interface FindBarProps {
  open: boolean;
  onClose: () => void;
  query: string;
  onQueryChange: (q: string) => void;
  matchCount: number;
  activeMatchIndex: number;
  onPrev: () => void;
  onNext: () => void;
  supportsReplace?: boolean;
  onReplace?: (replacement: string) => void;
  onReplaceAll?: (replacement: string) => void;
}

export function FindBar({
  open,
  onClose,
  query,
  onQueryChange,
  matchCount,
  activeMatchIndex,
  onPrev,
  onNext,
  supportsReplace = false,
  onReplace,
  onReplaceAll,
}: FindBarProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [showReplace, setShowReplace] = useState(false);
  const [replacement, setReplacement] = useState('');

  useEffect(() => {
    if (open) {
      setTimeout(() => {
        inputRef.current?.focus();
        inputRef.current?.select();
      }, 20);
    }
  }, [open]);

  if (!open) return null;

  return (
    <div
      role="dialog"
      aria-label={t('문서 내 찾기', 'Find in document')}
      className="fixed top-14 right-4 z-40 w-[min(360px,calc(100vw-2rem))] rounded-lg border border-[var(--border)] bg-[var(--surface)] shadow-lg p-2.5 space-y-2"
    >
      <div className="flex items-center gap-1.5">
        <Search className="w-3.5 h-3.5 text-[var(--text-secondary)] shrink-0" />
        <input
          ref={inputRef}
          type="text"
          value={query}
          onChange={(e) => onQueryChange(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              if (e.shiftKey) onPrev();
              else onNext();
            } else if (e.key === 'Escape') {
              e.preventDefault();
              onClose();
            }
          }}
          placeholder={t('문서 내 검색…', 'Find in document…')}
          className="flex-1 min-w-0 h-7 px-2 text-xs rounded border border-[var(--border)] bg-[var(--surface-muted)] text-[var(--text-primary)] outline-none focus:border-[var(--accent)]"
        />
        {query && (
          <span className="text-[11px] font-mono text-[var(--text-secondary)] tabular-nums shrink-0 min-w-[36px] text-right">
            {matchCount > 0 ? `${activeMatchIndex + 1}/${matchCount}` : '0/0'}
          </span>
        )}
        <button
          type="button"
          onClick={onPrev}
          disabled={matchCount === 0}
          className="toolbar-icon-btn disabled:opacity-35"
          title={t('이전 결과 (Shift+Enter)', 'Previous match (Shift+Enter)')}
          aria-label={t('이전 결과', 'Previous match')}
        >
          <ChevronUp className="w-3.5 h-3.5" />
        </button>
        <button
          type="button"
          onClick={onNext}
          disabled={matchCount === 0}
          className="toolbar-icon-btn disabled:opacity-35"
          title={t('다음 결과 (Enter)', 'Next match (Enter)')}
          aria-label={t('다음 결과', 'Next match')}
        >
          <ChevronDown className="w-3.5 h-3.5" />
        </button>
        {supportsReplace && (
          <button
            type="button"
            onClick={() => setShowReplace((v) => !v)}
            className={`toolbar-icon-btn ${showReplace ? 'active' : ''}`}
            title={t('바꾸기 열기', 'Show replace')}
            aria-label={t('바꾸기', 'Replace')}
          >
            <Replace className="w-3.5 h-3.5" />
          </button>
        )}
        <button
          type="button"
          onClick={onClose}
          className="toolbar-icon-btn"
          title={t('닫기 (Esc)', 'Close (Esc)')}
          aria-label={t('검색 닫기', 'Close search')}
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      {supportsReplace && showReplace && (
        <div className="flex items-center gap-1.5 pl-5">
          <input
            type="text"
            value={replacement}
            onChange={(e) => setReplacement(e.target.value)}
            placeholder={t('바꿀 내용…', 'Replace with…')}
            className="flex-1 min-w-0 h-7 px-2 text-xs rounded border border-[var(--border)] bg-[var(--surface-muted)] text-[var(--text-primary)] outline-none focus:border-[var(--accent)]"
          />
          {onReplace && (
            <button
              type="button"
              disabled={!query || matchCount === 0}
              onClick={() => onReplace(replacement)}
              className="toolbar-btn text-[11px] disabled:opacity-40"
            >
              {t('바꾸기', 'Replace')}
            </button>
          )}
          {onReplaceAll && (
            <button
              type="button"
              disabled={!query || matchCount === 0}
              onClick={() => onReplaceAll(replacement)}
              className="toolbar-btn text-[11px] disabled:opacity-40"
            >
              {t('모두', 'All')}
            </button>
          )}
        </div>
      )}
    </div>
  );
}
