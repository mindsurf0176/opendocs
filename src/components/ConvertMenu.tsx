import { t } from '../i18n';
import { useEffect, useMemo, useRef, useState } from 'react';
import { ArrowLeftRight, ChevronDown } from 'lucide-react';
import type { OpenDocument } from '../types/document';
import { getConversionTargets, type ConversionTarget } from '../formats/convert';

const descriptions: Record<ConversionTarget, string> = {
  docx: 'Word document with tables, headings and paragraphs',
  hwpx: 'KS X 6101 Hangul document',
  xlsx: 'Spreadsheet with sheets and formulas',
  csv: 'Comma-separated values',
  pptx: 'Slide presentation',
  pdf: 'Fixed layout for printing and sharing',
  markdown: 'Markdown with headings, lists and tables',
  html: 'Standalone web page',
  json: 'Structured sheet and cell data',
  text: 'Plain UTF-8 text',
};

interface ConvertMenuProps {
  doc: OpenDocument;
  disabled?: boolean;
  onSelect: (target: ConversionTarget) => void;
}

export function ConvertMenu({ doc, disabled, onSelect }: ConvertMenuProps) {
  const [open, setOpen] = useState(false);
  const containerRef = useRef<HTMLDivElement>(null);

  const targets = useMemo(() => getConversionTargets(doc), [doc]);

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (e: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpen(false);
    };
    window.addEventListener('mousedown', onPointerDown);
    window.addEventListener('keydown', onKeyDown);
    return () => {
      window.removeEventListener('mousedown', onPointerDown);
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [open]);

  if (targets.length === 0) return null;

  return (
    <div ref={containerRef} className="relative">
      <button
        type="button"
        data-testid="convert-menu-btn"
        disabled={disabled}
        onClick={() => setOpen((v) => !v)}
        aria-expanded={open}
        aria-haspopup="menu"
        className={`toolbar-btn ${open ? 'active' : ''}`}
        title={t('다른 문서 형식으로 변환', 'Convert to another format')}
      >
        <ArrowLeftRight className="w-3.5 h-3.5" />
        <span className="sm:hidden md:inline">{t('변환', 'Convert')}</span>
        <ChevronDown className="w-3 h-3 opacity-70" />
      </button>

      {open && (
        <div
          role="menu"
          data-testid="convert-menu-popover"
          aria-label={t('문서 변환 대상', 'Conversion formats')}
          className="absolute left-0 sm:left-auto sm:right-0 mt-1.5 w-64 max-w-[calc(100vw-3.5rem)] rounded-lg border border-[var(--border)] bg-[var(--surface)] shadow-xl py-1.5 z-50"
        >
          <div className="px-3 py-1 text-[11px] font-semibold uppercase tracking-wider text-[var(--text-secondary)]">
            {t('다른 형식으로 변환', 'Convert to')}
          </div>
          <div className="max-h-72 overflow-y-auto">
            {targets.map((item) => (
              <button
                key={item.target}
                type="button"
                role="menuitem"
                onClick={() => {
                  setOpen(false);
                  onSelect(item.target);
                }}
                className="w-full px-3 py-2 text-left hover:bg-[var(--surface-muted)] flex items-start gap-2.5 transition-colors"
              >
                <span className="inline-flex items-center justify-center min-w-[44px] h-5 px-1.5 rounded text-[10px] font-bold uppercase bg-[var(--accent-soft)] text-[var(--accent)] shrink-0 mt-0.5">
                  {item.extension}
                </span>
                <div className="min-w-0">
                  <div className="text-xs font-medium text-[var(--text-primary)]">{t(item.label, item.target === 'hwpx' ? 'Hangul (.hwpx)' : item.target === 'text' ? 'Text (.txt)' : item.label)}</div>
                  <div className="text-[11px] text-[var(--text-secondary)] leading-snug">
                    {t(item.description, descriptions[item.target])}
                  </div>
                </div>
              </button>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}
