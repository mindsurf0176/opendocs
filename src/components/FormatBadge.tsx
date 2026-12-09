import type { DocumentFormat } from '../types/document';
import { getFormatMeta } from '../formats/registry';

interface FormatBadgeProps {
  format: DocumentFormat;
  compact?: boolean;
}

export function FormatBadge({ format, compact = false }: FormatBadgeProps) {
  const meta = getFormatMeta(format);
  return (
    <span
      className={`inline-flex items-center justify-center font-mono font-semibold uppercase tracking-wide rounded border shrink-0 ${
        compact ? 'text-[10px] px-1.5 py-0.5' : 'text-[11px] px-2 py-0.5'
      }`}
      style={{
        color: meta.accentHex,
        borderColor: `${meta.accentHex}33`,
        backgroundColor: `${meta.accentHex}12`,
      }}
    >
      {meta.shortLabel}
    </span>
  );
}
