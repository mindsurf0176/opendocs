import { usePageVisibility } from '../hooks/usePageVisibility';
import type { HTMLAttributes, ReactNode } from 'react';
import { Loader2 } from 'lucide-react';

interface LayoutViewBannerProps {
  dirty: boolean;
  right?: ReactNode;
}

export function LayoutViewBanner({ dirty, right }: LayoutViewBannerProps) {
  return (
    <div className="shrink-0 flex flex-wrap items-center justify-between gap-x-3 gap-y-1 border-b border-[var(--border)] px-3 py-1.5 bg-[var(--surface)]">
      <span className="text-xs text-[var(--text-secondary)]">
        {dirty ? '마지막 저장본 · 저장하지 않은 편집은 표시되지 않습니다.' : '읽기 전용'}
      </span>
      {right}
    </div>
  );
}

interface LayoutViewFallbackProps {
  onSwitchToEdit: () => void;
  message?: string;
  buttonLabel?: string;
}

export function LayoutViewError({
  onSwitchToEdit,
  message = '원본 양식을 표시할 수 없습니다.',
  buttonLabel = '편집으로 돌아가기',
}: LayoutViewFallbackProps) {
  return (
    <div className="flex flex-col items-center justify-center gap-2 px-3 py-4 text-center text-xs text-[var(--text-secondary)]" role="status">
      <span>{message}</span>
      <button type="button" className="toolbar-btn" onClick={onSwitchToEdit}>
        {buttonLabel}
      </button>
    </div>
  );
}

export function LayoutViewLoading({ label = '원본 양식 불러오는 중…' }: { label?: string }) {
  return (
    <div className="flex items-center justify-center gap-2 py-4 text-xs text-[var(--text-secondary)]" role="status">
      <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" /> {label}
    </div>
  );
}

/** The outer box is always addressable for page navigation and application search scrolling. */
export function DeferredLayoutPage({ children, pageRef, ...props }: Omit<HTMLAttributes<HTMLDivElement>, 'children'> & {
  children: () => ReactNode;
  pageRef?: (element: HTMLDivElement | null) => void;
}) {
  const { ref, visible } = usePageVisibility<HTMLDivElement>();
  return <div {...props} ref={(element) => { ref.current = element; pageRef?.(element); }}
    data-page-mounted={visible ? 'true' : 'false'}>
    {visible ? children() : null}
  </div>;
}
