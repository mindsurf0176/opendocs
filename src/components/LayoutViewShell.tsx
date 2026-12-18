import { t } from '../i18n';
import { usePageVisibility } from '../hooks/usePageVisibility';
import { useEffect, useState, type RefObject, type HTMLAttributes, type ReactNode } from 'react';
import { Loader2 } from 'lucide-react';

interface LayoutViewBannerProps {
  dirty: boolean;
  right?: ReactNode;
}

export function LayoutViewBanner({ dirty, right }: LayoutViewBannerProps) {
  return (
    <div className="shrink-0 flex flex-wrap items-center justify-between gap-x-3 gap-y-1 border-b border-[var(--border)] px-3 py-1.5 bg-[var(--surface)]">
      <span className="text-xs text-[var(--text-secondary)]">
        {dirty ? t('마지막 저장본 · 저장하지 않은 편집은 표시되지 않습니다.', "Last saved version · Unsaved edits are not shown.") : t('읽기 전용', "Read only")}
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
  message = t('원본 양식을 표시할 수 없습니다.', "Could not display the original layout."),
  buttonLabel = t('편집으로 돌아가기', "Back to editing"),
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

export function LayoutViewLoading({ label = t('원본 양식 불러오는 중…', "Loading original layout…") }: { label?: string }) {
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

/** Release idle renderers in the background, without unmounting a live IME. */
export function useRendererActive(scroller: RefObject<HTMLElement | null>) {
  const [active, setActive] = useState(true);
  useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const update = () => {
      clearTimeout(timer);
      if (!document.hidden) setActive(true);
      else timer = setTimeout(() => {
        if (document.hidden && !scroller.current?.contains(document.activeElement)) setActive(false);
      }, 30_000);
    };
    update();
    document.addEventListener('visibilitychange', update);
    document.addEventListener('focusout', update);
    return () => {
      clearTimeout(timer);
      document.removeEventListener('visibilitychange', update);
      document.removeEventListener('focusout', update);
    };
  }, [scroller]);
  return active;
}

export function LayoutPageNumber({ index, count, onJump, children, slide = false }: {
  index: number; count: number; onJump: (index: number) => void; children: ReactNode; slide?: boolean;
}) {
  const [editing, setEditing] = useState(false);
  if (count < 2) return <>{children}</>;
  const label = slide ? t('슬라이드 번호로 이동', 'Go to slide number') : t('쪽 번호로 이동', 'Go to page number');
  if (!editing) return <button type="button" aria-label={label} title={label} className="toolbar-btn tabular-nums"
    onClick={() => setEditing(true)}>{children}</button>;
  return <form className="flex items-center gap-1" onSubmit={event => {
    event.preventDefault();
    const value = Number(new FormData(event.currentTarget).get('page'));
    if (!Number.isInteger(value) || value < 1 || value > count) return;
    setEditing(false);
    onJump(value - 1);
  }} onBlur={event => {
    if (!event.currentTarget.contains(event.relatedTarget)) setEditing(false);
  }} onKeyDown={event => {
    if (event.key === 'Escape') { event.stopPropagation(); setEditing(false); }
  }}>
    <input autoFocus required name="page" aria-label={label} type="text" inputMode="numeric" pattern="[0-9]+"
      enterKeyHint="go" defaultValue={index + 1} onFocus={event => event.currentTarget.select()}
      onInput={event => {
        const value = Number(event.currentTarget.value);
        event.currentTarget.setCustomValidity(Number.isInteger(value) && value >= 1 && value <= count ? '' : '1 – ' + count);
      }} className="w-14 h-8 text-center bg-transparent rounded border" />
    <button type="submit" className="toolbar-btn" onMouseDown={event => event.preventDefault()}>{t('이동', 'Go')}</button>
  </form>;
}
