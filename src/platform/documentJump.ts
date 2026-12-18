export type DocumentTarget = {
  page?: number; sourceId?: string; sheet?: number; cell?: string; slide?: number; query?: string;
};

export function listenJump(fn: (target: DocumentTarget) => void) {
  const receive = (event: Event) => fn((event as CustomEvent<DocumentTarget>).detail);
  window.addEventListener('opendocs:jump', receive);
  return () => window.removeEventListener('opendocs:jump', receive);
}

export function highlightTarget(el: HTMLElement) {
  el.scrollIntoView({ block: 'center', inline: 'nearest' });
  el.classList.add('review-highlight');
  window.setTimeout(() => el.classList.remove('review-highlight'), 2200);
}

export function jumpTo(target: DocumentTarget) {
  window.dispatchEvent(new CustomEvent('opendocs:jump', { detail: target }));
  if (target.page) {
    const el = document.querySelectorAll<HTMLElement>('[data-pdf-page-id]')[target.page - 1];
    if (el) highlightTarget(el);
  }
}
