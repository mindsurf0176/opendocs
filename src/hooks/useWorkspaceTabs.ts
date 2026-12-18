import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import type { OpenDocument } from '../types/document';

const KEY = 'opendocs.tabs.v1';
type Position = {
  top?: number; left?: number; page?: number; offset?: number;
  cursor?: number; rich?: number; row?: number; col?: number; sheet?: number; slide?: number;
};
type Session = { ids: string[]; active?: string; positions: Record<string, Position> };

function readTabs(): Session {
  try {
    const saved = JSON.parse(localStorage.getItem(KEY) ?? 'null');
    if (Array.isArray(saved?.ids) && saved.ids.every((id: unknown) => typeof id === 'string' && /^doc-[\w-]+$/.test(id))) {
      const ids = [...new Set<string>(saved.ids)];
      const positions = Object.fromEntries(ids.map(id => [id, Object.fromEntries(
        Object.entries(saved.positions?.[id] ?? {}).filter(([, n]) => Number.isSafeInteger(n) && Number(n) >= 0),
      )]));
      return { ids, active: ids.includes(saved.active) ? saved.active : ids.at(-1), positions };
    }
  } catch { /* Storage may be unavailable in a private session. */ }
  return { ids: [], positions: {} };
}

export function applyPosition(doc: OpenDocument, position?: Position) {
  if (!position) return;
  const p = doc.payload;
  if (p.kind === 'spreadsheet' && position.sheet !== undefined && p.data.sheets[position.sheet]) {
    p.data.activeSheetIndex = position.sheet;
  }
  if (p.kind === 'presentation' && position.slide !== undefined && p.data.slides[position.slide]) {
    p.data.activeSlideIndex = position.slide;
  }
}

const query = (selector: string) => document.querySelector<HTMLElement>(selector);
const pages = () => Array.from(document.querySelectorAll<HTMLElement>('[data-pdf-page-id],[data-testid="hangul-layout-page"]'));
const pageLabel = () => query('[data-testid="docx-layout-view"] [role="group"] [aria-live]');
const scroller = () => query('[data-layout-scroller],.cm-scroller') ??
  query('td[data-row],[data-pdf-page-id],.ProseMirror')?.closest<HTMLElement>('.overflow-auto');

function cellPosition() {
  const cell = query('td[data-row].ring-2');
  if (cell) return { row: Number(cell.dataset.row), col: Number(cell.dataset.col) };
  const address = query('[data-testid="xlsx-layout-view"] span[aria-live]')?.textContent?.match(/^([A-Z]{1,3})(\d+)$/);
  if (!address) return;
  let col = 0;
  for (const letter of address[1]) col = col * 26 + letter.charCodeAt(0) - 64;
  return { row: Number(address[2]) - 1, col: col - 1 };
}

// Wait for lazy editors and virtualized rows. User input always takes precedence.
function track(position: Position, save: () => void, text: boolean, id: string) {
  let cancelled = false;
  let restoring = Object.keys(position).some(k => !['sheet', 'slide'].includes(k));
  let timer: number | undefined;
  let writeTimer: number | undefined;
  let richRestored = false;
  const rememberCaret = (event: Event) => {
    const detail = (event as CustomEvent<{ id: string; pos: number }>).detail;
    if (!cancelled && !restoring && detail?.id === id && Number.isSafeInteger(detail.pos)) {
      position.rich = detail.pos;
      window.clearTimeout(writeTimer);
      writeTimer = window.setTimeout(save, 120);
    }
  };
  let view: typeof import('@codemirror/view').EditorView | undefined;
  const cm = () => {
    const el = query('.cm-content');
    return el && view?.findFromDOM(el);
  };
  const capture = () => {
    if (cancelled || restoring) return;
    const el = scroller();
    if (el) {
      position.top = Math.round(el.scrollTop);
      position.left = Math.round(el.scrollLeft);
      const top = el.getBoundingClientRect().top;
      const list = pages();
      const page = list.findIndex(node => node.getBoundingClientRect().bottom > top);
      if (page >= 0) {
        position.page = page;
        position.offset = Math.max(0, Math.round(top - list[page].getBoundingClientRect().top));
      }
    }
    const label = pageLabel()?.textContent;
    if (label && parseInt(label)) position.page = parseInt(label) - 1;
    Object.assign(position, cellPosition());
    const editor = cm();
    if (editor) position.cursor = editor.state.selection.main.head;
    window.clearTimeout(writeTimer);
    writeTimer = window.setTimeout(save, 120);
  };
  const start = Date.now();
  const restore = () => {
    if (cancelled || !restoring) return;
    if (Date.now() - start > 8000) { restoring = false; return; }
    timer = window.setTimeout(restore, 80);
    const label = pageLabel();
    if (position.page !== undefined && label) {
      const [n, count] = (label.textContent ?? '').split('/').map(Number);
      if (!count) return;
      const target = Math.min(position.page + 1, count);
      if (target !== n) {
        window.dispatchEvent(new CustomEvent('opendocs:office-goto-page', { detail: { page: target - 1 } }));
        const button = target > n ? label.nextElementSibling : label.previousElementSibling;
        if (button instanceof HTMLButtonElement) button.click();
        return;
      }
    }
    const editor = cm();
    if (position.cursor !== undefined) {
      if (!editor) return;
      editor.dispatch({ selection: { anchor: Math.min(editor.state.doc.length, position.cursor) } });
    }
    if (position.rich !== undefined && !richRestored) {
      const event = new CustomEvent('opendocs:resume-caret', { cancelable: true, detail: { id, pos: position.rich } });
      richRestored = !window.dispatchEvent(event);
      if (!richRestored) return;
    }
    const el = scroller();
    if (el) {
      if (position.page !== undefined && !label && !pages().length && !editor) return;
      let top = position.top ?? 0;
      const page = position.page !== undefined && !label ? pages()[position.page] : undefined;
      if (page) top = Math.max(0, el.scrollTop + page.getBoundingClientRect().top -
        el.getBoundingClientRect().top + (position.offset ?? 0));
      el.scrollTop = top;
      el.scrollLeft = position.left ?? 0;
      if (top > el.scrollTop + 2 && el.scrollHeight <= el.clientHeight) return;
    }
    if (position.row !== undefined && position.col !== undefined) {
      const { row, col } = position;
      const region = query('[data-testid="xlsx-layout-view"] [role="region"]');
      if (region) {
        if (region.getAttribute('aria-busy') === 'true') return;
        region.dispatchEvent(new CustomEvent('opendocs:restore-cell', { detail: { row, col } }));
        const selected = cellPosition();
        if (selected?.row !== row || selected.col !== col) return;
      } else {
        const cell = query('td[data-row="' + row + '"][data-col="' + col + '"]');
        if (!cell) return;
        cell.click();
      }
    } else if (!el) return;
    restoring = false;
    window.clearTimeout(timer);
  };
  const interact = (event: Event) => {
    if (event.isTrusted) restoring = false;
  };
  const finish = () => { capture(); save(); };
  const events = ['scroll', 'selectionchange', 'keyup', 'pointerup', 'input', 'click'];
  const onChange = () => queueMicrotask(capture);
  for (const name of events) document.addEventListener(name, onChange, true);
  for (const name of ['keydown', 'pointerdown', 'wheel', 'touchstart']) document.addEventListener(name, interact, true);
  window.addEventListener('pagehide', finish);
  window.addEventListener('opendocs:rich-caret', rememberCaret);
  if (text) {
    void import('@codemirror/view').then(m => { view = m.EditorView; }).catch(() => {});
  }
  restore();
  return () => {
    cancelled = true;
    for (const name of events) document.removeEventListener(name, onChange, true);
    for (const name of ['keydown', 'pointerdown', 'wheel', 'touchstart']) document.removeEventListener(name, interact, true);
    window.removeEventListener('pagehide', finish);
    window.removeEventListener('opendocs:rich-caret', rememberCaret);
    window.clearTimeout(timer);
    window.clearTimeout(writeTimer);
    save();
  };
}

export function useWorkspaceTabs(docs: OpenDocument[], activeId: string | null, enabled: boolean) {
  const [previous, setPrevious] = useState(readTabs);
  const session = useRef<Session>({ ...previous, positions: { ...previous.positions } });
  const started = useRef(false);
  const active = docs.find(doc => doc.id === activeId);
  const kind = active?.payload.kind;
  const save = useCallback(() => {
    try {
      if (!enabled || !session.current.ids.length) localStorage.removeItem(KEY);
      else localStorage.setItem(KEY, JSON.stringify(session.current));
    } catch { /* Never block document checkpoints on session settings. */ }
  }, [enabled]);
  const forget = useCallback((id: string) => {
    const state = session.current;
    state.ids = state.ids.filter(i => i !== id);
    delete state.positions[id];
    if (state.active === id) state.active = state.ids.at(-1);
    setPrevious(old => ({ ...old, ids: old.ids.filter(i => i !== id) }));
    save();
  }, [save]);
  const ids = JSON.stringify(docs.map(d => d.id));
  const sheet = active?.payload.kind === 'spreadsheet' ? active.payload.data.activeSheetIndex : undefined;
  const slide = active?.payload.kind === 'presentation' ? active.payload.data.activeSlideIndex : undefined;
  useLayoutEffect(() => {
    if (!enabled) {
      session.current = { ids: [], positions: {} };
      setPrevious(session.current);
      save();
      return;
    }
    const current: string[] = JSON.parse(ids);
    if (!current.length && !started.current) return;
    if (!started.current) setPrevious({ ids: [], positions: {} });
    started.current = true;
    const old = session.current;
    session.current = {
      ids: current, active: activeId ?? (old.active && current.includes(old.active) ? old.active : current.at(-1)),
      positions: Object.fromEntries(current.map(id => [id, old.positions[id] ?? {}])),
    };
    const pos = activeId && session.current.positions[activeId];
    if (pos) {
      if (pos.sheet !== sheet) { delete pos.row; delete pos.col; }
      pos.sheet = sheet;
      pos.slide = slide;
    }
    save();
  }, [ids, activeId, enabled, sheet, slide, save]);
  useEffect(() => {
    if (!activeId || !enabled) return;
    const pos = session.current.positions[activeId];
    if (!pos) return;
    return track(pos, save, kind === 'text', activeId);
  }, [activeId, enabled, kind, save]);
  return { previous, forget, prepare: (doc: OpenDocument) => applyPosition(doc, session.current.positions[doc.id]) };
}
