import { useEffect, useRef, useState } from 'react';
import { flushSync } from 'react-dom';

// One observer for the document; overflow ancestors still clip intersections.
const listeners = new Map<Element, (visible: boolean) => void>();
let observer: IntersectionObserver | undefined;
const printListeners = new Set<(printing: boolean) => void>();
let isPrinting = false;
const beforePrint = () => {
  isPrinting = true;
  flushSync(() => { for (const update of printListeners) update(true); });
};
const afterPrint = () => {
  isPrinting = false;
  for (const update of printListeners) update(false);
};
function observePage(element: Element, update: (visible: boolean) => void) {
  if (typeof IntersectionObserver === 'undefined') {
    update(true);
    return () => {};
  }
  observer ??= new IntersectionObserver((entries) => {
    for (const entry of entries) listeners.get(entry.target)?.(entry.isIntersecting);
  }, { rootMargin: '600px 0px' });
  listeners.set(element, update);
  observer.observe(element);
  return () => {
    observer?.unobserve(element);
    listeners.delete(element);
    if (!listeners.size) { observer?.disconnect(); observer = undefined; }
  };
}

/** Keep geometry and focused editors alive, release offscreen paint resources. */
export function usePageVisibility<T extends HTMLElement>() {
  const ref = useRef<T>(null);
  const [near, setNear] = useState(typeof IntersectionObserver === 'undefined');
  const [focused, setFocused] = useState(false);
  const [printing, setPrinting] = useState(isPrinting);
  useEffect(() => {
    const element = ref.current;
    if (!element) return;
    const stop = observePage(element, setNear);
    const focus = () => setFocused(true);
    const blur = () => setFocused(element.contains(document.activeElement));
    if (!printListeners.size) {
      window.addEventListener('beforeprint', beforePrint);
      window.addEventListener('afterprint', afterPrint);
    }
    printListeners.add(setPrinting);
    element.addEventListener('focusin', focus);
    element.addEventListener('focusout', blur);
    return () => {
      stop();
      element.removeEventListener('focusin', focus);
      element.removeEventListener('focusout', blur);
      printListeners.delete(setPrinting);
      if (!printListeners.size) {
        window.removeEventListener('beforeprint', beforePrint);
        window.removeEventListener('afterprint', afterPrint);
        isPrinting = false;
      }
    };
  }, []);
  return { ref, visible: near || focused || printing };
}
