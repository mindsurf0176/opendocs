import { useCallback, useEffect, useRef, useState } from 'react';
import type { OpenDocument } from '../types/document';
import { getOriginalPrintSource } from '../platform/printExport';
import {
  renderOriginalPdf, renderSource, type ApplicationOutput, type RenderSource,
} from '../platform/originalRender';

export interface OutputPin {
  id: string;
  original: Uint8Array;
  payload: OpenDocument['payload'];
  output: ApplicationOutput;
  before?: ApplicationOutput;
  visible: boolean;
  live: boolean;
}

export function sameBytes(a: Uint8Array, b: Uint8Array) {
  return a === b || (a.byteLength === b.byteLength && a.every((byte, i) => byte === b[i]));
}

// Identity is only a fast path for immutable editor state. A change of page,
// sheet or file name can also produce a new payload. Only restore a link
// after comparing the serialized file, never from a matching tab ID alone.
export function outputFor(doc: OpenDocument, pin?: OutputPin) {
  if (!pin || pin.id !== doc.id || pin.payload !== doc.payload ||
      getOriginalPrintSource(doc)?.bytes !== pin.original || !pin.output.source ||
      pin.output.source.format !== doc.format || pin.output.origin === 'reference') return;
  return pin.output;
}

export function pinFor(doc: OpenDocument, output: ApplicationOutput, previous?: OutputPin): OutputPin {
  const original = getOriginalPrintSource(doc)!.bytes;
  const before = doc.dirty && previous?.original === original ? previous.before : undefined;
  return {
    id: doc.id, original, payload: doc.payload, output,
    before: doc.dirty ? before : output.source ? output : undefined,
    visible: true,
    live: !!previous?.live && output.origin === 'direct' && previous.output.engine === output.engine,
  };
}

export function useOutputPin(doc: OpenDocument | null, docs: OpenDocument[]) {
  const [pins, setPins] = useState<OutputPin[]>([]);
  const [progress, setProgress] = useState('');
  const [failure, setFailure] = useState('');
  const [request, setRequest] = useState<{ doc: OpenDocument; pin: OutputPin }>();
  const retry = request?.doc === doc && !!doc && request.pin === pins.find(p => p.id === doc.id);
  const pending = useRef<Promise<void>>(Promise.resolve());
  const original = doc && getOriginalPrintSource(doc)?.bytes;
  const pin = doc && original ? pins.find(p => p.id === doc.id && p.original === original) : undefined;
  const current = doc && outputFor(doc, pin);
  const stale = !!pin && pin.payload !== doc?.payload;
  const replace = useCallback((previous: OutputPin, next?: OutputPin) => {
    setPins(all => all.flatMap(p => p !== previous ? [p] : next ? [next] : []));
  }, []);
  const attach = useCallback((output: ApplicationOutput, target = doc) => {
    if (!target) return;
    const bytes = getOriginalPrintSource(target)?.bytes;
    if (!bytes) return;
    // Only transfer a verified pin to a new tab with exactly the checked bytes.
    if (target !== doc && (target.dirty || output.origin === 'reference' || !output.source ||
        output.source.format !== target.format || !sameBytes(bytes, output.source.bytes))) return;
    const next = pinFor(target, output, target === doc ? pin : undefined);
    setPins(all => [...all.filter(p => p.id !== target.id), next]);
  }, [doc, pin]);

  // Release closed/replaced files. After Save, rebind only if the new
  // baseline really is the exact input of the pinned PDF.
  useEffect(() => {
    setPins(all => {
      let changed = false;
      const next = all.flatMap(p => {
        const file = docs.find(d => d.id === p.id);
        const bytes = file && getOriginalPrintSource(file)?.bytes;
        if (bytes === p.original) return [p];
        changed = true;
        if (!file || file.dirty || !bytes || p.output.source?.format !== file.format ||
            !sameBytes(bytes, p.output.source.bytes)) return [];
        return [{ ...pinFor(file, p.output), live: p.live, visible: p.visible }];
      });
      return changed ? next : all;
    });
  }, [docs]);

  useEffect(() => {
    setProgress('');
    setFailure('');
    if (request && !retry) setRequest(undefined);
    if (!doc || !pin || !stale || pin.output.origin === 'reference' || !pin.output.source) return;
    const controller = new AbortController();
    const { signal } = controller;
    const previous = pin.output.source;
    const refresh = async () => {
      try {
        signal.throwIfAborted();
        setProgress('편집본 확인 중…');
        const source: RenderSource = await renderSource(doc);
        signal.throwIfAborted();
        if (source.format === previous.format && sameBytes(source.bytes, previous.bytes)) {
          replace(pin, { ...pin, payload: doc.payload });
        } else if (pin.output.origin === 'direct' && (pin.live || retry)) {
          setProgress('편집본 출력 중…');
          const output = await renderOriginalPdf(source, signal, pin.output.engine);
          signal.throwIfAborted();
          replace(pin, { ...pin, output, payload: doc.payload });
        }
      } catch (err) {
        if (!signal.aborted) setFailure(err instanceof Error ? err.message : String(err));
      } finally {
        if (!signal.aborted) { setProgress(''); }
      }
    };
    const timer = window.setTimeout(() => {
      // The native office app processes a single job at a time. Let a slow
      // request finish, but never display its output after a newer edit.
      pending.current = pending.current.then(refresh, refresh);
    }, retry ? 0 : 850);
    return () => { controller.abort(); clearTimeout(timer); };
  }, [doc, pin, stale, retry, request, replace]);

  return { pin, current: current ?? undefined, stale, attach, progress, failure,
    refresh: () => { if (doc && pin) setRequest({ doc, pin }); },
    close: () => { if (pin) replace(pin); },
    toggle: () => { if (pin) replace(pin, { ...pin, visible: !pin.visible }); },
    toggleLive: () => { if (pin) replace(pin, { ...pin, live: !pin.live }); },
  };
}
