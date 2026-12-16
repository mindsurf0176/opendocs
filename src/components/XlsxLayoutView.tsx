import { useDocumentFonts } from '../hooks/useDocumentFonts';
import { officeOptions } from '../platform/documentFonts';
import { useEffect, useRef, useState } from 'react';
import type { XlsxViewer } from '@silurus/ooxml/xlsx';
import { LayoutViewBanner, LayoutViewError, LayoutViewLoading } from './LayoutViewShell';

interface XlsxLayoutViewProps {
  bytes: Uint8Array;
  dirty: boolean;
  activeSheet?: string;
  onSelectSheet: (name: string) => void;
  onSwitchToEdit: () => void;
}

export function XlsxLayoutView({ bytes, dirty, activeSheet, onSelectSheet, onSwitchToEdit }: XlsxLayoutViewProps) {
  const fonts = useDocumentFonts();
  const hostRef = useRef<HTMLDivElement>(null);
  const activeSheetRef = useRef(activeSheet);
  const onSelectSheetRef = useRef(onSelectSheet);
  activeSheetRef.current = activeSheet;
  onSelectSheetRef.current = onSelectSheet;
  const [result, setResult] = useState<{ bytes: Uint8Array; failed: boolean }>();

  useEffect(() => {
    const host = hostRef.current;
    if (!host) return;
    let cancelled = false;
    let viewer: XlsxViewer | undefined;
    let initialized = false;
    // Isolate the imperative mount so delayed work from an older load cannot affect the next one.
    const mount = document.createElement('div');
    mount.className = 'w-full h-full min-w-0 min-h-0';
    host.appendChild(mount);
    const fail = () => {
      if (!cancelled) setResult({ bytes, failed: true });
    };
    void (async () => {
      try {
        const { XlsxViewer, fontResolver } = await import('@silurus/ooxml/xlsx');
        if (cancelled) return;
        viewer = new XlsxViewer(mount, {
          ...officeOptions(fontResolver),
          enableHyperlinks: false,
          hiddenSheetMode: 'skip',
          errorPlaceholder: { title: '표시할 수 없는 요소' },
          onSheetChange: (index) => {
            const name = viewer?.sheetNames[index];
            if (!cancelled && initialized && name) onSelectSheetRef.current(name);
          },
          onError: fail,
        });
        // Keep the original archive available for in-place XML saves.
        await viewer.load(Uint8Array.from(bytes).buffer);
        if (cancelled) return;
        const initial = viewer.sheetNames.indexOf(activeSheetRef.current ?? '');
        if (initial >= 0 && initial !== viewer.sheetIndex) await viewer.goToSheet(initial);
        if (cancelled) return;
        initialized = true;
        const name = viewer.sheetNames[viewer.sheetIndex];
        if (name) onSelectSheetRef.current(name);
        setResult({ bytes, failed: false });
      } catch {
        fail();
      }
    })();
    return () => {
      cancelled = true;
      viewer?.destroy();
      mount.remove();
    };
  }, [bytes, fonts]);

  const ready = result?.bytes === bytes;
  const failed = ready && result.failed;

  return (
    <div className="flex flex-1 min-w-0 min-h-0 flex-col bg-[var(--canvas)]" data-testid="xlsx-layout-view">
      <LayoutViewBanner dirty={dirty} />
      <div className="relative flex-1 min-w-0 min-h-0 overflow-hidden" aria-busy={!ready}>
        <div ref={hostRef} className={`absolute inset-0 ${!ready || failed ? 'invisible' : ''}`} data-testid="xlsx-layout-sheet" />
        {failed ? (
          <div className="absolute inset-0 flex items-center justify-center">
            <LayoutViewError onSwitchToEdit={onSwitchToEdit} />
          </div>
        ) : !ready && (
          <div className="absolute inset-0 flex items-center justify-center">
            <LayoutViewLoading />
          </div>
        )}
      </div>
    </div>
  );
}
