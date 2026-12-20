import { t } from '../i18n';
import { useDocumentFonts } from '../hooks/useDocumentFonts';
import { officeOptions } from '../platform/documentFonts';
import { classifyDocumentFonts, inspectPackageFontNames } from '../platform/fontComparison';
import { useFontPreviewVersion } from '../hooks/useFontPreviewVersion';
import { FontSuggestions } from './DocumentFonts';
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
  const fontPreviewVersion = useFontPreviewVersion();
  const [missingFonts, setMissingFonts] = useState<string[]>([]);
  useEffect(() => {
    if (!bytes.length) { setMissingFonts([]); return; }
    let cancelled = false;
    void inspectPackageFontNames('xlsx', bytes).then((names) => {
      if (cancelled) return;
      setMissingFonts(classifyDocumentFonts(names).filter(item => item.status !== 'local').map(item => item.name));
    }).catch(() => {});
    return () => { cancelled = true; };
  }, [bytes, fonts, fontPreviewVersion]);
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
          errorPlaceholder: { title: t('표시할 수 없는 요소', 'Unsupported element') },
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
  }, [bytes, fonts, fontPreviewVersion]);

  const ready = result?.bytes === bytes;
  const failed = ready && result.failed;

  return (
    <div className="flex flex-1 min-w-0 min-h-0 flex-col bg-[var(--canvas)]" data-testid="xlsx-layout-view">
      <LayoutViewBanner dirty={dirty} />
      {missingFonts.length > 0 && !failed && (
        <details className="shrink-0 max-h-[28%] overflow-y-auto border-b border-[var(--border)] px-3 py-1.5 text-xs text-[var(--text-secondary)]" data-testid="xlsx-font-notice">
          <summary className="cursor-pointer">{t(`문서 글꼴 ${missingFonts.length}개 확인 필요`, `Check document fonts: ${missingFonts.length}`)}</summary>
          <p className="mt-1 break-words">{missingFonts.slice(0, 8).join(', ')}{missingFonts.length > 8 ? t(' 외', ' and others') : ''}</p>
          <FontSuggestions missing={missingFonts} />
          <button className="toolbar-btn mt-1" type="button" onClick={() => window.dispatchEvent(new Event('opendocs:fonts'))}>
            {t('글꼴 비교 · 추가', 'Compare / add fonts')}
          </button>
        </details>
      )}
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
