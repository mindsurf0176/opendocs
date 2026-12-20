import { t } from '../i18n';
import { useEffect, useMemo, useRef, useState } from 'react';
import { Columns2, Eye, FileUp, Layers, RotateCcw, Trash2, X } from 'lucide-react';
import { addLocalFont, fontKey, maxFontBytes, removeLocalFont, type LocalFont } from '../platform/localFonts';
import { isIosTauriRuntime, isTauriRuntime, readNativeFilePath, saveBytesToDisk } from '../platform/fileSystem';
import { compareFontReports, createFontReport, maxFontReportBytes, parseFontReport, type FontComparison, type FontReport } from '../platform/fontVerification';
import { suggestBundledFont, type FontSuggestion } from '../platform/fontSuggestions';
import {
  clearPreviewFontOverrides,
  extractFontSampleExcerpt,
  formatFontStack,
  getPreviewFontOverrides,
  inspectActiveDocumentFonts,
  measureSubstituteMetrics,
  setPreviewFontOverride,
  type DocumentFontUsage,
} from '../platform/fontComparison';
import { useFontPreviewVersion } from '../hooks/useFontPreviewVersion';
import { useDocumentFonts } from '../hooks/useDocumentFonts';
import type { OpenDocument } from '../types/document';

const BUNDLED_TARGETS = ['OpenDocs Gothic', 'OpenDocs Myeongjo', 'OpenDocs Carlito', 'OpenDocs Caladea'] as const;

function SuggestionList({ rows }: { rows: { name: string; suggestion?: FontSuggestion }[] }) {
  if (!rows.length) return null;
  return <section className="my-2 space-y-1 break-words">
    <h3 className="font-medium">{t('대체 글꼴 추천', 'Suggested fallback fonts')}</h3>
    <ul className="max-h-40 overflow-auto space-y-1">
      {rows.map(({ name, suggestion }, index) => <li key={index}>
        <bdi>{name}</bdi> → {suggestion
          ? <><bdi>{suggestion.target}</bdi> · {suggestion.reason}</>
          : t('추천 근거가 부족합니다. 원본 글꼴을 추가하세요.', 'No reliable match. Add the original font.')}
      </li>)}
    </ul>
    <p>{t('추천은 자동 적용되지 않습니다. 원본 글꼴은 그대로 유지됩니다. 글자 모양과 폭, 줄바꿈은 미리보기에서 확인하세요.',
      'Suggestions are not applied automatically. Original fonts are preserved. Check glyphs, widths and line breaks in the preview.')}</p>
  </section>;
}

export function FontSuggestions({ missing }: { missing: readonly string[] }) {
  const fonts = useDocumentFonts();
  const seen = new Set(fonts.flatMap(font => font.names.map(fontKey)));
  const rows = [];
  for (const name of missing) {
    const key = fontKey(name);
    if (!key || seen.has(key)) continue;
    seen.add(key);
    rows.push({ name, suggestion: suggestBundledFont([name]) });
  }
  return <SuggestionList rows={rows} />;
}

export function DocumentFonts({ onClose, activeDoc }: { onClose: () => void; activeDoc?: OpenDocument | null }) {
  const modal = useRef<HTMLDialogElement>(null);
  const picker = useRef<HTMLInputElement>(null);
  const referencePicker = useRef<HTMLInputElement>(null);
  const fonts = useDocumentFonts();
  const previewVer = useFontPreviewVersion();
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');
  const [error, setError] = useState('');
  const [remove, setRemove] = useState<string>();
  const [report, setReport] = useState<FontReport>();
  const [comparison, setComparison] = useState<FontComparison[]>([]);

  // Live font substitution comparison state
  const [docFonts, setDocFonts] = useState<DocumentFontUsage[]>([]);
  const [sourceFont, setSourceFont] = useState('함초롬바탕');
  const [targetFont, setTargetFont] = useState<string>('OpenDocs Myeongjo');
  const [sampleText, setSampleText] = useState(() => extractFontSampleExcerpt(activeDoc));
  const [compareLayout, setCompareLayout] = useState<'side-by-side' | 'overlay'>('side-by-side');

  useEffect(() => {
    setSampleText(extractFontSampleExcerpt(activeDoc));
    let cancelled = false;
    void inspectActiveDocumentFonts(activeDoc).then((list) => {
      if (cancelled) return;
      setDocFonts(list);
      const preferred = list.find(f => f.status !== 'local') ?? list[0];
      if (preferred) {
        setSourceFont(preferred.name);
        if (preferred.activeTarget) setTargetFont(preferred.activeTarget);
        else if (preferred.suggestion?.target) setTargetFont(preferred.suggestion.target);
      }
    }).catch(() => {});
    return () => { cancelled = true; };
  }, [activeDoc, fonts]);

  useEffect(() => { setReport(undefined); setComparison([]); }, [fonts]);
  useEffect(() => {
    const dialog = modal.current!;
    dialog.showModal();
    return () => dialog.close();
  }, []);

  const targetChoices = useMemo(() => [
    ...BUNDLED_TARGETS,
    ...fonts.map(f => f.family),
  ], [fonts]);

  const liveMetrics = useMemo(
    () => measureSubstituteMetrics(sourceFont, targetFont, sampleText, 15, 280),
    [sourceFont, targetFont, sampleText],
  );
  const activeOverrides = useMemo(() => {
    void previewVer;
    return getPreviewFontOverrides();
  }, [previewVer]);
  const isAppliedForSource = activeOverrides.some(o => fontKey(o.source) === fontKey(sourceFont) && o.target === targetFont);

  const run = async (action: () => Promise<string>) => {
    if (busy) return;
    setRemove(undefined);
    setMessage('');
    setError('');
    setBusy(true);
    try { setMessage(await action()); }
    catch (err) { if (!(err instanceof Error && err.name === 'AbortError')) setError(err instanceof Error ? err.message : t('글꼴 파일을 읽을 수 없습니다.', 'Cannot read the font file.')); }
    finally { setBusy(false); }
  };
  const add = async (data: ArrayBuffer) => {
    const font = await addLocalFont(data);
    return font.label + t(' 글꼴을 추가했습니다.', ' added.');
  };
  function pick() {
    if (!isTauriRuntime() || /Android/i.test(navigator.userAgent)) {
      picker.current?.click();
      return;
    }
    void run(async () => {
      const { open } = await import('@tauri-apps/plugin-dialog');
      const path = await open({
        multiple: false, directory: false,
        ...(isIosTauriRuntime() ? { pickerMode: 'document', fileAccessMode: 'copy' } as const :
          { filters: [{ name: t('글꼴', 'Font'), extensions: ['ttf', 'otf'] }] }),
      });
      if (!path) return '';
      const file = await readNativeFilePath(path, maxFontBytes);
      return add(file.bytes.slice().buffer);
    });
  }
  function erase(font: LocalFont) {
    if (remove !== font.id) { setRemove(font.id); return; }
    void run(async () => {
      await removeLocalFont(font);
      return font.label + t(' 글꼴을 이 기기의 OpenDocs에서 삭제했습니다.', ' removed from OpenDocs on this device.');
    });
  }
  async function compare(text: string) {
    const reference = parseFontReport(text);
    if (!reference.fonts.length) throw Error(t('기준 JSON에 비교할 글꼴이 없습니다.', 'No fonts to compare in the reference JSON.'));
    const current = await createFontReport();
    setReport(current);
    setComparison(compareFontReports(reference, current));
    return t('가져온 기준과 비교했습니다. 기준 JSON의 출처와 원본 작성 기기를 확인하세요.', 'Compared with the imported reference. Check its source and the device that created it.');
  }
  function pickReference() {
    if (!isTauriRuntime() || /Android/i.test(navigator.userAgent)) {
      referencePicker.current?.click();
      return;
    }
    void run(async () => {
      const { open } = await import('@tauri-apps/plugin-dialog');
      const path = await open({ multiple: false, directory: false,
        ...(isIosTauriRuntime() ? { pickerMode: 'document', fileAccessMode: 'copy' } as const :
          { filters: [{ name: t('글꼴 검증', 'Font verification'), extensions: ['json'] }] }) });
      if (!path) return '';
      const file = await readNativeFilePath(path, maxFontReportBytes);
      return compare(new TextDecoder().decode(file.bytes));
    });
  }

  return (
    <dialog ref={modal} onCancel={event => { event.preventDefault(); if (!busy) onClose(); }}
      aria-labelledby="document-fonts-title" data-testid="document-fonts"
      className="m-auto w-[min(36rem,94vw)] max-h-[88dvh] overflow-y-auto rounded-xl shadow-2xl text-[var(--text-primary)] bg-[var(--surface)] backdrop:bg-black/45">
      <header className="sticky top-0 z-10 bg-[var(--surface)] flex items-center justify-between border-b border-[var(--border)] px-4 py-2">
        <h2 id="document-fonts-title" className="font-semibold text-sm">{t('문서 글꼴', 'Document fonts')}</h2>
        <button type="button" autoFocus className="toolbar-icon-btn max-sm:w-11 max-sm:h-11" aria-label={t('글꼴 창 닫기', 'Close fonts')}
          disabled={busy} onClick={onClose}><X size={17} /></button>
      </header>
      <div className="p-4 text-xs leading-relaxed space-y-4">
        <p>{t('문서에 쓰인 글꼴이 기기에 없으면 이름이 같은 글꼴 파일을 추가하세요. 글꼴은 이 기기의 OpenDocs에만 저장됩니다.', 'If a document font is missing, add a font file with the same name. Fonts stay in OpenDocs on this device.')}</p>
        <p>{t('이름이 같아도 버전과 글자 폭이 다를 수 있습니다. 원본 문서의 글꼴 파일 지문·버전은 여기서 확인할 수 없습니다. 작성 기기에서 검증 JSON을 내보내 이 기기에서 비교하세요. 검증 대상은 직접 추가한 글꼴입니다.', 'Fonts with identical names can have different versions and widths. The original font fingerprints and versions are unavailable here. Export verification JSON on the original device and compare it here. Only manually added fonts are checked.')}</p>

        {/* Real-time substitute font before/after comparison */}
        <section aria-label={t('대체 글꼴 적용 전후 실시간 비교', 'Live font substitution comparison')}
          data-testid="font-live-compare"
          className="rounded-lg border border-[var(--border)] bg-[var(--surface-muted)]/60 p-3 space-y-2.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h3 className="font-semibold">{t('대체 글꼴 전후 실시간 비교', 'Live before/after font comparison')}</h3>
            <div className="flex gap-1">
              <button type="button" onClick={() => setCompareLayout('side-by-side')}
                aria-pressed={compareLayout === 'side-by-side'}
                className={`toolbar-btn !text-[11px] gap-1 ${compareLayout === 'side-by-side' ? 'active' : ''}`}>
                <Columns2 size={13} />{t('좌우 비교', 'Side by side')}
              </button>
              <button type="button" onClick={() => setCompareLayout('overlay')}
                aria-pressed={compareLayout === 'overlay'}
                className={`toolbar-btn !text-[11px] gap-1 ${compareLayout === 'overlay' ? 'active' : ''}`}>
                <Layers size={13} />{t('겹쳐 비교', 'Overlay')}
              </button>
            </div>
          </div>

          {docFonts.length > 0 && (
            <div className="flex flex-wrap gap-1">
              {docFonts.map((f) => (
                <button key={f.name} type="button"
                  onClick={() => {
                    setSourceFont(f.name);
                    if (f.activeTarget) setTargetFont(f.activeTarget);
                    else if (f.suggestion?.target) setTargetFont(f.suggestion.target);
                  }}
                  className={`px-2 py-1 rounded border text-[11px] ${fontKey(sourceFont) === fontKey(f.name)
                    ? 'border-[var(--accent)] bg-[var(--accent-soft)] text-[var(--accent)] font-medium'
                    : 'border-[var(--border)] bg-[var(--surface)]'}`}>
                  {f.name}
                  <span className="ml-1 text-[10px] opacity-75">
                    {f.status === 'local' ? t('로컬', 'Local') : f.status === 'bundled-substitute' ? t('대체', 'Mapped') : t('확인', 'Check')}
                  </span>
                </button>
              ))}
            </div>
          )}

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
            <label className="space-y-1">
              <span className="block text-[11px] text-[var(--text-secondary)]">{t('적용 전 (원본 글꼴명)', 'Before (authored font)')}</span>
              <input type="text" value={sourceFont} onChange={(e) => setSourceFont(e.target.value)}
                className="w-full h-8 px-2 rounded border border-[var(--border)] bg-[var(--surface)]" />
            </label>
            <label className="space-y-1">
              <span className="block text-[11px] text-[var(--text-secondary)]">{t('적용 후 (대체 글꼴)', 'After (substitute font)')}</span>
              <select value={targetFont} onChange={(e) => setTargetFont(e.target.value)}
                className="w-full h-8 px-2 rounded border border-[var(--border)] bg-[var(--surface)]">
                {targetChoices.map((choice) => <option key={choice} value={choice}>{choice}</option>)}
              </select>
            </label>
          </div>

          <label className="block space-y-1">
            <span className="block text-[11px] text-[var(--text-secondary)]">{t('비교 문구 (직접 입력 가능)', 'Sample text')}</span>
            <input type="text" value={sampleText} onChange={(e) => setSampleText(e.target.value)}
              className="w-full h-8 px-2 rounded border border-[var(--border)] bg-[var(--surface)]" />
          </label>

          {compareLayout === 'side-by-side' ? (
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              <div className="p-2.5 rounded border border-[var(--border)] bg-white text-zinc-900">
                <div className="text-[10px] text-zinc-500 mb-1">{t('적용 전', 'Before')}: {sourceFont}</div>
                <p style={{ fontFamily: formatFontStack(sourceFont), fontSize: 15, lineHeight: 1.5 }} className="break-words">
                  {sampleText || '한글 Abc 123'}
                </p>
              </div>
              <div className="p-2.5 rounded border border-[var(--border)] bg-white text-zinc-900">
                <div className="text-[10px] text-zinc-500 mb-1">{t('적용 후', 'After')}: {targetFont}</div>
                <p style={{ fontFamily: formatFontStack(targetFont), fontSize: 15, lineHeight: 1.5 }} className="break-words">
                  {sampleText || '한글 Abc 123'}
                </p>
              </div>
            </div>
          ) : (
            <div className="p-2.5 rounded border border-[var(--border)] bg-white relative overflow-hidden">
              <div className="text-[10px] text-zinc-500 mb-1">
                <span className="text-blue-600 font-semibold">{t('파랑: 적용 전', 'Blue: before')}</span>
                {' · '}
                <span className="text-rose-600 font-semibold">{t('빨강: 적용 후', 'Red: after')}</span>
              </div>
              <div className="relative min-h-14">
                <p style={{ fontFamily: formatFontStack(sourceFont), fontSize: 15, lineHeight: 1.5 }}
                  className="text-blue-600/80 break-words">
                  {sampleText || '한글 Abc 123'}
                </p>
                <p style={{ fontFamily: formatFontStack(targetFont), fontSize: 15, lineHeight: 1.5 }}
                  className="absolute inset-0 text-rose-600/70 break-words pointer-events-none">
                  {sampleText || '한글 Abc 123'}
                </p>
              </div>
            </div>
          )}

          <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] tabular-nums text-[var(--text-secondary)]" data-testid="font-live-metrics">
            <span>{t('폭 차이', 'Width delta')}: <strong>{liveMetrics.widthDeltaPct >= 0 ? '+' : ''}{liveMetrics.widthDeltaPct.toFixed(1)}%</strong></span>
            <span>{t('예상 줄 수', 'Est. lines')}: <strong>{liveMetrics.beforeLines} → {liveMetrics.afterLines}</strong></span>
            <span>{t('어센트 차', 'Ascent Δ')}: <strong>{liveMetrics.ascentDeltaPx >= 0 ? '+' : ''}{liveMetrics.ascentDeltaPx.toFixed(1)}px</strong></span>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button type="button" data-testid="font-preview-apply"
              onClick={() => setPreviewFontOverride(sourceFont, isAppliedForSource ? null : targetFont)}
              className={`toolbar-btn !text-xs gap-1 ${isAppliedForSource ? 'active' : ''}`}>
              <Eye size={13} />
              {isAppliedForSource
                ? t('문서 미리보기 해제', 'Revert preview substitution')
                : t('문서 화면에 미리보기 적용', 'Preview on current document')}
            </button>
            {activeOverrides.length > 0 && (
              <button type="button" onClick={clearPreviewFontOverrides} className="toolbar-btn !text-xs gap-1">
                <RotateCcw size={13} />{t(`전체 미리보기 초기화 (${activeOverrides.length})`, `Reset all (${activeOverrides.length})`)}
              </button>
            )}
          </div>
          <p className="text-[11px] text-[var(--text-secondary)]">
            {t('미리보기 전용이며 저장 시 원본 파일의 글꼴 이름은 바뀌지 않습니다.', 'Preview only. Saving preserves the original font names in the file.')}
          </p>
        </section>

        <input ref={picker} type="file" hidden accept=".ttf,.otf" onChange={event => {
          const file = event.target.files?.[0];
          event.target.value = '';
          if (!file) return;
          void run(async () => {
            if (file.size > maxFontBytes) throw Error(t('글꼴 하나당 20MB까지 추가할 수 있습니다.', 'Each font must be 20 MB or smaller.'));
            return add(await file.arrayBuffer());
          });
        }} />
        <input ref={referencePicker} type="file" hidden accept=".json,application/json" onChange={event => {
          const file = event.target.files?.[0];
          event.target.value = '';
          if (!file) return;
          void run(async () => {
            if (file.size > maxFontReportBytes) throw Error(t('글꼴 검증 JSON은 256KB까지 열 수 있습니다.', 'Verification JSON must be 256 KB or smaller.'));
            return compare(await file.text());
          });
        }} />
        <div className="flex items-center justify-between gap-2">
          <button type="button" onClick={pick} disabled={busy}
            className="inline-flex gap-1.5 items-center justify-center min-h-10 px-3 font-medium rounded-md bg-[var(--accent)] text-white disabled:opacity-60">
            <FileUp size={16} />{busy ? t('처리 중…', 'Working…') : t('글꼴 추가', 'Add font')}
          </button>
          <span className="text-[var(--text-secondary)]">{t('TTF · OTF, 파일당 20MB', 'TTF · OTF, 20 MB per file')}</span>
        </div>
        <div className="flex flex-wrap gap-2">
          <button type="button" className="toolbar-btn min-h-10" disabled={busy || !fonts.length} onClick={() => void run(async () => {
            setReport(await createFontReport());
            setComparison([]);
            return t('저장한 파일의 지문·버전과 32px 고정 문구 폭을 확인했습니다.', 'Checked fingerprints, versions and sample widths at 32 px.');
          })}>{t('파일 검증·폭 측정', 'Verify files and measure widths')}</button>
          <button type="button" className="toolbar-btn min-h-10" disabled={busy || !fonts.length} onClick={() => void run(async () => {
            const current = await createFontReport();
            setReport(current);
            await saveBytesToDisk('opendocs-fonts.json', new TextEncoder().encode(JSON.stringify(current, null, 2)),
              { forceSaveAs: true, mimeType: 'application/json' });
            return t('검증 JSON을 내보냈습니다. 글꼴 파일과 문서 내용은 포함되지 않습니다.', 'Exported verification JSON without font files or document content.');
          })}>{t('검증 JSON 내보내기', 'Export verification JSON')}</button>
          <button type="button" className="toolbar-btn min-h-10" disabled={busy} onClick={pickReference}>{t('기준 JSON과 비교', 'Compare with reference JSON')}</button>
        </div>
        {error && <p role="alert" className="text-red-600 dark:text-red-400">{error}</p>}
        {message && <p role="status">{message}</p>}
        {fonts.length > 0 && <section>
          <div className="text-[var(--text-secondary)] flex items-center justify-between pb-1">
            <h3>{t('추가한 글꼴', 'Added fonts')} {fonts.length}{t('개', ' total')}</h3>
            <span>{(fonts.reduce((n, f) => n + f.size, 0) / 1048576).toFixed(1)} / 64MB</span>
          </div>
          <ul className="divide-y divide-[var(--border)] border-t border-[var(--border)]">
            {fonts.map(font => (
              <li key={font.id} className="flex items-center py-2 gap-2">
                <div className="min-w-0 flex-1">
                  <div className="font-medium break-words">{font.label} · {font.weight}{font.style === 'italic' && t(' 기울임', ' italic')}</div>
                  <div className="break-words text-[var(--text-secondary)]">{font.names.slice(1, 4).join(' · ')}</div>
                  <div className="break-words">{t('파일 버전:', 'File version:')} {(report ? report.fonts.find(f => f.sha256 === font.id)?.version : font.version) ?? t('확인 불가 (추정하지 않음)', 'Unknown')}</div>
                  <details><summary>{t('파일 지문·측정 결과', 'Fingerprint and measurements')}</summary>
                    <p className="break-all">SHA-256: {font.id}</p>
                    {report?.fonts.filter(f => f.sha256 === font.id).map(f => <div key={f.sha256}>
                      <p>{t('PostScript 이름:', 'PostScript name:')} {f.postscriptName ?? t('확인 불가', 'Unknown')}</p>
                      {f.widths ? <ul>{report.samples.map((sample, i) => <li key={sample}>{sample}: {f.widths![i].toFixed(3)}px</li>)}</ul> : <p>{t('폭 측정 불가', 'Width unavailable')}</p>}
                      {!!f.missingGlyphs.length && <p>{t('파일에 없는 측정 글자:', 'Missing characters:')} {f.missingGlyphs.join(' ')}{t('. 대체 글꼴의 폭이 포함될 수 있습니다.', '. Width may include fallback fonts.')}</p>}
                    </div>)}
                    {!report && <p>{t('파일 검증·폭 측정을 실행하면 저장된 파일을 다시 확인합니다.', 'Run verification to check the saved files again.')}</p>}
                  </details>
                </div>
                {remove === font.id && <button type="button" className="toolbar-btn" onClick={() => setRemove(undefined)}>{t('취소', 'Cancel')}</button>}
                <button type="button" aria-label={font.label + (remove === font.id ? t(' 삭제 확인', ' — confirm removal') : t(' 삭제', ' — remove'))}
                  disabled={busy} className="toolbar-btn min-h-10" onClick={() => erase(font)}>
                  {remove === font.id ? t('삭제', 'Remove') : <Trash2 size={16} />}
                </button>
              </li>
            ))}
          </ul>
        </section>}
        {!!comparison.length && <section aria-label={t('기기 간 글꼴 비교', 'Compare fonts across devices')} aria-live="polite">
          <h3 className="font-medium">{t('기준 JSON과 비교', 'Compare with reference JSON')}</h3>
          <SuggestionList rows={comparison.filter(item => item.suggestion)} />
          <ul className="space-y-2">{comparison.map((item, i) => <li key={i}>
            <p>{item.name} · {item.status === 'same' ? t('일치', 'Match') : t('주의·미확인', 'Warning or unverified')}</p>
            {item.details.map(detail => <p key={detail}>{detail}</p>)}
          </li>)}</ul>
        </section>}
        <p className="text-[var(--text-secondary)]">{t('폭은 브라우저에서 고정 문구를 32px로 측정합니다. 일부 글자·굵기·가변 축·문단 배치까지 검증하지는 못합니다. 운영체제 글꼴과 앱 기본 대체 글꼴은 이 목록의 검증 대상에 포함되지 않습니다.', 'Widths use a fixed sample at 32 px in the browser. This check does not cover all glyphs, weights, variable axes or paragraph layouts. System fonts and built-in fallback fonts are excluded.')}</p>
        <p className="text-[var(--text-secondary)]">{t('한글·Word·Excel·PowerPoint 문서의 화면과 인쇄에 적용됩니다. 원본 파일의 글꼴 이름은 유지됩니다.', 'Applies to display and printing in Hangul, Word, Excel and PowerPoint documents. Original font names are preserved.')}</p>
      </div>
    </dialog>
  );
}
