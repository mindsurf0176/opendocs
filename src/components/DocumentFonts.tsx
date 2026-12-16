import { useEffect, useRef, useState } from 'react';
import { FileUp, Trash2, X } from 'lucide-react';
import { addLocalFont, maxFontBytes, removeLocalFont, type LocalFont } from '../platform/localFonts';
import { isIosTauriRuntime, isTauriRuntime, readNativeFilePath, saveBytesToDisk } from '../platform/fileSystem';
import { compareFontReports, createFontReport, maxFontReportBytes, parseFontReport, type FontComparison, type FontReport } from '../platform/fontVerification';
import { useDocumentFonts } from '../hooks/useDocumentFonts';

export function DocumentFonts({ onClose }: { onClose: () => void }) {
  const modal = useRef<HTMLDialogElement>(null);
  const picker = useRef<HTMLInputElement>(null);
  const referencePicker = useRef<HTMLInputElement>(null);
  const fonts = useDocumentFonts();
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');
  const [error, setError] = useState('');
  const [remove, setRemove] = useState<string>();
  const [report, setReport] = useState<FontReport>();
  const [comparison, setComparison] = useState<FontComparison[]>([]);
  useEffect(() => { setReport(undefined); setComparison([]); }, [fonts]);
  useEffect(() => {
    const dialog = modal.current!;
    dialog.showModal();
    return () => dialog.close();
  }, []);

  const run = async (action: () => Promise<string>) => {
    if (busy) return;
    setRemove(undefined);
    setMessage('');
    setError('');
    setBusy(true);
    try { setMessage(await action()); }
    catch (err) { if (!(err instanceof Error && err.name === 'AbortError')) setError(err instanceof Error ? err.message : '글꼴 파일을 읽을 수 없습니다.'); }
    finally { setBusy(false); }
  };
  const add = async (data: ArrayBuffer) => {
    const font = await addLocalFont(data);
    return font.label + ' 글꼴을 추가했습니다.';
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
          { filters: [{ name: '글꼴', extensions: ['ttf', 'otf'] }] }),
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
      return font.label + ' 글꼴을 이 기기의 OpenDocs에서 삭제했습니다.';
    });
  }
  async function compare(text: string) {
    const reference = parseFontReport(text);
    if (!reference.fonts.length) throw Error('기준 JSON에 비교할 글꼴이 없습니다.');
    const current = await createFontReport();
    setReport(current);
    setComparison(compareFontReports(reference, current));
    return '가져온 기준과 비교했습니다. 기준 JSON의 출처와 원본 작성 기기를 확인하세요.';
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
          { filters: [{ name: '글꼴 검증', extensions: ['json'] }] }) });
      if (!path) return '';
      const file = await readNativeFilePath(path, maxFontReportBytes);
      return compare(new TextDecoder().decode(file.bytes));
    });
  }

  return (
    <dialog ref={modal} onCancel={event => { event.preventDefault(); if (!busy) onClose(); }}
      aria-labelledby="document-fonts-title" data-testid="document-fonts"
      className="m-auto w-[min(28rem,92vw)] max-h-[86dvh] rounded-xl shadow-2xl text-[var(--text-primary)] bg-[var(--surface)] backdrop:bg-black/45">
      <header className="flex items-center justify-between border-b border-[var(--border)] px-4 py-2">
        <h2 id="document-fonts-title" className="font-semibold text-sm">문서 글꼴</h2>
        <button type="button" autoFocus className="toolbar-icon-btn max-sm:w-11 max-sm:h-11" aria-label="글꼴 창 닫기"
          disabled={busy} onClick={onClose}><X size={17} /></button>
      </header>
      <div className="p-4 text-xs leading-relaxed space-y-4">
        <p>문서에 쓰인 글꼴이 기기에 없으면 이름이 같은 글꼴 파일을 추가하세요. 글꼴은 이 기기의 OpenDocs에만 저장됩니다.</p>
        <p>이름이 같아도 버전과 글자 폭이 다를 수 있습니다. 원본 문서의 글꼴 파일 지문·버전은 여기서 확인할 수 없습니다. 작성 기기에서 검증 JSON을 내보내 이 기기에서 비교하세요. 검증 대상은 직접 추가한 글꼴입니다.</p>
        <input ref={picker} type="file" hidden accept=".ttf,.otf" onChange={event => {
          const file = event.target.files?.[0];
          event.target.value = '';
          if (!file) return;
          void run(async () => {
            if (file.size > maxFontBytes) throw Error('글꼴 하나당 20MB까지 추가할 수 있습니다.');
            return add(await file.arrayBuffer());
          });
        }} />
        <input ref={referencePicker} type="file" hidden accept=".json,application/json" onChange={event => {
          const file = event.target.files?.[0];
          event.target.value = '';
          if (!file) return;
          void run(async () => {
            if (file.size > maxFontReportBytes) throw Error('글꼴 검증 JSON은 256KB까지 열 수 있습니다.');
            return compare(await file.text());
          });
        }} />
        <div className="flex items-center justify-between gap-2">
          <button type="button" onClick={pick} disabled={busy}
            className="inline-flex gap-1.5 items-center justify-center min-h-10 px-3 font-medium rounded-md bg-[var(--accent)] text-white disabled:opacity-60">
            <FileUp size={16} />{busy ? '처리 중…' : '글꼴 추가'}
          </button>
          <span className="text-[var(--text-secondary)]">TTF · OTF, 파일당 20MB</span>
        </div>
        <div className="flex flex-wrap gap-2">
          <button type="button" className="toolbar-btn min-h-10" disabled={busy || !fonts.length} onClick={() => void run(async () => {
            setReport(await createFontReport());
            setComparison([]);
            return '저장한 파일의 지문·버전과 32px 고정 문구 폭을 확인했습니다.';
          })}>파일 검증·폭 측정</button>
          <button type="button" className="toolbar-btn min-h-10" disabled={busy || !fonts.length} onClick={() => void run(async () => {
            const current = await createFontReport();
            setReport(current);
            await saveBytesToDisk('opendocs-fonts.json', new TextEncoder().encode(JSON.stringify(current, null, 2)),
              { forceSaveAs: true, mimeType: 'application/json' });
            return '검증 JSON을 내보냈습니다. 글꼴 파일과 문서 내용은 포함되지 않습니다.';
          })}>검증 JSON 내보내기</button>
          <button type="button" className="toolbar-btn min-h-10" disabled={busy} onClick={pickReference}>기준 JSON과 비교</button>
        </div>
        {error && <p role="alert" className="text-red-600 dark:text-red-400">{error}</p>}
        {message && <p role="status">{message}</p>}
        {fonts.length > 0 && <section>
          <div className="text-[var(--text-secondary)] flex items-center justify-between pb-1">
            <h3>추가한 글꼴 {fonts.length}개</h3>
            <span>{(fonts.reduce((n, f) => n + f.size, 0) / 1048576).toFixed(1)} / 64MB</span>
          </div>
          <ul className="divide-y divide-[var(--border)] border-t border-[var(--border)]">
            {fonts.map(font => (
              <li key={font.id} className="flex items-center py-2 gap-2">
                <div className="min-w-0 flex-1">
                  <div className="font-medium break-words">{font.label} · {font.weight}{font.style === 'italic' && ' 기울임'}</div>
                  <div className="break-words text-[var(--text-secondary)]">{font.names.slice(1, 4).join(' · ')}</div>
                  <div className="break-words">파일 버전: {(report ? report.fonts.find(f => f.sha256 === font.id)?.version : font.version) ?? '확인 불가 (추정하지 않음)'}</div>
                  <details><summary>파일 지문·측정 결과</summary>
                    <p className="break-all">SHA-256: {font.id}</p>
                    {report?.fonts.filter(f => f.sha256 === font.id).map(f => <div key={f.sha256}>
                      <p>PostScript 이름: {f.postscriptName ?? '확인 불가'}</p>
                      {f.widths ? <ul>{report.samples.map((sample, i) => <li key={sample}>{sample}: {f.widths![i].toFixed(3)}px</li>)}</ul> : <p>폭 측정 불가</p>}
                      {!!f.missingGlyphs.length && <p>파일에 없는 측정 글자: {f.missingGlyphs.join(' ')}. 대체 글꼴의 폭이 포함될 수 있습니다.</p>}
                    </div>)}
                    {!report && <p>파일 검증·폭 측정을 실행하면 저장된 파일을 다시 확인합니다.</p>}
                  </details>
                </div>
                {remove === font.id && <button type="button" className="toolbar-btn" onClick={() => setRemove(undefined)}>취소</button>}
                <button type="button" aria-label={font.label + (remove === font.id ? ' 삭제 확인' : ' 삭제')}
                  disabled={busy} className="toolbar-btn min-h-10" onClick={() => erase(font)}>
                  {remove === font.id ? '삭제' : <Trash2 size={16} />}
                </button>
              </li>
            ))}
          </ul>
        </section>}
        {!!comparison.length && <section aria-label="기기 간 글꼴 비교" aria-live="polite">
          <h3 className="font-medium">기준 JSON과 비교</h3>
          <ul className="space-y-2">{comparison.map((item, i) => <li key={i}>
            <p>{item.name} · {item.status === 'same' ? '일치' : '주의·미확인'}</p>
            {item.details.map(detail => <p key={detail}>{detail}</p>)}
          </li>)}</ul>
        </section>}
        <p className="text-[var(--text-secondary)]">폭은 브라우저에서 고정 문구를 32px로 측정합니다. 일부 글자·굵기·가변 축·문단 배치까지 검증하지는 못합니다. 운영체제 글꼴과 앱 기본 대체 글꼴은 이 목록의 검증 대상에 포함되지 않습니다.</p>
        <p className="text-[var(--text-secondary)]">한글·Word·Excel·PowerPoint 문서의 화면과 인쇄에 적용됩니다. 원본 파일의 글꼴 이름은 유지됩니다.</p>
      </div>
    </dialog>
  );
}
