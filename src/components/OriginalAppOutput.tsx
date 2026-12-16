import { useEffect, useRef, useState } from 'react';
import { Download, FileOutput, FolderOpen } from 'lucide-react';
import type { OpenDocument } from '../types/document';
import {
  bundleLimit,
  createRenderBundle,
  importApplicationOutput,
  engineName,
  libreOfficeAvailable,
  isOriginalFormat,
  originalApps,
  originalRendererAvailable,
  renderOriginalPdf,
  renderSource,
  type ApplicationOutput,
  type RenderSource,
} from '../platform/originalRender';
import {
  isIosTauriRuntime,
  isTauriRuntime,
  readNativeFilePath,
  saveBytesToDisk,
  statNativeFile,
} from '../platform/fileSystem';

interface Props {
  doc: OpenDocument;
  output?: ApplicationOutput;
  onOutput: (output?: ApplicationOutput) => void;
  disabled: boolean;
  forVerification?: boolean;
}

function checkSize(size: number) {
  if (size > bundleLimit) throw Error('64 MB 이하의 PDF 또는 출력 묶음을 선택하세요.');
}

export function OriginalAppOutput({ doc, output, onOutput, disabled, forVerification }: Props) {
  const [libre, setLibre] = useState(false);
  const [available, setAvailable] = useState<boolean>();
  const [busy, setBusy] = useState('');
  const [error, setError] = useState('');
  const [message, setMessage] = useState('');
  const picker = useRef<HTMLInputElement>(null);
  const session = useRef<{ controller: AbortController; source?: Promise<RenderSource> } | undefined>(
    undefined,
  );

  useEffect(() => {
    const controller = new AbortController();
    session.current = { controller };
    setError('');
    setMessage('');
    setBusy('');
    setAvailable(undefined);
    setLibre(false);
    if (isOriginalFormat(doc.format)) {
      void libreOfficeAvailable(doc.format).catch(() => false).then(ok => {
        if (!controller.signal.aborted) setLibre(ok);
      });
      void originalRendererAvailable(doc.format)
        .catch(() => false)
        .then((ok) => {
          if (!controller.signal.aborted) setAvailable(ok);
        });
    }
    return () => controller.abort();
  }, [doc]);

  if (!isOriginalFormat(doc.format)) return null;
  const app = originalApps[doc.format].name;
  const provider = engineName(doc.format, output?.engine);
  const stem = doc.name.replace(/\.[^./]+$/, '');
  const blocked = Boolean(busy) || disabled;
  const run = async (
    label: string,
    action: (
      getSource: () => Promise<RenderSource>,
      signal: AbortSignal,
    ) => Promise<ApplicationOutput | undefined | void>,
  ) => {
    const current = session.current;
    if (!current || blocked) return;
    const signal = current.controller.signal;
    const getSource = () => output?.source ? Promise.resolve(output.source)
      : (current.source ??= renderSource(doc));
    setError('');
    setMessage('');
    setBusy(label);
    try {
      const result = await action(getSource, signal);
      if (result && !signal.aborted) onOutput(result);
    } catch (err) {
      if (!signal.aborted && !(err instanceof DOMException && err.name === 'AbortError')) {
        setError(
          err instanceof Error
            ? err.message
            : typeof err === 'string'
              ? err
              : '출력을 준비하지 못했습니다.',
        );
      }
    } finally {
      if (!signal.aborted) setBusy('');
    }
  };

  const save = (bundle: boolean) =>
    run('파일 준비 중…', async (getSource, signal) => {
      const source = await getSource();
      if (bundle && output?.origin !== 'direct') return;
      const bytes = bundle && output ? await createRenderBundle(source, output.pdf, output.engine) : source.bytes;
      signal.throwIfAborted();
      const name = bundle ? stem + '-출력.zip' : stem + '-사본.' + source.format;
      await saveBytesToDisk(name, bytes, {
        forceSaveAs: true,
        protectedPath: doc.nativePath,
        protectedHandle: doc.nativeHandle,
      });
      if (!signal.aborted)
        setMessage(
          bundle
            ? '출력 묶음을 저장했습니다. 같은 문서 파일과 함께 옮기세요.'
            : '문서 사본을 저장했습니다.',
        );
    });

  const openFile = () => {
    if (!isTauriRuntime() || /Android/i.test(navigator.userAgent)) return picker.current?.click();
    void run('출력 파일 여는 중…', async (getSource, signal) => {
      const { open } = await import('@tauri-apps/plugin-dialog');
      const path = await open({
        multiple: false,
        directory: false,
        ...(isIosTauriRuntime()
          ? ({ pickerMode: 'document', fileAccessMode: 'copy' } as const)
          : { filters: [{ name: 'PDF 또는 출력 묶음', extensions: ['pdf', 'zip'] }] }),
      });
      if (!path || signal.aborted) return;
      onOutput();
      const stat = await statNativeFile(path);
      if (stat) checkSize(stat.size);
      const { bytes } = await readNativeFilePath(path, bundleLimit);
      signal.throwIfAborted();
      return importApplicationOutput(bytes, getSource);
    });
  };

  return (
    <div className="space-y-2 leading-relaxed" data-testid="original-app-output">
      {output?.origin === 'reference' ? (
        <p role="status" className="font-medium">
          직접 선택한 참고 PDF입니다. 현재 문서와 일치하는지 확인할 수 없습니다.
        </p>
      ) : output?.origin === 'bundle' ? (
        <p role="status">
          문서와 PDF의 해시가 일치합니다.
          <br />
          묶음에 기록된 앱은 {provider}입니다.
        </p>
      ) : output?.origin === 'direct' ? (
        <p role="status">
          {provider}에서 만든 {doc.dirty ? '편집본' : '원본'} 출력입니다.
        </p>
      ) : (
        <p className="text-[var(--text-secondary)]">
          {available === undefined
            ? '원본 앱 확인 중…'
            : available || libre
              ? '신뢰하는 문서에만 사용하세요. 원본 앱에서 임시 사본을 엽니다.'
              : '원본 앱을 직접 실행할 수 없습니다. PDF나 출력 묶음(ZIP)을 열면 이 기기에서 OpenDocs와 비교할 수 있습니다.'}
        </p>
      )}
      {available && (
        <button
          type="button"
          data-testid="render-in-app"
          disabled={blocked}
          className="toolbar-btn active w-full justify-center gap-1 disabled:opacity-50"
          onClick={() => {
            onOutput();
            void run('원본 앱에서 출력 중…', async (getSource, signal) =>
              renderOriginalPdf(await getSource(), signal),
            );
          }}
        >
          <FileOutput size={14} />
          {app}에서 출력
        </button>
      )}
      {libre && (
        <button type="button" data-testid="render-in-libreoffice" disabled={blocked}
          className="toolbar-btn w-full justify-center gap-1 disabled:opacity-50"
          onClick={() => {
            onOutput();
            void run('LibreOffice에서 출력 중…', async (getSource, signal) =>
              renderOriginalPdf(await getSource(), signal, 'libreoffice'));
          }}>
          <FileOutput size={14} /> LibreOffice에서 출력
        </button>
      )}
      <input
        hidden
        ref={picker}
        type="file"
        accept="application/pdf,.pdf,.zip,application/zip"
        aria-label="출력 파일 선택"
        onChange={(event) => {
          const file = event.target.files?.[0];
          event.target.value = '';
          if (!file) return;
          onOutput();
          void run('출력 파일 여는 중…', async (getSource, signal) => {
            checkSize(file.size);
            const bytes = new Uint8Array(await file.arrayBuffer());
            signal.throwIfAborted();
            return importApplicationOutput(bytes, getSource);
          });
        }}
      />
      <button
        type="button"
        disabled={blocked}
        className={`toolbar-btn w-full justify-center gap-1 disabled:opacity-50 ${!available && !libre && !output ? 'active' : ''}`}
        onClick={openFile}
      >
        <FolderOpen size={14} />
        PDF 또는 출력 묶음 열기
      </button>
      {(!output || output.origin === 'direct') && (
        <button
          type="button"
          disabled={blocked}
          className="toolbar-btn w-full justify-center gap-1 disabled:opacity-50"
          onClick={() => void save(false)}
        >
          <Download size={14} />
          {forVerification ? '검사용' : doc.dirty ? '편집본' : '원본'} 사본 저장
        </button>
      )}
      {output?.origin === 'direct' && (
        <button
          type="button"
          disabled={blocked}
          className="toolbar-btn w-full justify-center gap-1 disabled:opacity-50"
          onClick={() => void save(true)}
        >
          <Download size={14} />
          전체 출력 묶음 저장
        </button>
      )}
      {error && (
        <p role="alert" className="text-red-600 dark:text-red-400 break-words">
          {error}
        </p>
      )}
      {(busy || message) && <p role="status">{busy || message}</p>}
    </div>
  );
}
