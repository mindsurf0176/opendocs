import { t } from '../i18n';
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
  if (size > bundleLimit) throw Error(t('64 MB 이하의 PDF 또는 출력 묶음을 선택하세요.', "Select a PDF or output package up to 64 MB."));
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
              : t('출력을 준비하지 못했습니다.', "Could not prepare the output."),
        );
      }
    } finally {
      if (!signal.aborted) setBusy('');
    }
  };

  const save = (bundle: boolean) =>
    run(t('파일 준비 중…', "Preparing file…"), async (getSource, signal) => {
      const source = await getSource();
      if (bundle && output?.origin !== 'direct') return;
      const bytes = bundle && output ? await createRenderBundle(source, output.pdf, output.engine) : source.bytes;
      signal.throwIfAborted();
      const name = bundle ? stem + t('-출력.zip', "-output.zip") : stem + t('-사본.', "-copy.") + source.format;
      await saveBytesToDisk(name, bytes, {
        forceSaveAs: true,
        protectedPath: doc.nativePath,
        protectedHandle: doc.nativeHandle,
      });
      if (!signal.aborted)
        setMessage(
          bundle
            ? t('출력 묶음을 저장했습니다. 같은 문서 파일과 함께 옮기세요.', "Output package saved. Keep it with the matching document.")
            : t('문서 사본을 저장했습니다.', "Document copy saved."),
        );
    });

  const openFile = () => {
    if (!isTauriRuntime() || /Android/i.test(navigator.userAgent)) return picker.current?.click();
    void run(t('출력 파일 여는 중…', "Opening output…"), async (getSource, signal) => {
      const { open } = await import('@tauri-apps/plugin-dialog');
      const path = await open({
        multiple: false,
        directory: false,
        ...(isIosTauriRuntime()
          ? ({ pickerMode: 'document', fileAccessMode: 'copy' } as const)
          : { filters: [{ name: t('PDF 또는 출력 묶음', "PDF or output package"), extensions: ['pdf', 'zip'] }] }),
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
          {t("직접 선택한 참고 PDF입니다. 현재 문서와 일치하는지 확인할 수 없습니다.", "This is a reference PDF. Its match with this document cannot be verified.")}
        </p>
      ) : output?.origin === 'bundle' ? (
        <p role="status">
          {t("문서와 PDF의 해시가 일치합니다.", "The document and PDF match the hashes in the package.")}
          <br />
          {t("묶음에 기록된 앱은", "Source app:")} {provider}{t("입니다.", ".")}
        </p>
      ) : output?.origin === 'direct' ? (
        <p role="status">
          {provider}{t("에서 만든", " produced this")} {doc.dirty ? t('편집본', "edited") : t('원본', "original")} {t("출력입니다.", "layout.")}
        </p>
      ) : (
        <p className="text-[var(--text-secondary)]">
          {available === undefined
            ? t('원본 앱 확인 중…', "Checking original app…")
            : available || libre
              ? t('신뢰하는 문서에만 사용하세요. 원본 앱에서 임시 사본을 엽니다.', "Use trusted documents only. The original app opens a temporary copy.")
              : t('원본 앱을 직접 실행할 수 없습니다. PDF나 출력 묶음(ZIP)을 열면 이 기기에서 OpenDocs와 비교할 수 있습니다.', "The original app cannot open here. Open a PDF or output ZIP to compare it with OpenDocs.")}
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
            void run(t('원본 앱에서 출력 중…', "Generating output in the original app…"), async (getSource, signal) =>
              renderOriginalPdf(await getSource(), signal),
            );
          }}
        >
          <FileOutput size={14} />
          {app}{t("에서 출력", " output")}
        </button>
      )}
      {libre && (
        <button type="button" data-testid="render-in-libreoffice" disabled={blocked}
          className="toolbar-btn w-full justify-center gap-1 disabled:opacity-50"
          onClick={() => {
            onOutput();
            void run(t('LibreOffice에서 출력 중…', "Generating output in LibreOffice…"), async (getSource, signal) =>
              renderOriginalPdf(await getSource(), signal, 'libreoffice'));
          }}>
          <FileOutput size={14} /> {t("LibreOffice에서 출력", "Generate with LibreOffice")}
        </button>
      )}
      <input
        hidden
        ref={picker}
        type="file"
        accept="application/pdf,.pdf,.zip,application/zip"
        aria-label={t("출력 파일 선택", "Select output file")}
        onChange={(event) => {
          const file = event.target.files?.[0];
          event.target.value = '';
          if (!file) return;
          onOutput();
          void run(t('출력 파일 여는 중…', "Opening output…"), async (getSource, signal) => {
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
        {t("PDF 또는 출력 묶음 열기", "Open PDF or output package")}
      </button>
      {(!output || output.origin === 'direct') && (
        <button
          type="button"
          disabled={blocked}
          className="toolbar-btn w-full justify-center gap-1 disabled:opacity-50"
          onClick={() => void save(false)}
        >
          <Download size={14} />
          {forVerification ? t('검사용', "Verification") : doc.dirty ? t('편집본', "Edited") : t('원본', "Original")} {t("사본 저장", "copy")}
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
          {t("전체 출력 묶음 저장", "Save full output package")}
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
