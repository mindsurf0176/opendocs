import { getLocale, setLocale, t, type Locale } from '../i18n';
import { useRef, useState, type ReactNode } from 'react';
import {
  Camera,
  FileText,
  History,
  Settings2,
  X,
  FileSpreadsheet,
  Presentation,
  FileCode2,
  FileType2,
  FolderOpen,
  Layers,
  Upload,
  Clock,
  Trash2,
  ChevronDown,
  CircleAlert,
  LoaderCircle,
} from 'lucide-react';
import type { SampleTemplateKey } from '../formats';
import type { RecentDoc } from '../platform/storage';
import type { Preferences } from '../hooks/useWorkspace';
import { VersionChanges } from './VersionChanges';
import { FormatBadge } from './FormatBadge';

interface WelcomeViewProps {
  proAction?: ReactNode;
  onPhotoOcr?: () => void;
  onOpenBatch?: () => void;
  resumeCount?: number;
  onResume?: () => void;
  recentDocs: RecentDoc[];
  prefs: Preferences;
  onPreferences: (prefs: Preferences) => void;
  picking: boolean;
  busy: boolean;
  openError?: string;
  onPickFiles: () => void;
  onCreateSample: (kind: SampleTemplateKey) => void;
  onOpenRecent: (rec: RecentDoc, version?: number) => void;
  onDeleteRecent: (id: string, version: number) => void;
}

const createOptions = (): Array<{
  kind: SampleTemplateKey;
  title: string;
  subtitle: string;
  ext: string;
  icon: typeof FileText;
  accent: string;
}> => [
  {
    kind: 'docx',
    title: t('Word 문서', 'Word document'),
    subtitle: t('서식·표·이미지 리치 편집', 'Format text, tables and images'),
    ext: '.docx',
    icon: FileText,
    accent: '#2563eb',
  },
  {
    kind: 'hwpx',
    title: t('한글 문서', 'Hangul document'),
    subtitle: t('KS X 6101 표준 HWPX 편집', 'Edit KS X 6101 HWPX files'),
    ext: '.hwpx',
    icon: FileType2,
    accent: '#0284c7',
  },
  {
    kind: 'xlsx',
    title: t('스프레드시트', 'Spreadsheet'),
    subtitle: t('다중 시트·수식 자동 계산', 'Sheets and formulas'),
    ext: '.xlsx',
    icon: FileSpreadsheet,
    accent: '#059669',
  },
  {
    kind: 'pptx',
    title: t('프레젠테이션', 'Presentation'),
    subtitle: t('슬라이드 편집·발표 모드', 'Edit and present slides'),
    ext: '.pptx',
    icon: Presentation,
    accent: '#d97706',
  },
  {
    kind: 'pdf',
    title: t('PDF 문서', 'PDF document'),
    subtitle: t('주석·형광펜·페이지 병합/회전', 'Annotate, highlight, merge and rotate'),
    ext: '.pdf',
    icon: FileText,
    accent: '#dc2626',
  },
  {
    kind: 'markdown',
    title: t('Markdown 문서', 'Markdown document'),
    subtitle: t('코드 편집 + 실시간 분할 미리보기', 'Edit with a live split preview'),
    ext: '.md',
    icon: FileCode2,
    accent: '#475569',
  },
  {
    kind: 'json',
    title: t('JSON / 코드', 'JSON / Code'),
    subtitle: t('구문 강조·유효성 검증·정렬', 'Highlight, validate and format'),
    ext: '.json',
    icon: FileCode2,
    accent: '#0f766e',
  },
  {
    kind: 'csv',
    title: t('CSV 데이터 표', 'CSV table'),
    subtitle: t('쉼표/탭 구분 표 편집·내보내기', 'Edit and export CSV or TSV'),
    ext: '.csv',
    icon: FileSpreadsheet,
    accent: '#10b981',
  },
  {
    kind: 'text',
    title: t('텍스트 / 메모', 'Text / Notes'),
    subtitle: t('빠른 일반 텍스트·로그 편집', 'Edit plain text and logs'),
    ext: '.txt',
    icon: FileText,
    accent: '#64748b',
  },
];

function formatBytes(n: number): string {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / (1024 * 1024)).toFixed(1)} MB`;
}

export function WelcomeView({
  proAction, onPhotoOcr, onOpenBatch, resumeCount = 0, onResume,
  recentDocs,
  prefs,
  onPreferences,
  picking,
  busy,
  openError,
  onPickFiles,
  onCreateSample,
  onOpenRecent,
  onDeleteRecent,
}: WelcomeViewProps) {
  const options = createOptions();
  const languagePicker = (
    <span className="relative inline-flex">
      <select
        aria-label={t('언어', 'Language')}
        className="appearance-none min-h-11 max-w-44 rounded-md border border-[var(--border)] bg-[var(--surface)] pl-3 pr-8 text-sm text-[var(--text-primary)]"
        value={getLocale()}
        onChange={event => setLocale(event.target.value as Locale)}
      >
        <option value="system">{t('기기 언어', 'System language')}</option>
        <option value="ko" lang="ko">한국어</option>
        <option value="en" lang="en">English</option>
      </select>
      <ChevronDown aria-hidden="true" className="pointer-events-none absolute right-2 top-1/2 -translate-y-1/2 size-4" />
    </span>
  );
  const unavailable = busy || picking;
  const photo = onPhotoOcr && <button type="button" disabled={unavailable} onClick={onPhotoOcr}
    className="mt-2 sm:mt-0 min-h-11 sm:min-h-10 w-full sm:w-auto px-3 shrink-0 rounded-lg border border-[var(--border)] bg-[var(--surface)] flex items-center justify-center gap-2 text-sm font-medium disabled:opacity-60">
    <Camera className="size-4" aria-hidden="true" />{t('사진 OCR', 'Photo OCR')}
  </button>;
  const resume = !prefs.hidden && prefs.resume !== false && resumeCount > 0 && onResume &&
    <button type="button" disabled={unavailable} onClick={onResume}
      className="mt-3 flex gap-2 items-center justify-center w-full min-h-11 bg-[var(--surface)] border border-[var(--border)] rounded-lg text-sm text-[var(--accent)] font-medium disabled:opacity-60">
      <History className="size-4" aria-hidden="true" />
      {t(`이전 작업 이어서 열기 · 탭 ${resumeCount}개`, `Resume previous session · ${resumeCount} ${resumeCount === 1 ? 'tab' : 'tabs'}`)}
    </button>;
  const [compare, setCompare] = useState<number>();
  const dialog = useRef<HTMLDialogElement>(null);
  const [panel, setPanel] = useState<{ type: 'settings' } | { type: 'versions' | 'delete'; doc: RecentDoc }>({ type: 'settings' });
  const showPanel = (next: typeof panel) => {
    setCompare(undefined);
    setPanel(next);
    dialog.current?.showModal();
  };
  const recent = (mobile: boolean) => (
    <section className="mt-6" aria-labelledby={mobile ? 'mobile-recent-title' : 'recent-title'}>
      <div className="flex items-center justify-between gap-2">
        <h2 id={mobile ? 'mobile-recent-title' : 'recent-title'} className="text-sm font-semibold flex items-center gap-2">
          {!mobile && <Clock className="w-4 h-4" aria-hidden="true" />}
          {mobile ? t('최근 문서', 'Recent documents') : t('이 기기에 저장된 최근 문서', 'Recent documents on this device')}
        </h2>
        <button className="toolbar-btn min-h-11 text-xs" aria-label={t('최근 문서 설정', 'Recent document settings')} onClick={() => showPanel({ type: 'settings' })}>
          <Settings2 className="w-4 h-4" aria-hidden="true" /> {t('설정', 'Settings')}
        </button>
      </div>
      {!prefs.hidden && recentDocs.length ? (
        <ul className="mt-1 rounded-lg border border-[var(--border)] bg-[var(--surface)] divide-y divide-[var(--border)]">
          {recentDocs.map(rec => (
            <li key={rec.id} className="flex items-center min-w-0 sm:px-2 hover:bg-[var(--surface-muted)]">
              <button type="button" disabled={unavailable} onClick={() => onOpenRecent(rec)}
                className={`flex-1 min-w-0 flex pl-3 pr-1 text-left disabled:opacity-60 ${mobile
                  ? 'flex-wrap items-center gap-x-2 gap-y-1 py-2.5' : 'min-h-12 items-center gap-2'}`}>
                <FormatBadge format={rec.format} compact />
                <span className={`truncate text-sm font-medium ${mobile ? 'order-first basis-full' : ''}`} title={rec.name}>{rec.name}</span>
                {rec.draft && <span className="text-xs text-[var(--accent)] shrink-0">{t('복구', 'Recover')}</span>}
              </button>
              {!mobile && <span className="tabular-nums text-xs text-[var(--text-secondary)] mr-2">{formatBytes(rec.fileSize)}</span>}
              {rec.versions.length > 0 && <button type="button" disabled={unavailable}
                aria-label={rec.name + t(' 이전 버전', ' — previous versions')} title={t('이전 버전', 'Previous versions')} onClick={() => showPanel({ type: 'versions', doc: rec })}
                className="size-11 shrink-0 grid place-items-center text-[var(--text-secondary)] hover:text-[var(--accent)]">
                <History className="w-4 h-4" aria-hidden="true" />
              </button>}
              <button type="button" disabled={unavailable} onClick={() => showPanel({ type: 'delete', doc: rec })}
                aria-label={rec.name + t(' 최근 기록 삭제', ' — remove from recents')} title={t('기록 삭제', 'Remove from recents')} className="size-11 shrink-0 grid place-items-center text-[var(--text-secondary)] hover:text-rose-600">
                <Trash2 aria-hidden="true" className="w-4 h-4" />
              </button>
            </li>
          ))}
        </ul>
      ) : (
        <p className="mt-1 px-3 py-3 rounded-lg border border-[var(--border)] bg-[var(--surface)] text-sm text-[var(--text-secondary)]">
          {prefs.hidden ? t('최근 문서 이름을 숨겼습니다. 설정에서 다시 표시할 수 있습니다.', 'Recent file names are hidden. Show them again in Settings.') : t('파일을 열면 여기에 표시됩니다.', 'Files you open will appear here.')}
        </p>
      )}
    </section>
  );
  return (
    <div className="flex-1 min-h-0 overflow-auto bg-[var(--bg)]">
      <div className="compact-home sm:hidden safe-bottom" data-testid="mobile-document-home">
        <div className="max-w-lg mx-auto px-4 pt-6 pb-5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h1 className="text-2xl font-semibold tracking-tight">{t('문서', 'Documents')}</h1>
            {languagePicker}
          </div>
          <p className="mt-1 text-sm leading-relaxed text-[var(--text-secondary)]">{t('한글, Office, PDF를 기기에서 바로 엽니다.', 'Open Hangul, Office and PDF files on this device.')}</p>
          <button type="button" onClick={onPickFiles} disabled={unavailable}
            className="mt-5 min-h-12 w-full rounded-lg bg-[var(--accent)] text-white flex items-center justify-center gap-2 text-sm font-semibold disabled:opacity-60">
            {picking ? <LoaderCircle className="w-4 h-4 motion-safe:animate-spin" aria-hidden="true" /> : <FolderOpen className="w-4 h-4" aria-hidden="true" />}
            {picking ? t('파일을 여는 중…', 'Opening…') : t('파일 열기', 'Open file')}
          </button>
          {photo}
          {onOpenBatch && (
            <button type="button" disabled={unavailable} onClick={onOpenBatch} data-testid="mobile-welcome-batch-btn"
              className="mt-2 min-h-11 w-full rounded-lg border border-[var(--border)] bg-[var(--surface)] flex items-center justify-center gap-2 text-sm font-medium disabled:opacity-60">
              <Layers className="size-4" aria-hidden="true" />{t('문서 일괄 처리', 'Batch processing')}
            </button>
          )}
          {resume}
          {proAction && <div className="mt-3">{proAction}</div>}
          {picking && <span className="sr-only" role="status">{t('파일을 여는 중입니다.', 'Opening file…')}</span>}
          {openError && (
            <div className="mt-3 rounded-lg border border-rose-300 dark:border-rose-800 bg-rose-50 dark:bg-rose-950 px-3 py-2.5 flex gap-2 text-sm text-rose-900 dark:text-rose-100" role="alert">
              <CircleAlert aria-hidden="true" className="w-4 h-4 mt-0.5 shrink-0" />
              <p className="min-w-0 break-words">{openError}</p>
            </div>
          )}
          {recent(true)}
          <details className="mt-5 rounded-lg border border-[var(--border)] bg-[var(--surface)] group">
            <summary className="list-none min-h-12 flex items-center justify-between gap-2 px-3 cursor-pointer text-sm font-semibold [&::-webkit-details-marker]:hidden">
              {t('샘플 문서 열기', 'Open sample documents')}
              <ChevronDown aria-hidden="true" className="w-4 h-4 text-[var(--text-secondary)] group-open:rotate-180" />
            </summary>
            <div className="grid grid-cols-2 border-t border-[var(--border)] p-1.5 gap-1">
              {options.map(({ kind, title, icon: Icon }) => (
                <button key={kind} type="button" disabled={unavailable} onClick={() => onCreateSample(kind)}
                  className="min-h-11 flex items-center gap-2 rounded-md px-2 text-left text-xs active:bg-[var(--surface-muted)] disabled:opacity-60">
                  <Icon aria-hidden="true" className="w-4 h-4 shrink-0 text-[var(--text-secondary)]" />
                  {title}
                </button>
              ))}
            </div>
          </details>
        </div>
      </div>
      <div className="wide-home hidden sm:block max-w-4xl mx-auto px-8 py-12">
        {/* Header + Primary Open Action */}
        <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4 pb-6 border-b border-[var(--border)]">
          <div>
            <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-[var(--text-primary)]">
              OpenDocs
            </h1>
            <p className="mt-1.5 text-sm text-[var(--text-secondary)]">
              {t('DOCX · HWPX · HWP · XLSX · CSV · PPTX · PDF · Markdown · 코드를 외부 업로드 없이 로컬에서 열고 편집합니다.', 'Open and edit DOCX, HWPX, HWP, XLSX, CSV, PPTX, PDF, Markdown and code locally without uploading files.')}
            </p>
          </div>
          {languagePicker}
          {photo}
          {onOpenBatch && (
            <button
              type="button"
              disabled={unavailable}
              onClick={onOpenBatch}
              data-testid="welcome-batch-btn"
              className="mt-2 sm:mt-0 inline-flex items-center justify-center gap-2 h-10 px-3 rounded-md border border-[var(--border)] bg-[var(--surface)] text-sm font-medium hover:bg-[var(--surface-muted)] shrink-0 disabled:opacity-60"
            >
              <Layers className="w-4 h-4" aria-hidden="true" />
              <span>{t('일괄 처리', 'Batch')}</span>
            </button>
          )}
          <button
            type="button"
            onClick={onPickFiles}
            disabled={unavailable}
            className="inline-flex items-center justify-center gap-2 h-10 px-4 rounded-md bg-[var(--accent)] text-white text-sm font-medium hover:opacity-92 transition-opacity shrink-0 disabled:opacity-60"
          >
            <FolderOpen className="w-4 h-4" />
            <span>{t('파일 열기', 'Open file')}</span>
          </button>
        </div>

        {proAction && <div className="mt-5">{proAction}</div>}
        {openError && <p role="alert" className="mt-4 rounded-lg border border-rose-300 dark:border-rose-800 bg-rose-50 dark:bg-rose-950 p-3 text-sm text-rose-900 dark:text-rose-100 break-words">{openError}</p>}
        {/* Dropzone Hint */}
        <button
          type="button"
          onClick={onPickFiles}
          disabled={unavailable}
          className="mt-6 w-full flex items-center justify-between gap-3 px-4 py-3.5 rounded-lg border border-dashed border-[var(--border)] bg-[var(--surface)] hover:border-[var(--accent)] transition-colors text-left"
        >
          <div className="flex items-center gap-3 min-w-0">
            <Upload className="w-4 h-4 text-[var(--text-secondary)] shrink-0" />
            <span className="text-sm text-[var(--text-secondary)] truncate">
              {t('여기에 문서를 끌어다 놓거나 클릭해서 기기 파일을 여세요 (한글 .hwp/.hwpx 포함)', 'Drop a document here or click to open a local file, including .hwp and .hwpx')}
            </span>
          </div>
          <span className="hidden sm:inline font-mono text-[11px] text-[var(--text-secondary)] shrink-0">
            Cmd/Ctrl + O
          </span>
        </button>

        {resume}
        {/* New / Sample Document List */}
        <section className="mt-8">
          <h2 className="text-xs font-semibold uppercase tracking-wider text-[var(--text-secondary)] mb-3">
            {t('새 문서 만들기 / 포맷별 샘플 열기', 'Create a document or open a sample')}
          </h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 border-t border-l border-[var(--border)] rounded-lg overflow-hidden bg-[var(--surface)]">
            {options.map((item) => {
              const Icon = item.icon;
              return (
                <button
                  key={item.kind}
                  type="button"
                  onClick={() => onCreateSample(item.kind)}
                  className="group flex items-start gap-3 p-4 border-r border-b border-[var(--border)] text-left hover:bg-[var(--surface-muted)] transition-colors"
                >
                  <div
                    className="w-8 h-8 rounded-md flex items-center justify-center shrink-0 mt-0.5"
                    style={{
                      backgroundColor: `${item.accent}14`,
                      color: item.accent,
                    }}
                  >
                    <Icon className="w-4 h-4" />
                  </div>
                  <div className="min-w-0 flex-1">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-sm font-semibold text-[var(--text-primary)] group-hover:text-[var(--accent)] transition-colors">
                        {item.title}
                      </span>
                      <span className="font-mono text-[11px] text-[var(--text-secondary)]">
                        {item.ext}
                      </span>
                    </div>
                    <p className="mt-0.5 text-xs text-[var(--text-secondary)] truncate">
                      {item.subtitle}
                    </p>
                  </div>
                </button>
              );
            })}
          </div>
        </section>

        {recent(false)}
      </div>
      <dialog onClose={() => { setCompare(undefined); setPanel({ type: 'settings' }); }} ref={dialog} aria-labelledby="recent-dialog-title" className="recent-dialog m-auto max-w-md w-[calc(100%-2rem)] max-h-[85dvh] overflow-y-auto overscroll-contain rounded-xl bg-[var(--surface)] text-[var(--text-primary)] px-4 pb-4 shadow-xl backdrop:bg-black/40 text-sm">
        <div className="sticky top-0 z-10 flex items-center justify-between gap-2 mb-3 py-1 border-b border-[var(--border)] bg-[var(--surface)]">
          <h2 className="font-semibold" id="recent-dialog-title">
            {panel.type === 'settings' ? t('최근 문서 설정', 'Recent document settings') : panel.type === 'versions' ? t('이전 버전', 'Previous versions') : t('기기에서 기록을 삭제할까요?', 'Remove from this device’s history?')}
          </h2>
          <button onClick={() => dialog.current?.close()} aria-label={t('닫기', 'Close')} className="toolbar-icon-btn"><X className="w-4 h-4" /></button>
        </div>
        {panel.type === 'settings' || prefs.hidden ? (
          <div className="space-y-4">
            <label className="flex items-center gap-2 min-h-10">
              <input type="checkbox" checked={prefs.hidden} onChange={e => onPreferences({ ...prefs, hidden: e.target.checked })} />
              {t('홈과 사이드바에서 최근 문서 숨기기', 'Hide recent documents on the home screen and sidebar')}
            </label>
            <p className="text-xs leading-relaxed text-[var(--text-secondary)]">{t('목록을 숨겨도 열어 본 파일과 임시 저장본은 기기에 남습니다.', 'Files and drafts stay on this device when the list is hidden.')}</p>
            <label className="flex items-center gap-2 min-h-10">
              <input type="checkbox" checked={prefs.resume !== false} onChange={e => onPreferences({ ...prefs, resume: e.target.checked })} />
              {t('열린 탭과 마지막 읽은 위치 기억하기', 'Remember open tabs and reading positions')}
            </label>
            <p className="text-xs text-[var(--text-secondary)]">{t('끄면 저장한 탭과 위치를 지웁니다. 문서와 임시 저장본은 유지됩니다.', 'Turning this off clears saved tabs and positions. Documents and drafts are kept.')}</p>
            <label className="flex items-center justify-between gap-3">{t('저장한 기록 보관 기간', 'Keep history for')}
              <span className="relative inline-flex shrink-0">
                <select className="appearance-none min-h-10 pl-2 pr-8 rounded border border-[var(--border)] bg-[var(--surface)]"
                  value={prefs.days} onChange={e => onPreferences({ ...prefs, days: Number(e.target.value) })}>
                  <option value={0}>{t('계속 보관', 'Forever')}</option>
                  {[7, 30, 90].map(days => <option value={days} key={days}>{days}{t('일', ' days')}</option>)}
                </select>
                <ChevronDown aria-hidden="true" className="pointer-events-none absolute right-2 top-1/2 -translate-y-1/2 size-4" />
              </span>
            </label>
            <p className="text-xs leading-relaxed text-[var(--text-secondary)]">{t('기간이 지난 기록과 이전 버전은 자동 삭제됩니다. 복구 표시가 있는 문서와 열려 있는 문서는 유지합니다.', 'Expired entries and previous versions are removed automatically. Open files and files marked for recovery are kept.')}</p>
          </div>
        ) : (
          <>
            <p className="break-all font-medium">{panel.doc.name}</p>
            {panel.type === 'versions' ? (
              <>
                <p className="my-3 text-xs text-[var(--text-secondary)]">{t('이전 버전을 별도 탭에서 사본으로 엽니다. 최근 5개까지 보관합니다.', 'Open a copy in a new tab. Up to five versions are kept.')}</p>
                {panel.doc.versions.map(v => <div key={v.version}>
                  <button disabled={unavailable} className="flex w-full items-center justify-between min-h-12 gap-2 border-t border-[var(--border)] text-left"
                  onClick={() => { dialog.current?.close(); onOpenRecent(panel.doc, v.version); }}>
                  <span>{new Date(v.updatedAt).toLocaleString(t('ko-KR', 'en'))}<span className="block text-xs text-[var(--text-secondary)]">{v.draft ? t('임시 저장', 'Draft') : t('저장본', 'Saved')} · {formatBytes(v.fileSize)}</span></span>
                  <span className="text-[var(--accent)] shrink-0">{t('사본 열기', 'Open copy')}</span>
                </button>
                <button className="toolbar-btn min-h-10 text-xs" aria-expanded={compare === v.version}
                  onClick={() => setCompare(compare === v.version ? undefined : v.version)}>
                  {compare === v.version ? t('비교 닫기', 'Hide changes') : t('최신 기록과 비교', 'Compare with latest')}
                </button>
                {compare === v.version && <VersionChanges doc={panel.doc} version={v.version} />}
                </div>)}
              </>
            ) : (
              <>
                <p className="my-3">{t('이 기기에 보관한 임시 저장본과 이전 버전도 모두 지워집니다. 원본 파일은 유지됩니다.', 'This also removes drafts and previous versions from this device. The original file stays intact.')}</p>
                <div className="flex flex-wrap justify-end gap-2">
                  <button onClick={() => dialog.current?.close()} className="toolbar-btn min-h-11">{t('취소', 'Cancel')}</button>
                  <button className="px-3 min-h-11 rounded-md bg-rose-700 text-white" onClick={() => { dialog.current?.close(); onDeleteRecent(panel.doc.id, panel.doc.version); }}>{t('기록 삭제', 'Remove from recents')}</button>
                </div>
              </>
            )}
          </>
        )}
      </dialog>
    </div>
  );
}
