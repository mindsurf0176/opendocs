import { useRef, useState } from 'react';
import {
  FileText,
  History,
  Settings2,
  X,
  FileSpreadsheet,
  Presentation,
  FileCode2,
  FileType2,
  FolderOpen,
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
import { FormatBadge } from './FormatBadge';

interface WelcomeViewProps {
  recentDocs: RecentDoc[];
  prefs: Preferences;
  onPreferences: (prefs: Preferences) => void;
  picking: boolean;
  busy: boolean;
  openError?: string;
  onPickFiles: () => void;
  onCreateSample: (kind: SampleTemplateKey) => void;
  onOpenRecent: (rec: RecentDoc, version?: number) => void;
  onDeleteRecent: (id: string) => void;
}

const CREATE_OPTIONS: Array<{
  kind: SampleTemplateKey;
  title: string;
  subtitle: string;
  ext: string;
  icon: typeof FileText;
  accent: string;
}> = [
  {
    kind: 'docx',
    title: 'Word 문서',
    subtitle: '서식·표·이미지 리치 편집',
    ext: '.docx',
    icon: FileText,
    accent: '#2563eb',
  },
  {
    kind: 'hwpx',
    title: '한글 문서',
    subtitle: 'KS X 6101 표준 HWPX 편집',
    ext: '.hwpx',
    icon: FileType2,
    accent: '#0284c7',
  },
  {
    kind: 'xlsx',
    title: '스프레드시트',
    subtitle: '다중 시트·수식 자동 계산',
    ext: '.xlsx',
    icon: FileSpreadsheet,
    accent: '#059669',
  },
  {
    kind: 'pptx',
    title: '프레젠테이션',
    subtitle: '슬라이드 편집·발표 모드',
    ext: '.pptx',
    icon: Presentation,
    accent: '#d97706',
  },
  {
    kind: 'pdf',
    title: 'PDF 문서',
    subtitle: '주석·형광펜·페이지 병합/회전',
    ext: '.pdf',
    icon: FileText,
    accent: '#dc2626',
  },
  {
    kind: 'markdown',
    title: 'Markdown 문서',
    subtitle: '코드 편집 + 실시간 분할 미리보기',
    ext: '.md',
    icon: FileCode2,
    accent: '#475569',
  },
  {
    kind: 'json',
    title: 'JSON / 코드',
    subtitle: '구문 강조·유효성 검증·정렬',
    ext: '.json',
    icon: FileCode2,
    accent: '#0f766e',
  },
  {
    kind: 'csv',
    title: 'CSV 데이터 표',
    subtitle: '쉼표/탭 구분 표 편집·내보내기',
    ext: '.csv',
    icon: FileSpreadsheet,
    accent: '#10b981',
  },
  {
    kind: 'text',
    title: '텍스트 / 메모',
    subtitle: '빠른 일반 텍스트·로그 편집',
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
  const unavailable = busy || picking;
  const dialog = useRef<HTMLDialogElement>(null);
  const [panel, setPanel] = useState<{ type: 'settings' } | { type: 'versions' | 'delete'; doc: RecentDoc }>({ type: 'settings' });
  const showPanel = (next: typeof panel) => {
    setPanel(next);
    dialog.current?.showModal();
  };
  const recent = (mobile: boolean) => (
    <section className="mt-6" aria-labelledby={mobile ? 'mobile-recent-title' : 'recent-title'}>
      <div className="flex items-center justify-between gap-2">
        <h2 id={mobile ? 'mobile-recent-title' : 'recent-title'} className="text-sm font-semibold flex items-center gap-2">
          {!mobile && <Clock className="w-4 h-4" aria-hidden="true" />}
          {mobile ? '최근 문서' : '이 기기에 저장된 최근 문서'}
        </h2>
        <button className="toolbar-btn min-h-11 text-xs" aria-label="최근 문서 설정" onClick={() => showPanel({ type: 'settings' })}>
          <Settings2 className="w-4 h-4" aria-hidden="true" /> 설정
        </button>
      </div>
      {recentDocs.length ? (
        <ul className="mt-1 rounded-lg border border-[var(--border)] bg-[var(--surface)] divide-y divide-[var(--border)]">
          {recentDocs.map(rec => (
            <li key={rec.id} className="flex items-center min-w-0 sm:px-2 hover:bg-[var(--surface-muted)]">
              <button type="button" disabled={unavailable} onClick={() => onOpenRecent(rec)}
                className="flex-1 min-w-0 min-h-12 flex items-center gap-2 pl-3 pr-1 text-left disabled:opacity-60">
                <FormatBadge format={rec.format} compact />
                <span className="truncate text-sm font-medium">{rec.name}</span>
                {rec.draft && <span className="text-xs text-[var(--accent)] shrink-0">복구</span>}
              </button>
              <span className="hidden sm:inline tabular-nums text-xs text-[var(--text-secondary)] mr-2">{formatBytes(rec.fileSize)}</span>
              {rec.versions.length > 0 && <button type="button" disabled={unavailable}
                aria-label={rec.name + ' 이전 버전'} title="이전 버전" onClick={() => showPanel({ type: 'versions', doc: rec })}
                className="size-11 shrink-0 grid place-items-center text-[var(--text-secondary)] hover:text-[var(--accent)]">
                <History className="w-4 h-4" aria-hidden="true" />
              </button>}
              <button type="button" disabled={unavailable} onClick={() => showPanel({ type: 'delete', doc: rec })}
                aria-label={rec.name + ' 최근 기록 삭제'} title="기록 삭제" className="size-11 shrink-0 grid place-items-center text-[var(--text-secondary)] hover:text-rose-600">
                <Trash2 aria-hidden="true" className="w-4 h-4" />
              </button>
            </li>
          ))}
        </ul>
      ) : (
        <p className="mt-1 px-3 py-3 rounded-lg border border-[var(--border)] bg-[var(--surface)] text-sm text-[var(--text-secondary)]">
          {prefs.hidden ? '최근 문서 이름을 숨겼습니다. 설정에서 다시 표시할 수 있습니다.' : '파일을 열면 여기에 표시됩니다.'}
        </p>
      )}
    </section>
  );
  return (
    <div className="flex-1 min-h-0 overflow-auto bg-[var(--bg)]">
      <div className="sm:hidden safe-bottom" data-testid="mobile-document-home">
        <div className="max-w-lg mx-auto px-4 pt-6 pb-5">
          <h1 className="text-2xl font-semibold tracking-tight">문서</h1>
          <p className="mt-1 text-sm leading-relaxed text-[var(--text-secondary)]">한글, Office, PDF를 기기에서 바로 엽니다.</p>
          <button type="button" onClick={onPickFiles} disabled={unavailable}
            className="mt-5 min-h-12 w-full rounded-lg bg-[var(--accent)] text-white flex items-center justify-center gap-2 text-sm font-semibold disabled:opacity-60">
            {picking ? <LoaderCircle className="w-4 h-4 motion-safe:animate-spin" aria-hidden="true" /> : <FolderOpen className="w-4 h-4" aria-hidden="true" />}
            {picking ? '파일을 여는 중…' : '파일 열기'}
          </button>
          {picking && <span className="sr-only" role="status">파일을 여는 중입니다.</span>}
          {openError && (
            <div className="mt-3 rounded-lg border border-rose-300 dark:border-rose-800 bg-rose-50 dark:bg-rose-950 px-3 py-2.5 flex gap-2 text-sm text-rose-900 dark:text-rose-100" role="alert">
              <CircleAlert aria-hidden="true" className="w-4 h-4 mt-0.5 shrink-0" />
              <p className="min-w-0 break-words">{openError}</p>
            </div>
          )}
          {recent(true)}
          <details className="mt-5 rounded-lg border border-[var(--border)] bg-[var(--surface)] group">
            <summary className="list-none min-h-12 flex items-center justify-between gap-2 px-3 cursor-pointer text-sm font-semibold [&::-webkit-details-marker]:hidden">
              샘플 문서 열기
              <ChevronDown aria-hidden="true" className="w-4 h-4 text-[var(--text-secondary)] group-open:rotate-180" />
            </summary>
            <div className="grid grid-cols-2 border-t border-[var(--border)] p-1.5 gap-1">
              {CREATE_OPTIONS.map(({ kind, title, icon: Icon }) => (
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
      <div className="hidden sm:block max-w-4xl mx-auto px-8 py-12">
        {/* Header + Primary Open Action */}
        <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4 pb-6 border-b border-[var(--border)]">
          <div>
            <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-[var(--text-primary)]">
              OpenDocs
            </h1>
            <p className="mt-1.5 text-sm text-[var(--text-secondary)]">
              DOCX · HWPX · HWP · XLSX · CSV · PPTX · PDF · Markdown · 코드를 외부 업로드 없이
              로컬에서 열고 편집합니다.
            </p>
          </div>
          <button
            type="button"
            onClick={onPickFiles}
            disabled={unavailable}
            className="inline-flex items-center justify-center gap-2 h-10 px-4 rounded-md bg-[var(--accent)] text-white text-sm font-medium hover:opacity-92 transition-opacity shrink-0 disabled:opacity-60"
          >
            <FolderOpen className="w-4 h-4" />
            <span>파일 열기</span>
          </button>
        </div>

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
              여기에 문서를 끌어다 놓거나 클릭해서 기기 파일을 여세요 (한글 .hwp/.hwpx 포함)
            </span>
          </div>
          <span className="hidden sm:inline font-mono text-[11px] text-[var(--text-secondary)] shrink-0">
            Cmd/Ctrl + O
          </span>
        </button>

        {/* New / Sample Document List */}
        <section className="mt-8">
          <h2 className="text-xs font-semibold uppercase tracking-wider text-[var(--text-secondary)] mb-3">
            새 문서 만들기 / 포맷별 샘플 열기
          </h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 border-t border-l border-[var(--border)] rounded-lg overflow-hidden bg-[var(--surface)]">
            {CREATE_OPTIONS.map((item) => {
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
      <dialog ref={dialog} aria-labelledby="recent-dialog-title" className="m-auto max-w-md w-[calc(100%-2rem)] max-h-[85dvh] overflow-y-auto rounded-xl bg-[var(--surface)] text-[var(--text-primary)] p-5 shadow-xl backdrop:bg-black/40 text-sm">
        <div className="flex items-center justify-between gap-2 mb-3">
          <h2 className="font-semibold" id="recent-dialog-title">
            {panel.type === 'settings' ? '최근 문서 설정' : panel.type === 'versions' ? '이전 버전' : '기기에서 기록을 삭제할까요?'}
          </h2>
          <button onClick={() => dialog.current?.close()} aria-label="닫기" className="toolbar-icon-btn"><X className="w-4 h-4" /></button>
        </div>
        {panel.type === 'settings' ? (
          <div className="space-y-4">
            <label className="flex items-center gap-2 min-h-10">
              <input type="checkbox" checked={prefs.hidden} onChange={e => onPreferences({ ...prefs, hidden: e.target.checked })} />
              홈과 사이드바에서 최근 문서 숨기기
            </label>
            <p className="text-xs leading-relaxed text-[var(--text-secondary)]">목록을 숨겨도 열어 본 파일과 임시 저장본은 기기에 남습니다.</p>
            <label className="flex items-center justify-between gap-3">저장한 기록 보관 기간
              <select className="min-h-10 px-2 rounded border border-[var(--border)] bg-[var(--surface)]"
                value={prefs.days} onChange={e => onPreferences({ ...prefs, days: Number(e.target.value) })}>
                <option value={0}>계속 보관</option>
                {[7, 30, 90].map(days => <option value={days} key={days}>{days}일</option>)}
              </select>
            </label>
            <p className="text-xs leading-relaxed text-[var(--text-secondary)]">기간이 지난 기록과 이전 버전은 자동 삭제됩니다. 복구 표시가 있는 문서와 열려 있는 문서는 유지합니다.</p>
          </div>
        ) : (
          <>
            <p className="break-all font-medium">{panel.doc.name}</p>
            {panel.type === 'versions' ? (
              <>
                <p className="my-3 text-xs text-[var(--text-secondary)]">이전 버전을 별도 탭에서 사본으로 엽니다. 최근 5개까지 보관합니다.</p>
                {panel.doc.versions.map(v => <button key={v.version} className="flex w-full items-center justify-between min-h-12 gap-2 border-t border-[var(--border)] text-left"
                  onClick={() => { dialog.current?.close(); onOpenRecent(panel.doc, v.version); }}>
                  <span>{new Date(v.updatedAt).toLocaleString('ko-KR')}<span className="block text-xs text-[var(--text-secondary)]">{v.draft ? '임시 저장' : '저장본'} · {formatBytes(v.fileSize)}</span></span>
                  <span className="text-[var(--accent)] shrink-0">사본 열기</span>
                </button>)}
              </>
            ) : (
              <>
                <p className="my-3">이 기기에 보관한 임시 저장본과 이전 버전도 모두 지워집니다. 원본 파일은 유지됩니다.</p>
                <div className="flex justify-end gap-3">
                  <button onClick={() => dialog.current?.close()} className="toolbar-btn min-h-11">취소</button>
                  <button className="px-3 min-h-11 rounded-md bg-rose-700 text-white" onClick={() => { dialog.current?.close(); onDeleteRecent(panel.doc.id); }}>기록 삭제</button>
                </div>
              </>
            )}
          </>
        )}
      </dialog>
    </div>
  );
}
