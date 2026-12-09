import {
  FileText,
  FileSpreadsheet,
  Presentation,
  FileCode2,
  FileType2,
  FolderOpen,
  Upload,
  Clock,
  Trash2,
} from 'lucide-react';
import type { SampleTemplateKey } from '../formats';
import type { StoredDocRecord } from '../platform/storage';
import { FormatBadge } from './FormatBadge';

interface WelcomeViewProps {
  recentDocs: StoredDocRecord[];
  onPickFiles: () => void;
  onCreateSample: (kind: SampleTemplateKey) => void;
  onOpenRecent: (rec: StoredDocRecord) => void;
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
  onPickFiles,
  onCreateSample,
  onOpenRecent,
  onDeleteRecent,
}: WelcomeViewProps) {
  return (
    <div className="flex-1 min-h-0 overflow-auto bg-[var(--bg)]">
      <div className="max-w-4xl mx-auto px-4 sm:px-8 py-8 sm:py-12">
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
            className="inline-flex items-center justify-center gap-2 h-10 px-4 rounded-md bg-[var(--accent)] text-white text-sm font-medium hover:opacity-92 transition-opacity shrink-0"
          >
            <FolderOpen className="w-4 h-4" />
            <span>파일 열기</span>
          </button>
        </div>

        {/* Dropzone Hint */}
        <button
          type="button"
          onClick={onPickFiles}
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

        {/* Recent Local Documents */}
        {recentDocs.length > 0 && (
          <section className="mt-8">
            <div className="flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wider text-[var(--text-secondary)] mb-3">
              <Clock className="w-3.5 h-3.5" />
              <span>이 기기에 저장된 최근 문서</span>
            </div>
            <div className="rounded-lg border border-[var(--border)] bg-[var(--surface)] divide-y divide-[var(--border)]">
              {recentDocs.map((rec) => (
                <div
                  key={rec.id}
                  className="flex items-center justify-between gap-3 px-4 py-2.5 hover:bg-[var(--surface-muted)] transition-colors"
                >
                  <button
                    type="button"
                    onClick={() => onOpenRecent(rec)}
                    className="flex items-center gap-3 min-w-0 flex-1 text-left"
                  >
                    <FormatBadge format={rec.format} compact />
                    <span className="text-sm font-medium text-[var(--text-primary)] truncate">
                      {rec.name}
                    </span>
                  </button>
                  <div className="flex items-center gap-3 shrink-0">
                    <span className="text-xs text-[var(--text-secondary)] tabular-nums hidden sm:inline">
                      {formatBytes(rec.fileSize)}
                    </span>
                    <button
                      type="button"
                      onClick={() => onDeleteRecent(rec.id)}
                      className="p-1.5 rounded text-[var(--text-secondary)] hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40"
                      title="기록 삭제"
                      aria-label="기록 삭제"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </section>
        )}
      </div>
    </div>
  );
}
