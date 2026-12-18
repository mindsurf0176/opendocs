import { t } from '../i18n';
import { useMemo, useState } from 'react';
import { Bot, Check, Copy, Play, X, Terminal, AlertCircle } from 'lucide-react';
import type { OpenDocument } from '../types/document';
import {
  applyPatchOps,
  diffDocuments,
  inspectDocument,
  readDocumentSlice,
  type AgentPatchOp,
} from '../agent/engine';

interface AgentDrawerProps {
  open: boolean;
  doc: OpenDocument;
  onClose: () => void;
  onApplyDocument: (nextDoc: OpenDocument, summary: string) => void;
}

function getDefaultOpsTemplate(doc: OpenDocument): string {
  if (doc.payload.kind === 'rich') {
    return JSON.stringify(
      [
        { op: 'set_header', text: 'AI 에이전트 검토 완료' },
        { op: 'replace_text', find: 'OpenDocs', replace: 'OpenDocs Pro' },
      ],
      null,
      2,
    );
  }
  if (doc.payload.kind === 'spreadsheet') {
    return JSON.stringify(
      [{ op: 'set_cell', cell: 'A6', value: '추가 항목' }, { op: 'set_cell', cell: 'B6', value: '1' }],
      null,
      2,
    );
  }
  if (doc.payload.kind === 'presentation') {
    return JSON.stringify(
      [
        {
          op: 'add_slide',
          title: '에이전트 요약 슬라이드',
          body: '핵심 지표를 자동으로 정리했습니다.',
          notes: '발표 시 강조할 내용',
        },
      ],
      null,
      2,
    );
  }
  if (doc.payload.kind === 'pdf') {
    return JSON.stringify(
      [{ op: 'pdf_add_note', page: 1, x: 0.65, y: 0.14, text: '에이전트 검토 완료' }],
      null,
      2,
    );
  }
  return JSON.stringify([{ op: 'append_text', text: '\n\n<!-- agent reviewed -->\n' }], null, 2);
}

export function AgentDrawer({ open, doc, onClose, onApplyDocument }: AgentDrawerProps) {
  const [tab, setTab] = useState<'inspect' | 'patch' | 'mcp'>('inspect');
  const [opsText, setOpsText] = useState(() => getDefaultOpsTemplate(doc));
  const [error, setError] = useState<string | null>(null);
  const [lastDiff, setLastDiff] = useState<string | null>(null);
  const [copiedKey, setCopiedKey] = useState<string | null>(null);

  const inspection = useMemo(() => inspectDocument(doc), [doc]);
  const markdownSlice = useMemo(() => readDocumentSlice(doc, { format: 'markdown' }), [doc]);

  if (!open) return null;

  const copyText = async (key: string, value: string) => {
    try {
      await navigator.clipboard.writeText(value);
      setCopiedKey(key);
      setTimeout(() => setCopiedKey(null), 1600);
    } catch {
      // ignore clipboard errors in headless contexts
    }
  };

  const runPatch = (dryRun: boolean) => {
    try {
      setError(null);
      const parsed = JSON.parse(opsText) as AgentPatchOp[];
      if (!Array.isArray(parsed)) {
        throw new Error(t('JSON 배열 형식의 연산 목록([ ... ])을 입력하세요.', 'Enter a JSON array of operations ([ ... ]).'));
      }
      const res = applyPatchOps(doc, parsed);
      const diff = diffDocuments(doc, res.document);
      setLastDiff(JSON.stringify({ dryRun, applied: res.appliedCount, log: res.log, diff }, null, 2));
      if (!dryRun) {
        onApplyDocument(res.document, t(`에이전트 패치 ${res.appliedCount}건 적용 완료`, `Applied ${res.appliedCount} agent operations`));
      }
    } catch (err) {
      setError((err as Error).message || t('패치 적용 실패', 'Could not apply patch'));
    }
  };

  const mcpSnippet = JSON.stringify(
    {
      mcpServers: {
        opendocs: {
          command: 'node',
          args: ['<path-to-opendocs>/dist-cli/opendocs.mjs', 'mcp'],
        },
      },
    },
    null,
    2,
  );

  const cliSnippet = `opendocs inspect "${doc.nativePath ?? doc.name}"
opendocs read "${doc.nativePath ?? doc.name}" --format markdown
opendocs edit "${doc.nativePath ?? doc.name}" --ops '${opsText.replace(/\s+/g, ' ')}' --dry-run`;

  return (
    <aside
      data-testid="agent-drawer"
      aria-label={t('AI 에이전트 도구 패널', 'AI agent tools')}
      className="fixed inset-y-0 right-0 z-40 w-[min(430px,100vw)] border-l border-[var(--border)] bg-[var(--surface)] shadow-xl flex flex-col"
    >
      <div className="h-12 px-3.5 border-b border-[var(--border)] flex items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <Bot className="w-4 h-4 text-[var(--accent)] shrink-0" />
          <span className="text-sm font-semibold truncate">{t('에이전트 인터페이스', 'Agent interface')}</span>
        </div>
        <button
          type="button"
          onClick={onClose}
          className="toolbar-icon-btn"
          aria-label={t('에이전트 패널 닫기', 'Close agent panel')}
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      {/* Tabs */}
      <div className="px-3 py-2 border-b border-[var(--border)] bg-[var(--surface-muted)] flex items-center gap-1 shrink-0">
        <button
          type="button"
          onClick={() => setTab('inspect')}
          className={`toolbar-seg ${tab === 'inspect' ? 'active' : ''}`}
        >
          {t('구조 IR', 'Document IR')}
        </button>
        <button
          type="button"
          onClick={() => {
            setTab('patch');
            setOpsText(getDefaultOpsTemplate(doc));
            setError(null);
          }}
          className={`toolbar-seg ${tab === 'patch' ? 'active' : ''}`}
        >
          {t('JSON 패치', 'JSON patch')}
        </button>
        <button
          type="button"
          onClick={() => setTab('mcp')}
          className={`toolbar-seg ${tab === 'mcp' ? 'active' : ''}`}
        >
          CLI · MCP
        </button>
      </div>

      {/* Body */}
      <div className="flex-1 min-h-0 overflow-y-auto p-3.5 space-y-3 text-xs">
        {tab === 'inspect' && (
          <>
            <div className="flex items-center justify-between">
              <span className="font-semibold text-[var(--text-secondary)]">
                {t('주소 지정 가능한 문서 아웃라인 (JSON)', 'Addressable outline (JSON)')}
              </span>
              <button
                type="button"
                onClick={() => void copyText('ir', JSON.stringify(inspection, null, 2))}
                className="toolbar-btn text-[11px]"
              >
                {copiedKey === 'ir' ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
                <span>{t('IR 복사', 'Copy IR')}</span>
              </button>
            </div>
            <pre className="p-2.5 rounded-md bg-[var(--surface-muted)] border border-[var(--border)] font-mono text-[11px] overflow-x-auto max-h-64">
              {JSON.stringify(inspection, null, 2)}
            </pre>

            <div className="flex items-center justify-between pt-1">
              <span className="font-semibold text-[var(--text-secondary)]">
                {t('토큰 절약형 Markdown 뷰', 'Compact Markdown view')}
              </span>
              <button
                type="button"
                onClick={() => void copyText('md', markdownSlice)}
                className="toolbar-btn text-[11px]"
              >
                {copiedKey === 'md' ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
                <span>{t('Markdown 복사', 'Copy Markdown')}</span>
              </button>
            </div>
            <pre className="p-2.5 rounded-md bg-[var(--surface-muted)] border border-[var(--border)] font-mono text-[11px] whitespace-pre-wrap overflow-x-auto max-h-64">
              {markdownSlice}
            </pre>
          </>
        )}

        {tab === 'patch' && (
          <>
            <p className="text-[var(--text-secondary)] leading-relaxed">
              {t('에이전트가 생성한 선언형 JSON 패치 연산을 현재 문서에 바로 적용하거나 Dry-Run으로 Diff를 먼저 확인할 수 있습니다.', 'Apply agent-generated JSON operations to this document or preview changes with a dry run.')}
            </p>
            <textarea
              data-testid="agent-ops-input"
              value={opsText}
              onChange={(e) => setOpsText(e.target.value)}
              rows={10}
              spellCheck={false}
              className="w-full p-2.5 rounded-md border border-[var(--border)] bg-[var(--surface-muted)] font-mono text-[11px] text-[var(--text-primary)] outline-none focus:border-[var(--accent)]"
            />
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => runPatch(true)}
                className="toolbar-btn flex-1 justify-center"
              >
                <span>{t('Dry-Run (Diff 미리보기)', 'Dry run (preview changes)')}</span>
              </button>
              <button
                type="button"
                data-testid="agent-apply-btn"
                onClick={() => runPatch(false)}
                className="inline-flex items-center justify-center gap-1.5 h-7 px-3 rounded-md text-xs font-medium bg-[var(--accent)] text-white hover:opacity-92 flex-1"
              >
                <Play className="w-3.5 h-3.5" />
                <span>{t('패치 적용', 'Apply patch')}</span>
              </button>
            </div>

            {error && (
              <div className="flex items-start gap-2 p-2.5 rounded-md bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-800 text-rose-700 dark:text-rose-200">
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <span>{error}</span>
              </div>
            )}

            {lastDiff && (
              <div className="space-y-1">
                <span className="font-semibold text-[var(--text-secondary)]">{t('실행 결과 & Diff', 'Result & diff')}</span>
                <pre className="p-2.5 rounded-md bg-[var(--surface-muted)] border border-[var(--border)] font-mono text-[11px] overflow-x-auto max-h-60">
                  {lastDiff}
                </pre>
              </div>
            )}
          </>
        )}

        {tab === 'mcp' && (
          <>
            <div className="space-y-1.5">
              <div className="flex items-center justify-between">
                <span className="font-semibold text-[var(--text-secondary)] inline-flex items-center gap-1">
                  <Terminal className="w-3.5 h-3.5" /> {t('CLI 빠른 명령', 'CLI quick start')}
                </span>
                <button
                  type="button"
                  onClick={() => void copyText('cli', cliSnippet)}
                  className="toolbar-btn text-[11px]"
                >
                  {copiedKey === 'cli' ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
                  <span>{t('복사', 'Copy')}</span>
                </button>
              </div>
              <pre className="p-2.5 rounded-md bg-[var(--surface-muted)] border border-[var(--border)] font-mono text-[11px] overflow-x-auto">
                {cliSnippet}
              </pre>
            </div>

            <div className="space-y-1.5 pt-2">
              <div className="flex items-center justify-between">
                <span className="font-semibold text-[var(--text-secondary)]">
                  {t('MCP 서버 설정 (Codex / Claude / Cursor / Antigravity)', 'MCP server setup (Codex / Claude / Cursor / Antigravity)')}
                </span>
                <button
                  type="button"
                  onClick={() => void copyText('mcp', mcpSnippet)}
                  className="toolbar-btn text-[11px]"
                >
                  {copiedKey === 'mcp' ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
                  <span>{t('복사', 'Copy')}</span>
                </button>
              </div>
              <pre className="p-2.5 rounded-md bg-[var(--surface-muted)] border border-[var(--border)] font-mono text-[11px] overflow-x-auto">
                {mcpSnippet}
              </pre>
            </div>

            <div className="p-2.5 rounded-md bg-[var(--surface-muted)] border border-[var(--border)] space-y-1">
              <div className="font-semibold text-[var(--text-primary)]">
                {t('브라우저 자동화 브리지 (`window.__OPENDOCS_AGENT__`)', 'Browser bridge (window.__OPENDOCS_AGENT__)')}
              </div>
              <p className="text-[var(--text-secondary)] leading-relaxed">
                {t('브라우저 에이전트는 DOM 클릭 대신 `window.__OPENDOCS_AGENT__.inspect()`, `read()`, `applyOps([...])`를 직접 호출해 현재 열린 문서를 정밀 편집할 수 있습니다.', 'Browser agents can edit this document by calling window.__OPENDOCS_AGENT__.inspect(), read() and applyOps([...]) directly.')}
              </p>
            </div>
          </>
        )}
      </div>
    </aside>
  );
}
