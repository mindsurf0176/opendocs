import { useMemo, useState } from 'react';
import CodeMirror from '@uiw/react-codemirror';
import { markdown } from '@codemirror/lang-markdown';
import { json } from '@codemirror/lang-json';
import { yaml } from '@codemirror/lang-yaml';
import { javascript } from '@codemirror/lang-javascript';
import { python } from '@codemirror/lang-python';
import { html } from '@codemirror/lang-html';
import { css } from '@codemirror/lang-css';
import { xml } from '@codemirror/lang-xml';
import { EditorView } from '@codemirror/view';
import { marked } from 'marked';
import {
  CheckCircle2,
  AlertCircle,
  Columns2,
  Eye,
  Code2,
  WrapText,
  Sparkles,
  Search,
} from 'lucide-react';
import type { DocumentFormat, TextDocumentModel } from '../types/document';
import { FindBar } from '../components/FindBar';

interface TextEditorProps {
  format: DocumentFormat;
  model: TextDocumentModel;
  dark: boolean;
  onChange: (next: TextDocumentModel) => void;
  findOpen: boolean;
  onFindOpenChange: (open: boolean) => void;
}

function getLangExtension(language: string) {
  switch (language) {
    case 'markdown':
      return markdown();
    case 'json':
      return json();
    case 'yaml':
      return yaml();
    case 'javascript':
      return javascript();
    case 'jsx':
      return javascript({ jsx: true });
    case 'typescript':
      return javascript({ typescript: true });
    case 'tsx':
      return javascript({ typescript: true, jsx: true });
    case 'python':
      return python();
    case 'html':
      return html();
    case 'css':
      return css();
    case 'xml':
      return xml();
    default:
      return [];
  }
}

export function TextEditor({
  format,
  model,
  dark,
  onChange,
  findOpen,
  onFindOpenChange,
}: TextEditorProps) {
  const isMarkdown = format === 'markdown' || model.language === 'markdown';
  const isJson = format === 'json' || model.language === 'json';
  const [viewMode, setViewMode] = useState<'edit' | 'split' | 'preview'>(
    isMarkdown ? 'split' : 'edit',
  );
  const [wordWrap, setWordWrap] = useState(true);
  const [searchQuery, setSearchQuery] = useState('');
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);

  const searchMatches = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return [];
    const lower = model.content.toLowerCase();
    const hits: Array<{ from: number; to: number }> = [];
    let idx = lower.indexOf(q);
    while (idx !== -1) {
      hits.push({ from: idx, to: idx + q.length });
      idx = lower.indexOf(q, idx + Math.max(1, q.length));
    }
    return hits;
  }, [model.content, searchQuery]);

  const replaceInText = (replacement: string, all: boolean) => {
    if (!searchQuery.trim() || searchMatches.length === 0) return;
    if (all) {
      const escaped = searchQuery.trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const nextContent = model.content.replace(new RegExp(escaped, 'gi'), replacement);
      onChange({ ...model, content: nextContent });
      return;
    }
    const hit = searchMatches[activeMatchIdx] ?? searchMatches[0];
    if (!hit) return;
    const nextContent =
      model.content.slice(0, hit.from) + replacement + model.content.slice(hit.to);
    onChange({ ...model, content: nextContent });
  };

  const extensions = useMemo(() => {
    const langExt = getLangExtension(model.language);
    const list: Array<typeof EditorView.lineWrapping | ReturnType<typeof markdown>> = Array.isArray(
      langExt,
    )
      ? [...langExt]
      : [langExt];
    if (wordWrap) list.push(EditorView.lineWrapping);
    return list;
  }, [model.language, wordWrap]);

  const jsonValidation = useMemo(() => {
    if (!isJson) return null;
    try {
      JSON.parse(model.content);
      return { ok: true as const, message: '유효한 JSON' };
    } catch (err) {
      return { ok: false as const, message: (err as Error).message };
    }
  }, [isJson, model.content]);

  const renderedMarkdown = useMemo(() => {
    if (!isMarkdown) return '';
    return marked.parse(model.content, { async: false }) as string;
  }, [isMarkdown, model.content]);

  const handleFormatJson = () => {
    try {
      const parsed = JSON.parse(model.content);
      onChange({ ...model, content: JSON.stringify(parsed, null, 2) });
    } catch {
      // Invalid JSON — indicator already displays error
    }
  };

  const lineCount = model.content ? model.content.split('\n').length : 0;
  const charCount = model.content.length;

  return (
    <div className="flex flex-col h-full min-h-0 relative">
      <FindBar
        open={findOpen}
        onClose={() => {
          onFindOpenChange(false);
          setSearchQuery('');
        }}
        query={searchQuery}
        onQueryChange={(q) => {
          setSearchQuery(q);
          setActiveMatchIdx(0);
        }}
        matchCount={searchMatches.length}
        activeMatchIndex={activeMatchIdx}
        onPrev={() => {
          if (searchMatches.length === 0) return;
          setActiveMatchIdx((i) => (i - 1 + searchMatches.length) % searchMatches.length);
        }}
        onNext={() => {
          if (searchMatches.length === 0) return;
          setActiveMatchIdx((i) => (i + 1) % searchMatches.length);
        }}
        supportsReplace
        onReplace={(r) => replaceInText(r, false)}
        onReplaceAll={(r) => replaceInText(r, true)}
      />

      {/* Sub-toolbar */}
      <div className="editor-subbar flex items-center justify-between gap-2 px-3 py-1.5 border-b border-[var(--border)] bg-[var(--surface)] overflow-x-auto shrink-0">
        <div className="flex items-center gap-1.5 shrink-0">
          {isMarkdown && (
            <div className="inline-flex rounded-md border border-[var(--border)] bg-[var(--surface-muted)] p-0.5">
              <button
                type="button"
                onClick={() => setViewMode('edit')}
                className={`toolbar-seg ${viewMode === 'edit' ? 'active' : ''}`}
              >
                <Code2 className="w-3.5 h-3.5" />
                <span>편집</span>
              </button>
              <button
                type="button"
                onClick={() => setViewMode('split')}
                className={`toolbar-seg hidden sm:inline-flex ${viewMode === 'split' ? 'active' : ''}`}
              >
                <Columns2 className="w-3.5 h-3.5" />
                <span>분할</span>
              </button>
              <button
                type="button"
                onClick={() => setViewMode('preview')}
                className={`toolbar-seg ${viewMode === 'preview' ? 'active' : ''}`}
              >
                <Eye className="w-3.5 h-3.5" />
                <span>미리보기</span>
              </button>
            </div>
          )}

          <button
            type="button"
            onClick={() => setWordWrap((v) => !v)}
            className={`toolbar-btn ${wordWrap ? 'active' : ''}`}
            title="자동 줄바꿈"
          >
            <WrapText className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">줄바꿈</span>
          </button>

          {isJson && (
            <button
              type="button"
              onClick={handleFormatJson}
              disabled={!jsonValidation?.ok}
              className="toolbar-btn disabled:opacity-40"
              title="JSON 들여쓰기 정리"
            >
              <Sparkles className="w-3.5 h-3.5" />
              <span>정리</span>
            </button>
          )}
        </div>

        <div className="flex items-center gap-3 text-xs text-[var(--text-secondary)] shrink-0 tabular-nums">
          {jsonValidation && (
            <span
              className={`inline-flex items-center gap-1 font-medium ${
                jsonValidation.ok ? 'text-emerald-600' : 'text-rose-600'
              }`}
              title={jsonValidation.message}
            >
              {jsonValidation.ok ? (
                <CheckCircle2 className="w-3.5 h-3.5" />
              ) : (
                <AlertCircle className="w-3.5 h-3.5" />
              )}
              <span className="max-w-[200px] truncate">{jsonValidation.message}</span>
            </span>
          )}
          <button
            type="button"
            onClick={() => onFindOpenChange(!findOpen)}
            className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
            title="찾기/바꾸기 (Cmd/Ctrl+F)"
            aria-label="찾기"
          >
            <Search className="w-4 h-4" />
          </button>
          <span className="uppercase font-mono text-[11px] px-1.5 py-0.5 rounded bg-[var(--surface-muted)]">
            {model.language}
          </span>
          <span>{lineCount.toLocaleString()}줄</span>
          <span className="hidden sm:inline">{charCount.toLocaleString()}자</span>
        </div>
      </div>

      {/* Editor Body */}
      <div className="flex-1 min-h-0 flex flex-col sm:flex-row overflow-hidden bg-[var(--surface)]">
        {(!isMarkdown || viewMode !== 'preview') && (
          <div
            className={`min-h-0 overflow-auto ${
              isMarkdown && viewMode === 'split'
                ? 'flex-1 border-b sm:border-b-0 sm:border-r border-[var(--border)]'
                : 'flex-1'
            }`}
          >
            <CodeMirror
              value={model.content}
              height="100%"
              theme={dark ? 'dark' : 'light'}
              extensions={extensions}
              onChange={(val) => onChange({ ...model, content: val })}
              basicSetup={{
                lineNumbers: true,
                highlightActiveLineGutter: true,
                highlightActiveLine: true,
                foldGutter: true,
                autocompletion: true,
              }}
              className="h-full text-[14px]"
            />
          </div>
        )}

        {isMarkdown && (viewMode === 'split' || viewMode === 'preview') && (
          <div className="flex-1 min-h-0 overflow-auto bg-[var(--canvas)] p-4 sm:p-8">
            <article
              className="doc-paper markdown-body mx-auto max-w-[780px] min-h-[70vh] rounded-lg border border-[var(--border)] bg-[var(--paper)] px-6 py-7 sm:px-12 sm:py-10 shadow-xs"
              dangerouslySetInnerHTML={{ __html: renderedMarkdown }}
            />
          </div>
        )}
      </div>
    </div>
  );
}
