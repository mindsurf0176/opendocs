import { t } from '../i18n';
import { useEffect, useMemo, useRef, useState } from 'react';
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
import { listenJump } from '../platform/documentJump';
import { loadDocViewState, saveDocViewState } from '../platform/docViewState';

interface TextEditorProps {
  docId?: string;
  resumeEnabled?: boolean;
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
  docId,
  resumeEnabled = true,
  format,
  model,
  dark,
  onChange,
  findOpen,
  onFindOpenChange,
}: TextEditorProps) {
  const isMarkdown = format === 'markdown' || model.language === 'markdown';
  const isJson = format === 'json' || model.language === 'json';
  const saved = useMemo(() => (docId && resumeEnabled ? loadDocViewState(docId) : undefined), [docId, resumeEnabled]);
  const [viewMode, setViewMode] = useState<'edit' | 'split' | 'preview'>(() => {
    if (saved?.viewMode === 'edit' || saved?.viewMode === 'split' || saved?.viewMode === 'preview') {
      if (isMarkdown || saved.viewMode === 'edit') return saved.viewMode;
    }
    return isMarkdown ? 'split' : 'edit';
  });
  const [wordWrap, setWordWrap] = useState(() => (typeof saved?.wordWrap === 'boolean' ? saved.wordWrap : true));
  const [searchQuery, setSearchQuery] = useState('');
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);
  const viewRef = useRef<EditorView | null>(null);
  const restoredRef = useRef<string | undefined>(undefined);

  useEffect(() => {
    if (!docId || !resumeEnabled) return;
    saveDocViewState(docId, { viewMode, wordWrap });
  }, [docId, resumeEnabled, viewMode, wordWrap]);

  useEffect(() => listenJump(({ query }) => {
    if (!query?.trim()) return;
    setSearchQuery(query.trim());
    setActiveMatchIdx(0);
    onFindOpenChange(true);
    if (viewMode === 'preview') setViewMode(isMarkdown ? 'split' : 'edit');
    const view = viewRef.current;
    if (!view) return;
    const idx = model.content.toLowerCase().indexOf(query.trim().toLowerCase());
    if (idx < 0) return;
    const from = idx;
    const to = idx + query.trim().length;
    view.dispatch({
      selection: { anchor: from, head: to },
      effects: EditorView.scrollIntoView(from, { y: 'center' }),
    });
  }), [model.content, isMarkdown, viewMode, onFindOpenChange]);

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
      return { ok: true as const, message: '' };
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
                <span>{t('편집', 'Edit')}</span>
              </button>
              <button
                type="button"
                onClick={() => setViewMode('split')}
                className={`toolbar-seg hidden sm:inline-flex ${viewMode === 'split' ? 'active' : ''}`}
              >
                <Columns2 className="w-3.5 h-3.5" />
                <span>{t('분할', 'Split')}</span>
              </button>
              <button
                type="button"
                onClick={() => setViewMode('preview')}
                className={`toolbar-seg ${viewMode === 'preview' ? 'active' : ''}`}
              >
                <Eye className="w-3.5 h-3.5" />
                <span>{t('미리보기', 'Preview')}</span>
              </button>
            </div>
          )}

          <button
            type="button"
            onClick={() => setWordWrap((v) => !v)}
            className={`toolbar-btn ${wordWrap ? 'active' : ''}`}
            title={t('자동 줄바꿈', 'Word wrap')}
          >
            <WrapText className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">{t('줄바꿈', 'Wrap')}</span>
          </button>

          {isJson && (
            <button
              type="button"
              onClick={handleFormatJson}
              disabled={!jsonValidation?.ok}
              className="toolbar-btn disabled:opacity-40"
              title={t('JSON 들여쓰기 정리', 'Format JSON')}
            >
              <Sparkles className="w-3.5 h-3.5" />
              <span>{t('정리', 'Format')}</span>
            </button>
          )}
        </div>

        <div className="flex items-center gap-3 text-xs text-[var(--text-secondary)] shrink-0 tabular-nums">
          {jsonValidation && (
            <span
              className={`inline-flex items-center gap-1 font-medium ${
                jsonValidation.ok ? 'text-emerald-600' : 'text-rose-600'
              }`}
              title={jsonValidation.ok ? t('유효한 JSON', 'Valid JSON') : jsonValidation.message}
            >
              {jsonValidation.ok ? (
                <CheckCircle2 className="w-3.5 h-3.5" />
              ) : (
                <AlertCircle className="w-3.5 h-3.5" />
              )}
              <span className="max-w-[200px] truncate">{jsonValidation.ok ? t('유효한 JSON', 'Valid JSON') : jsonValidation.message}</span>
            </span>
          )}
          <button
            type="button"
            onClick={() => onFindOpenChange(!findOpen)}
            className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
            title={t('찾기/바꾸기 (Cmd/Ctrl+F)', 'Find and replace (Cmd/Ctrl+F)')}
            aria-label={t('찾기', 'Find')}
          >
            <Search className="w-4 h-4" />
          </button>
          <span className="uppercase font-mono text-[11px] px-1.5 py-0.5 rounded bg-[var(--surface-muted)]">
            {model.language}
          </span>
          <span>{lineCount.toLocaleString()}{t('줄', ' lines')}</span>
          <span className="hidden sm:inline">{charCount.toLocaleString()}{t('자', ' characters')}</span>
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
              onCreateEditor={(view) => {
                viewRef.current = view;
                if (docId && resumeEnabled && restoredRef.current !== docId) {
                  restoredRef.current = docId;
                  const state = loadDocViewState(docId);
                  const len = view.state.doc.length;
                  if (state?.textSelection) {
                    const anchor = Math.max(0, Math.min(len, state.textSelection.anchor));
                    const head = Math.max(0, Math.min(len, state.textSelection.head));
                    view.dispatch({ selection: { anchor, head } });
                  }
                  if (state?.scrollTop !== undefined) {
                    requestAnimationFrame(() => {
                      view.scrollDOM.scrollTop = state.scrollTop!;
                      if (state.scrollLeft !== undefined) view.scrollDOM.scrollLeft = state.scrollLeft;
                    });
                  }
                  view.scrollDOM.addEventListener('scroll', () => {
                    saveDocViewState(docId, {
                      scrollTop: Math.round(view.scrollDOM.scrollTop),
                      scrollLeft: Math.round(view.scrollDOM.scrollLeft),
                    });
                  }, { passive: true });
                }
              }}
              onUpdate={(vu) => {
                if (docId && resumeEnabled && vu.selectionSet) {
                  const sel = vu.state.selection.main;
                  saveDocViewState(docId, { textSelection: { anchor: sel.anchor, head: sel.head } });
                }
              }}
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
