import { t } from '../i18n';
import { useDocumentFonts } from '../hooks/useDocumentFonts';
import { useEffect, useMemo, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import { useEditor, EditorContent, Extension, Mark, mergeAttributes } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import Underline from '@tiptap/extension-underline';
import TextAlign from '@tiptap/extension-text-align';
import TextStyle from '@tiptap/extension-text-style';
import Color from '@tiptap/extension-color';
import Highlight from '@tiptap/extension-highlight';
import Table from '@tiptap/extension-table';
import TableRow from '@tiptap/extension-table-row';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import Image from '@tiptap/extension-image';
import Placeholder from '@tiptap/extension-placeholder';
import {
  Undo2,
  Redo2,
  Bold,
  Italic,
  Underline as UnderlineIcon,
  Strikethrough,
  Highlighter,
  AlignLeft,
  AlignCenter,
  AlignRight,
  List,
  ListOrdered,
  Table as TableIcon,
  ImagePlus,
  Quote,
  Info,
  Download,
  Plus,
  Trash2,
  Combine,
  SplitSquareHorizontal,
  Search,
  AlertTriangle,
  Code2,
  Minus,
  ListTree,
  Link2,
  Unlink,
  FileText,
  Eye,
  PanelTop,
} from 'lucide-react';
import type { DocumentFormat, RichDocumentModel } from '../types/document';
import { prepareOriginal } from '../formats/richInPlaceDiff';
import { sourceBinding, inputHTML, recordInput } from './sourceEditing';
import { FormFields } from './FormFields';
import { SmartFields } from './SmartFields';
import { candidateFields } from '../platform/formCandidates';
import { loadDocViewState, saveDocViewState } from '../platform/docViewState';
import { highlightTarget, listenJump } from '../platform/documentJump';
import { HangulLayoutView, layoutParagraphs } from '../components/HangulLayoutView';
import { LayoutViewLoading } from '../components/LayoutViewShell';
import { OfficeLayoutView } from '../components/OfficeLayoutView';
import { FindBar } from '../components/FindBar';

interface RichDocEditorProps {
  docId: string;
  resumeEnabled?: boolean;
  format: DocumentFormat;
  model: RichDocumentModel;
  dirty?: boolean;
  onFormModeChange: (enabled: boolean) => void;
  onChange: (next: RichDocumentModel) => void;
  onExportFormat: (target: 'docx' | 'hwpx') => void;
  findOpen: boolean;
  onFindOpenChange: (open: boolean) => void;
}

const TEXT_COLORS = ['#18181b', '#1d4ed8', '#059669', '#dc2626', '#d97706', '#64748b'];

const FontSizeTextStyle = TextStyle.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      letterSpacing: {
        default: null,
        parseHTML: (el: HTMLElement) => el.style.letterSpacing || null,
        renderHTML: (attrs: { letterSpacing?: string }) =>
          attrs.letterSpacing ? { style: 'letter-spacing: '+attrs.letterSpacing } : {},
      },
      fontSize: {
        default: null,
        parseHTML: (element: HTMLElement) => element.style.fontSize || null,
        renderHTML: (attributes: { fontSize?: string | null }) =>
          attributes.fontSize ? { style: `font-size: ${attributes.fontSize}` } : {},
      },
    };
  },
});

const LineHeightExtension = Extension.create({
  name: 'lineHeight',
  addGlobalAttributes() {
    return [
      {
        types: ['paragraph', 'heading'],
        attributes: {
          lineHeight: {
            default: null,
            parseHTML: (element: HTMLElement) => element.style.lineHeight || null,
            renderHTML: (attributes: { lineHeight?: string | null }) =>
              attributes.lineHeight ? { style: `line-height: ${attributes.lineHeight}` } : {},
          },
        },
      },
    ];
  },
});

const LinkMark = Mark.create({
  name: 'link',
  priority: 1000,
  keepOnSplit: false,
  inclusive: false,
  addAttributes() {
    return {
      href: { default: null },
      target: { default: '_blank' },
      rel: { default: 'noopener noreferrer' },
    };
  },
  parseHTML() {
    return [{ tag: 'a[href]' }];
  },
  renderHTML({ HTMLAttributes }) {
    return ['a', mergeAttributes(HTMLAttributes), 0];
  },
});

const ResizableImage = Image.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      width: {
        default: null,
        parseHTML: (el: HTMLElement) => el.style.width || el.getAttribute('width') || null,
        renderHTML: (attrs: { width?: string | null }) =>
          attrs.width
            ? { style: `width: ${attrs.width}; max-width: 100%; height: auto;` }
            : {},
      },
    };
  },
});

function normalizeHref(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed || /^(javascript|vbscript|data):/i.test(trimmed)) return '';
  if (/^(https?:|mailto:|tel:|#|\/)/i.test(trimmed)) return trimmed;
  return `https://${trimmed}`;
}

export function RichDocEditor({
  docId,
  resumeEnabled = true,
  format,
  model,
  dirty,
  onFormModeChange,
  onChange,
  onExportFormat,
  findOpen,
  onFindOpenChange,
}: RichDocEditorProps) {
  const imageInputRef = useRef<HTMLInputElement>(null);
  const lastDocIdRef = useRef(docId);
  const isHangul = format === 'hwpx' || format === 'hwp';
  const canViewDocxLayout = format === 'docx' && model.originalFormat === 'docx' && Boolean(model.originalBytes);
  const fonts = useDocumentFonts();
  const prevViewDocIdRef = useRef(docId);
  const savedView = useMemo(() => (resumeEnabled ? loadDocViewState(docId) : undefined), [docId, resumeEnabled]);
  const [viewMode, setViewMode] = useState<'layout' | 'edit'>(() => {
    if (savedView?.viewMode === 'edit') return 'edit';
    if (savedView?.viewMode === 'layout' && (isHangul || canViewDocxLayout) && Boolean(model.originalBytes)) return 'layout';
    return (isHangul || canViewDocxLayout) && Boolean(model.originalBytes) ? 'layout' : 'edit';
  });
  const [editedPreviewBytes, setEditedPreviewBytes] = useState<Uint8Array | null>(null);
  // A restored draft already has edited text. Mapping it onto the original bitmap
  // briefly exposes the wrong paragraphs. Keep live typing mounted after first paint.
  const [previewError, setPreviewError] = useState('');
  const [previewAttempt, setPreviewAttempt] = useState(0);
  const [pendingDraft, setPendingDraft] = useState(() => !!dirty);
  const waitingForLayout = pendingDraft && dirty;
  const canShowLayout = !waitingForLayout && !previewError;
  const [verifiedPreview, setVerifiedPreview] = useState<RichDocumentModel>();
  const [blocked, setBlocked] = useState('');
  const [fitNote, setFitNote] = useState('');
  const fixed = model.layoutLocked || model.formMode;
  const readOnly = format === 'hwp' && !model.native;
  useEffect(() => {setBlocked(''); setFitNote('');},[docId, fixed]);
  const [hangulPageTexts, setHangulPageTexts] = useState<string[]>([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);
  const [outlineOpen, setOutlineOpen] = useState(false);
  const [resumeCaret, setResumeCaret] = useState(false);
  const [hfOpen, setHfOpen] = useState(false);
  const [pageView, setPageView] = useState(false);
  const [linkPopoverOpen, setLinkPopoverOpen] = useState(false);
  const [linkDraft, setLinkDraft] = useState('');
  const isHangulLayoutActive = isHangul && viewMode === 'layout';
  const isDocxLayoutActive = canViewDocxLayout && viewMode === 'layout' && !findOpen;
  const isLayoutActive = isHangulLayoutActive || isDocxLayoutActive;
  const ignoredLayoutTexts = useMemo(() => [model.headerText ?? '', model.footerText ?? ''], [model.headerText, model.footerText]);
  const canSaveInPlace = !!model.native && !model.native.unsupported && (!dirty || verifiedPreview === model);
  const hasSmartFields = useMemo(() => (model.native ? candidateFields(model.native).length > 0 : false), [model.native]);
  const canFill = !!model.native?.paragraphs.some(p => p.cell && !p.locked);
  useEffect(() => {
    if (!resumeEnabled) return;
    saveDocViewState(docId, { viewMode });
  }, [docId, resumeEnabled, viewMode]);
  const latestModelRef = useRef(model);
  latestModelRef.current = model;
  const onChangeRef = useRef(onChange);
  onChangeRef.current = onChange;

  const initialContent = useMemo(()=>inputHTML(latestModelRef.current),[docId]);
  const editor = useEditor({
    extensions: [
      StarterKit,
      sourceBinding(()=>latestModelRef.current, setBlocked),
      Underline,
      FontSizeTextStyle,
      LineHeightExtension,
      Color,
      Highlight.configure({ multicolor: false }),
      TextAlign.configure({ types: ['heading', 'paragraph'] }),
      Table.configure({ resizable: true }),
      TableRow,
      TableHeader,
      TableCell,
      LinkMark,
      ResizableImage.configure({ inline: false, allowBase64: true }),
      Placeholder.configure({ placeholder: () => t('문서 내용을 입력하세요…', 'Enter document text…') }),
    ],
    content: initialContent,
    editable: !readOnly,
    parseOptions:{preserveWhitespace:true},
    onUpdate: ({ editor: ed, transaction }) => {
      if (transaction.before.eq(ed.state.doc)) return;
      setBlocked(''); setFitNote('');
      const next = recordInput(latestModelRef.current, ed, transaction);
      latestModelRef.current = next;
      if (next.native?.unsupported) setViewMode('edit');
      onChangeRef.current(next);
    },
  }, [docId]);

  useEffect(() => {
    if (prevViewDocIdRef.current !== docId) {
      prevViewDocIdRef.current = docId;
      setViewMode((isHangul || canViewDocxLayout) && Boolean(model.originalBytes) ? 'layout' : 'edit');
      setEditedPreviewBytes(null);
      setPreviewError('');
      setPendingDraft(!!dirty);
      setHangulPageTexts([]);
      setHfOpen(false);
    }
  }, [docId, isHangul, canViewDocxLayout, model.originalBytes, dirty]);

  useEffect(() => {
    if (!editor) return;
    let timer: number | undefined;
    let observer: MutationObserver | undefined;
    const cancel = () => { observer?.disconnect(); clearTimeout(timer); };
    const stop = listenJump(({ sourceId, query }) => {
      cancel();
      if (!sourceId) {
        if (query) { setSearchQuery(query); onFindOpenChange(true); }
        return;
      }
      const locate = () => {
        const el = document.querySelector<HTMLElement>('[data-source-id="' + CSS.escape(sourceId) + '"]');
        if (!el || !el.getClientRects().length) return false;
        cancel();
        highlightTarget(el);
        return true;
      };
      if (locate()) return;
      observer = new MutationObserver(locate);
      observer.observe(document.querySelector('main') ?? document.body, { childList: true, subtree: true });
      timer = window.setTimeout(() => {
        cancel();
        const para = layoutParagraphs(editor).find(p => p.sourceId === sourceId);
        if (!para) return;
        // Use the same addressed paragraph when a page has no painted glyphs.
        setViewMode('edit');
        requestAnimationFrame(() => {
          if (editor.isDestroyed) return;
          const el = editor.view.nodeDOM(para.pos);
          if (el instanceof HTMLElement) highlightTarget(el);
        });
      }, 950);
    });
    document.addEventListener('pointerdown', cancel, true);
    return () => { cancel(); stop(); document.removeEventListener('pointerdown', cancel, true); };
  }, [editor, onFindOpenChange]);

  useEffect(() => {
    if (canViewDocxLayout && findOpen) setViewMode('edit');
  }, [canViewDocxLayout, findOpen]);

  useEffect(() => {
    if (!editor) return;
    const tabChange = lastDocIdRef.current !== docId;
    lastDocIdRef.current = docId;
    if (tabChange || model.html !== editor.getHTML()) {
      editor.chain().setMeta('addToHistory',false).setContent(inputHTML(model),false,{preserveWhitespace:true}).run();
    } else if (!dirty && model.native) {
      let i = 0;
      const tr = editor.state.tr;
      editor.state.doc.descendants((node,pos)=>{
        if (!node.isTextblock) return;
        const p = model.native!.paragraphs[i++];
        if (p && p.id !== node.attrs.sourceId && p.text === node.textContent) {
          tr.setNodeMarkup(pos,undefined,{...node.attrs,sourceId:p.id});
        }
      });
      if (tr.docChanged) editor.view.dispatch(tr.setMeta('preventUpdate',true).setMeta('addToHistory',false));
    }
  }, [docId, editor, model.html, dirty, model.native?.baseRevision]);

  useEffect(() => {
    if (!editor) return;
    if (resumeEnabled && savedView?.richSelection) {
      const size = editor.state.doc.content.size;
      const from = Math.max(1, Math.min(size - 1, savedView.richSelection.anchor));
      const to = Math.max(1, Math.min(size - 1, savedView.richSelection.head));
      try {
        if (editor.state.doc.resolve(from).parent.isTextblock && editor.state.doc.resolve(to).parent.isTextblock) {
          editor.commands.setTextSelection({ from, to });
          setResumeCaret(true);
        }
      } catch {
        // Ignore stale selection bounds on modified documents
      }
    }
    const remember = () => {
      setResumeCaret(false);
      const { anchor, head } = editor.state.selection;
      window.dispatchEvent(new CustomEvent('opendocs:rich-caret', { detail: { id: docId, pos: head } }));
      if (resumeEnabled) saveDocViewState(docId, { richSelection: { anchor, head } });
    };
    const resume = (event: Event) => {
      const detail = (event as CustomEvent<{ id: string; pos: number }>).detail;
      if (detail?.id !== docId || editor.isDestroyed) return;
      event.preventDefault();
      const pos = detail.pos;
      if (!Number.isSafeInteger(pos) || pos < 1 || pos >= editor.state.doc.content.size ||
          !editor.state.doc.resolve(pos).parent.isTextblock) return;
      // Restore the model selection silently. Only a gesture should open the phone keyboard.
      editor.commands.setTextSelection(pos);
      setResumeCaret(true);
    };
    editor.on('selectionUpdate', remember);
    window.addEventListener('opendocs:resume-caret', resume);
    return () => {
      editor.off('selectionUpdate', remember);
      window.removeEventListener('opendocs:resume-caret', resume);
    };
  }, [editor, docId]);

  useEffect(() => {
    if (!isLayoutActive && !fixed) return;
    setVerifiedPreview(undefined);
    if (!dirty && model.originalBytes) {
      setPendingDraft(false);
      setEditedPreviewBytes(null);
      setPreviewError('');
      return;
    }
    let cancelled = false;
    let started = false;
    const render = () => {
      if (started) return;
      started = true;
      void (async () => {
        const checked = await prepareOriginal(model);
        if (cancelled) return;
        if (!checked) throw Error(t('원본에 적용할 수 없는 편집입니다. 변경을 취소하세요.', 'This edit cannot be applied to the original. Undo the change.'));
        setFitNote(checked.fitNote ?? '');
        setPendingDraft(false);
        setEditedPreviewBytes(checked.bytes);
        setVerifiedPreview(model);
        setPreviewError('');
      })().catch((error: unknown) => {
        if (cancelled) return;
        setPendingDraft(false);
        setPreviewError((error instanceof Error && error.message) || t('편집 양식 생성 실패', 'Could not create editable layout.'));
      });
    };
    const timer = window.setTimeout(render, 150);
    const flush = () => { window.clearTimeout(timer); render(); };
    window.addEventListener('opendocs:flush-layout', flush);
    return () => {
      cancelled = true;
      window.clearTimeout(timer);
      window.removeEventListener('opendocs:flush-layout', flush);
    };
  }, [docId, isLayoutActive, dirty, model, editor, fonts, previewAttempt, fixed]);

  const handleImagePicked = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !editor) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        editor.chain().focus().setImage({ src: reader.result }).run();
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  // Find matches inside ProseMirror text nodes
  const searchMatches = useMemo(() => {
    if (!editor || !searchQuery.trim()) return [];
    const q = searchQuery.trim().toLowerCase();
    const hits: Array<{ from: number; to: number }> = [];
    editor.state.doc.descendants((node, pos) => {
      if (!node.isText || !node.text) return;
      const lower = node.text.toLowerCase();
      let idx = lower.indexOf(q);
      while (idx !== -1) {
        hits.push({ from: pos + idx, to: pos + idx + q.length });
        idx = lower.indexOf(q, idx + Math.max(1, q.length));
      }
    });
    return hits;
  }, [editor, searchQuery, model.html]);

  const jumpToMatch = (idx: number) => {
    if (!editor || searchMatches.length === 0) return;
    const hit = searchMatches[idx];
    if (!hit) return;
    editor.chain().focus().setTextSelection({ from: hit.from, to: hit.to }).scrollIntoView().run();
  };

  const replaceCurrent = (replacement: string) => {
    if (!editor || searchMatches.length === 0) return;
    const hit = searchMatches[activeMatchIdx] ?? searchMatches[0];
    if (!hit) return;
    editor
      .chain()
      .focus()
      .insertContentAt({ from: hit.from, to: hit.to }, replacement)
      .run();
  };

  const replaceAll = (replacement: string) => {
    if (!editor || searchMatches.length === 0) return;
    const tr = editor.state.tr;
    for (let i = searchMatches.length - 1; i >= 0; i--) {
      tr.insertText(replacement, searchMatches[i].from, searchMatches[i].to);
    }
    editor.view.dispatch(tr);
  };

  const plainText = editor ? editor.getText() : '';
  const docStats = useMemo(() => {
    const trimmed = plainText.trim();
    const words = trimmed ? trimmed.split(/\s+/).length : 0;
    const charsWithSpaces = plainText.length;
    const charsNoSpaces = plainText.replace(/\s+/g, '').length;
    const readingMins = Math.max(1, Math.ceil(Math.max(words, charsNoSpaces / 2.5) / 220));
    const estPages = Math.max(1, Math.ceil(charsWithSpaces / 1800));
    return { words, charsWithSpaces, charsNoSpaces, readingMins, estPages };
  }, [plainText]);

  const openLinkPopover = () => {
    if (!editor) return;
    const prevHref = (editor.getAttributes('link').href as string | undefined) ?? '';
    setLinkDraft(prevHref);
    setLinkPopoverOpen((open) => !open);
  };

  const applyLink = () => {
    if (!editor) return;
    const href = normalizeHref(linkDraft);
    if (!href) {
      editor.chain().focus().unsetMark('link').run();
      setLinkPopoverOpen(false);
      return;
    }
    if (editor.state.selection.empty && !editor.isActive('link')) {
      const safeHref = href.replace(/"/g, '&quot;');
      const safeLabel = href.replace(/</g, '&lt;').replace(/>/g, '&gt;');
      editor
        .chain()
        .focus()
        .insertContent(`<a href="${safeHref}" target="_blank" rel="noopener noreferrer">${safeLabel}</a>`)
        .run();
    } else {
      editor
        .chain()
        .focus()
        .extendMarkRange('link')
        .setMark('link', { href, target: '_blank', rel: 'noopener noreferrer' })
        .run();
    }
    setLinkPopoverOpen(false);
  };

  const hangulMatches = useMemo(() => {
    if (!isHangulLayoutActive || !searchQuery.trim()) return [];
    const q = searchQuery.trim().toLowerCase();
    const hits: Array<{ pageIndex: number }> = [];
    hangulPageTexts.forEach((txt, pageIndex) => {
      const lower = txt.toLowerCase();
      let idx = lower.indexOf(q);
      while (idx !== -1) {
        hits.push({ pageIndex });
        idx = lower.indexOf(q, idx + Math.max(1, q.length));
      }
    });
    return hits;
  }, [isHangulLayoutActive, searchQuery, hangulPageTexts]);

  const activeHangulMatchPageIndex = useMemo(() => {
    if (!isHangulLayoutActive || !findOpen || hangulMatches.length === 0) return null;
    const clampedIdx = Math.min(activeMatchIdx, hangulMatches.length - 1);
    return hangulMatches[clampedIdx]?.pageIndex ?? null;
  }, [isHangulLayoutActive, findOpen, hangulMatches, activeMatchIdx]);

  if (!editor) return null;

  const isInTable = editor.isActive('table');
  const activeFontSize = (editor.getAttributes('textStyle').fontSize as string | undefined) ?? '';
  const activeLineHeight =
    (editor.getAttributes('heading').lineHeight as string | undefined) ??
    (editor.getAttributes('paragraph').lineHeight as string | undefined) ??
    '';
  const totalMatchCount = isHangulLayoutActive ? hangulMatches.length : searchMatches.length;
  const modePrefix = isHangul ? 'hangul' : 'docx';

  const outlineItems = (() => {
    const items: Array<{ pos: number; level: number; text: string }> = [];
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === 'heading') {
        const text = node.textContent.trim();
        if (text) {
          items.push({ pos, level: Number(node.attrs.level ?? 1), text });
        }
      }
    });
    return items;
  })();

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
        matchCount={totalMatchCount}
        activeMatchIndex={totalMatchCount > 0 ? Math.min(activeMatchIdx, totalMatchCount - 1) : 0}
        onPrev={() => {
          if (totalMatchCount === 0) return;
          const next = (activeMatchIdx - 1 + totalMatchCount) % totalMatchCount;
          setActiveMatchIdx(next);
          if (!isLayoutActive) jumpToMatch(next);
        }}
        onNext={() => {
          if (totalMatchCount === 0) return;
          const next = (activeMatchIdx + 1) % totalMatchCount;
          setActiveMatchIdx(next);
          if (!isLayoutActive) jumpToMatch(next);
        }}
        supportsReplace={!isLayoutActive}
        onReplace={replaceCurrent}
        onReplaceAll={replaceAll}
      />
      {/* Formatting Ribbon */}
      <div onMouseDown={(event) => { if (isLayoutActive && (event.target as HTMLElement).closest('button')) event.preventDefault(); }} className="editor-subbar rich-tools flex items-center gap-1 px-2.5 py-1.5 border-b border-[var(--border)] bg-[var(--surface)] overflow-x-auto shrink-0">
        {canFill && (
          <button type="button" data-testid="form-mode" aria-pressed={!!model.formMode}
            className={`toolbar-btn shrink-0 ${model.formMode ? 'active' : ''}`}
            disabled={!model.formMode && (!!model.native?.unsupported || !!dirty)}
            title={dirty && !model.formMode ? t('저장 후 양식 작성을 시작하세요.', 'Save before filling the form.') : t('표의 칸만 수정하고 배치 보존 확인', 'Edit table cells only and check layout preservation')}
            onClick={() => {
              setHfOpen(false); setLinkPopoverOpen(false); onFindOpenChange(false);
              setViewMode('layout'); onFormModeChange(!model.formMode);
            }}>
            <FileText className="w-4 h-4" />
            {model.formMode ? t('양식 작성 종료', 'Finish form') : t('양식 작성', 'Fill form')}
          </button>
        )}
        {!isLayoutActive && (isHangul || canViewDocxLayout) && Boolean(model.originalBytes) && (
          <>
            <button
              type="button"
              aria-pressed={false}
              data-testid={`${modePrefix}-mode-layout`}
              onClick={() => {
                onFindOpenChange(false);
                setSearchQuery('');
                setLinkPopoverOpen(false);
                setViewMode('layout');
              }}
              className="toolbar-btn"
              title={t('원본 양식으로 돌아가기', 'Return to original layout')}
            >
              <Eye className="w-3.5 h-3.5" />
              <span>{t('← 원본 양식', '← Original layout')}</span>
            </button>
            <div className="toolbar-divider" />
          </>
        )}

        <button
          type="button"
          onClick={() => editor.chain().focus().undo().run()}
          disabled={!editor.can().undo()}
          className="toolbar-icon-btn disabled:opacity-35"
          title={t('실행 취소', 'Undo')}
          aria-label={t('실행 취소', 'Undo')}
        >
          <Undo2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().redo().run()}
          disabled={!editor.can().redo()}
          className="toolbar-icon-btn disabled:opacity-35"
          title={t('다시 실행', 'Redo')}
          aria-label={t('다시 실행', 'Redo')}
        >
          <Redo2 className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        <fieldset disabled={model.formMode} className={model.formMode ? 'hidden' : 'contents'}>
        <select
          aria-label={t('문단 스타일', 'Paragraph style')}
          value={
            editor.isActive('heading', { level: 1 })
              ? 'h1'
              : editor.isActive('heading', { level: 2 })
                ? 'h2'
                : editor.isActive('heading', { level: 3 })
                  ? 'h3'
                  : 'p'
          }
          onChange={(e) => {
            const v = e.target.value;
            if (v === 'p') editor.chain().focus().setParagraph().run();
            else if (v === 'h1') editor.chain().focus().toggleHeading({ level: 1 }).run();
            else if (v === 'h2') editor.chain().focus().toggleHeading({ level: 2 }).run();
            else if (v === 'h3') editor.chain().focus().toggleHeading({ level: 3 }).run();
          }}
          className="h-7 px-2 text-xs rounded-md border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)]"
        >
          <option value="p">{t('본문', 'Body')}</option>
          <option value="h1">{t('제목 1', 'Heading 1')}</option>
          <option value="h2">{t('제목 2', 'Heading 2')}</option>
          <option value="h3">{t('제목 3', 'Heading 3')}</option>
        </select>

        </fieldset>
        <select
          aria-label={t('글꼴 크기', 'Font size')}
          value={activeFontSize}
          onChange={(e) => {
            const v = e.target.value;
            if (!v) {
              editor.chain().focus().setMark('textStyle', { fontSize: null }).removeEmptyTextStyle().run();
            } else {
              editor.chain().focus().setMark('textStyle', { fontSize: v }).run();
            }
          }}
          className="h-7 px-1.5 text-xs rounded-md border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)]"
          title={t('글꼴 크기', 'Font size')}
        >
          <option value="">{t('크기', 'Size')}</option>
          <option value="12px">12px</option>
          <option value="14px">14px</option>
          <option value="16px">16px</option>
          <option value="18px">18px</option>
          <option value="24px">24px</option>
          <option value="32px">32px</option>
        </select>

        <select
          aria-label={t('줄 간격', 'Line spacing')}
          disabled={model.formMode}
          value={activeLineHeight}
          onChange={(e) => {
            const v = e.target.value || null;
            if (editor.isActive('heading')) {
              editor.chain().focus().updateAttributes('heading', { lineHeight: v }).run();
            } else {
              editor.chain().focus().updateAttributes('paragraph', { lineHeight: v }).run();
            }
          }}
          className="h-7 px-1.5 text-xs rounded-md border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)]"
          title={t('줄 간격', 'Line spacing')}
        >
          <option value="">{t('줄간격', 'Spacing')}</option>
          <option value="1.2">1.2</option>
          <option value="1.5">1.5</option>
          <option value="1.75">1.75</option>
          <option value="2.0">2.0</option>
        </select>

        <div className="toolbar-divider" />

        <button
          type="button"
          onClick={() => editor.chain().focus().toggleBold().run()}
          className={`toolbar-icon-btn ${editor.isActive('bold') ? 'active' : ''}`}
          title={t('굵게', 'Bold')}
          aria-label={t('굵게', 'Bold')}
        >
          <Bold className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleItalic().run()}
          className={`toolbar-icon-btn ${editor.isActive('italic') ? 'active' : ''}`}
          title={t('기울임', 'Italic')}
          aria-label={t('기울임', 'Italic')}
        >
          <Italic className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleUnderline().run()}
          className={`toolbar-icon-btn ${editor.isActive('underline') ? 'active' : ''}`}
          title={t('밑줄', 'Underline')}
          aria-label={t('밑줄', 'Underline')}
        >
          <UnderlineIcon className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleStrike().run()}
          className={`toolbar-icon-btn ${editor.isActive('strike') ? 'active' : ''}`}
          title={t('취소선', 'Strikethrough')}
          aria-label={t('취소선', 'Strikethrough')}
        >
          <Strikethrough className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleHighlight().run()}
          className={`toolbar-icon-btn ${editor.isActive('highlight') ? 'active' : ''}`}
          title={t('형광펜', 'Highlight')}
          aria-label={t('형광펜', 'Highlight')}
        >
          <Highlighter className="w-4 h-4" />
        </button>

        <div className="flex items-center gap-1 px-1">
          {TEXT_COLORS.map((c) => (
            <button
              key={c}
              type="button"
              onClick={() => editor.chain().focus().setColor(c).run()}
              className="w-4 h-4 rounded-full border border-black/15 shrink-0 hover:scale-110 transition-transform"
              style={{ backgroundColor: c }}
              title={t(`글자색 ${c}`, `Text color ${c}`)}
              aria-label={t(`글자색 ${c}`, `Text color ${c}`)}
            />
          ))}
        </div>

        <div className="toolbar-divider" />

        <fieldset disabled={model.formMode} className={model.formMode ? 'hidden' : 'contents'}>
        <button
          type="button"
          onClick={() => editor.chain().focus().setTextAlign('left').run()}
          className={`toolbar-icon-btn ${editor.isActive({ textAlign: 'left' }) ? 'active' : ''}`}
          title={t('왼쪽 정렬', 'Align left')}
          aria-label={t('왼쪽 정렬', 'Align left')}
        >
          <AlignLeft className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().setTextAlign('center').run()}
          className={`toolbar-icon-btn ${editor.isActive({ textAlign: 'center' }) ? 'active' : ''}`}
          title={t('가운데 정렬', 'Center')}
          aria-label={t('가운데 정렬', 'Center')}
        >
          <AlignCenter className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().setTextAlign('right').run()}
          className={`toolbar-icon-btn ${editor.isActive({ textAlign: 'right' }) ? 'active' : ''}`}
          title={t('오른쪽 정렬', 'Align right')}
          aria-label={t('오른쪽 정렬', 'Align right')}
        >
          <AlignRight className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        <button
          type="button"
          onClick={() => editor.chain().focus().toggleBulletList().run()}
          className={`toolbar-icon-btn ${editor.isActive('bulletList') ? 'active' : ''}`}
          title={t('글머리 기호', 'Bulleted list')}
          aria-label={t('글머리 기호', 'Bulleted list')}
        >
          <List className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleOrderedList().run()}
          className={`toolbar-icon-btn ${editor.isActive('orderedList') ? 'active' : ''}`}
          title={t('번호 매기기', 'Numbered list')}
          aria-label={t('번호 매기기', 'Numbered list')}
        >
          <ListOrdered className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleBlockquote().run()}
          className={`toolbar-icon-btn ${editor.isActive('blockquote') ? 'active' : ''}`}
          title={t('인용구', 'Quote')}
          aria-label={t('인용구', 'Quote')}
        >
          <Quote className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleCodeBlock().run()}
          className={`toolbar-icon-btn ${editor.isActive('codeBlock') ? 'active' : ''}`}
          title={t('코드 블록', 'Code block')}
          aria-label={t('코드 블록', 'Code block')}
        >
          <Code2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().setHorizontalRule().run()}
          className="toolbar-icon-btn"
          title={t('구분선 삽입', 'Insert divider')}
          aria-label={t('구분선 삽입', 'Insert divider')}
        >
          <Minus className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        <button
          type="button"
          onClick={() =>
            editor.chain().focus().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run()
          }
          className="toolbar-btn"
          title={t('표 삽입', 'Insert table')}
        >
          <TableIcon className="w-3.5 h-3.5" />
          <span className="hidden md:inline">{t('표', 'Table')}</span>
        </button>

        {isInTable && (
          <div className="flex items-center gap-1 pl-1">
            <button
              type="button"
              onClick={() => editor.chain().focus().addRowAfter().run()}
              className="toolbar-btn text-[11px]"
            >
              <Plus className="w-3 h-3" /> {t('행', 'Row')}
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().deleteRow().run()}
              className="toolbar-btn text-[11px] text-rose-600"
              title={t('현재 행 삭제', 'Delete current row')}
            >
              {t('-행', '−Row')}
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().addColumnAfter().run()}
              className="toolbar-btn text-[11px]"
            >
              <Plus className="w-3 h-3" /> {t('열', 'Col')}
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().deleteColumn().run()}
              className="toolbar-btn text-[11px] text-rose-600"
              title={t('현재 열 삭제', 'Delete current column')}
            >
              {t('-열', '−Col')}
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().mergeCells().run()}
              disabled={!editor.can().mergeCells()}
              className="toolbar-btn text-[11px] disabled:opacity-40"
              title={t('선택 셀 병합', 'Merge selected cells')}
            >
              <Combine className="w-3 h-3" /> {t('병합', 'Merge')}
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().splitCell().run()}
              disabled={!editor.can().splitCell()}
              className="toolbar-btn text-[11px] disabled:opacity-40"
              title={t('셀 분할', 'Split cell')}
            >
              <SplitSquareHorizontal className="w-3 h-3" /> {t('분할', 'Split')}
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().deleteTable().run()}
              className="toolbar-btn text-rose-600 text-[11px]"
            >
              <Trash2 className="w-3 h-3" /> {t('표 삭제', 'Delete table')}
            </button>
          </div>
        )}

        <button
          type="button"
          onClick={() => imageInputRef.current?.click()}
          className="toolbar-btn"
          title={t('이미지 삽입', 'Insert image')}
        >
          <ImagePlus className="w-3.5 h-3.5" />
          <span className="hidden md:inline">{t('이미지', 'Image')}</span>
        </button>
        <input
          ref={imageInputRef}
          type="file"
          accept="image/png,image/jpeg,image/gif,image/webp"
          className="hidden"
          onChange={handleImagePicked}
        />

        {editor.isActive('image') && (
          <div
            data-testid="rich-image-resize-group"
            className="inline-flex items-center gap-0.5 border border-[var(--border)] rounded px-1 py-0.5 bg-[var(--surface-subtle)]"
          >
            {(['25%', '50%', '75%', '100%'] as const).map((pct) => (
              <button
                key={pct}
                type="button"
                onClick={() =>
                  editor.chain().focus().updateAttributes('image', { width: pct }).run()
                }
                className={`px-1.5 py-0.5 rounded text-[11px] tabular-nums ${
                  (editor.getAttributes('image').width ?? '100%') === pct
                    ? 'bg-[var(--accent)] text-white'
                    : 'hover:bg-[var(--surface-hover)] text-[var(--text-secondary)]'
                }`}
              >
                {pct}
              </button>
            ))}
          </div>
        )}

        <button
          type="button"
          data-testid="rich-link-btn"
          onClick={openLinkPopover}
          className={`toolbar-btn ${editor.isActive('link') || linkPopoverOpen ? 'is-active' : ''}`}
          title={t('하이퍼링크 삽입/편집', 'Insert or edit hyperlink')}
        >
          <Link2 className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">{t('링크', 'Link')}</span>
        </button>
        {editor.isActive('link') && (
          <button
            type="button"
            data-testid="rich-unlink-btn"
            onClick={() => {
              editor.chain().focus().unsetMark('link').run();
              setLinkPopoverOpen(false);
            }}
            className="toolbar-btn"
            title={t('링크 제거', 'Remove link')}
          >
            <Unlink className="w-3.5 h-3.5" />
          </button>
        )}

        {!isLayoutActive && (
          <button
            type="button"
            data-testid="rich-pageview-toggle"
            onClick={() => setPageView((v) => !v)}
            className={`toolbar-btn ${pageView ? 'is-active' : ''}`}
            title={t('A4 페이지 구분 보기 전환', 'Toggle A4 page breaks')}
          >
            <FileText className="w-3.5 h-3.5" />
            <span className="hidden xl:inline">{t('페이지 뷰', 'Page view')}</span>
          </button>
        )}

        </fieldset>
        <div className="flex-1" />

        <div className="flex items-center gap-1.5 shrink-0">
          {isLayoutActive && !model.formMode && (
            <button
              type="button"
              data-testid="rich-hf-toggle"
              onClick={() => setHfOpen((v) => !v)}
              className={`toolbar-btn ${hfOpen ? 'active' : ''}`}
              title={t('머리글·바닥글 편집', 'Edit header and footer')}
            >
              <PanelTop className="w-3.5 h-3.5" />
              <span className="hidden lg:inline">{t('머리글·바닥글', 'Header & footer')}</span>
            </button>
          )}
          <button
            type="button"
            data-testid="rich-outline-toggle"
            onClick={() => setOutlineOpen((v) => !v)}
            className={`toolbar-btn ${outlineOpen ? 'active' : ''}`}
            title={t('문서 목차(아웃라인)', 'Document outline')}
          >
            <ListTree className="w-3.5 h-3.5" />
            <span className="hidden lg:inline">{t('목차', 'Outline')}</span>
          </button>
          {!model.formMode && model.native && hasSmartFields && (
            <SmartFields editor={editor} native={model.native} select={() => {}} compact />
          )}
          <button
            type="button"
            onClick={() => onFindOpenChange(!findOpen)}
            className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
            title={isDocxLayoutActive ? t('텍스트 편집에서 찾기 (Cmd/Ctrl+F)', 'Find in text editor (Cmd/Ctrl+F)') : t('찾기/바꾸기 (Cmd/Ctrl+F)', 'Find and replace (Cmd/Ctrl+F)')}
            aria-label={t('찾기', 'Find')}
          >
            <Search className="w-4 h-4" />
          </button>
          {format !== 'docx' && (
            <button
              type="button"
              onClick={() => onExportFormat('docx')}
              className="toolbar-btn text-[11px]"
              title={t('DOCX로 내보내기', 'Export as DOCX')}
            >
              <Download className="w-3.5 h-3.5" />
              <span>{t('DOCX 변환', 'Convert to DOCX')}</span>
            </button>
          )}
          {format !== 'hwpx' && (
            <button
              type="button"
              onClick={() => onExportFormat('hwpx')}
              className="toolbar-btn text-[11px]"
              title={t('HWPX로 내보내기', 'Export as HWPX')}
            >
              <Download className="w-3.5 h-3.5" />
              <span>{t('HWPX 변환', 'Convert to HWPX')}</span>
            </button>
          )}
        </div>
      </div>

      {model.formMode && model.native && <FormFields editor={editor} native={model.native} />}
      {hfOpen && isLayoutActive && !model.formMode && (
        <div
          data-testid="rich-hf-popover"
          className="flex flex-wrap items-center gap-2 px-3 py-1.5 bg-[var(--surface)] border-b border-[var(--border)] text-xs shrink-0"
        >
          <PanelTop className="w-3.5 h-3.5 text-[var(--text-secondary)] shrink-0" />
          <input
            type="text"
            disabled={fixed} value={model.headerText ?? ''}
            onChange={(e) => onChange({ ...model, headerText: e.target.value || undefined })}
            placeholder={t('머리글 입력…', 'Enter header…')}
            aria-label={t('문서 머리글', 'Document header')}
            className="flex-1 min-w-[160px] px-2 py-1 rounded border border-[var(--border)] bg-[var(--paper)] text-[var(--text)] outline-none focus:border-[var(--accent)]"
          />
          <input
            type="text"
            disabled={fixed} value={model.footerText ?? ''}
            onChange={(e) => onChange({ ...model, footerText: e.target.value || undefined })}
            placeholder={t('바닥글 입력…', 'Enter footer…')}
            aria-label={t('문서 바닥글', 'Document footer')}
            className="flex-1 min-w-[160px] px-2 py-1 rounded border border-[var(--border)] bg-[var(--paper)] text-[var(--text)] outline-none focus:border-[var(--accent)]"
          />
          <button
            type="button"
            onClick={() => setHfOpen(false)}
            className="px-2 py-1 rounded border border-[var(--border)] hover:bg-[var(--surface-hover)]"
          >
            {t('닫기', 'Close')}
          </button>
        </div>
      )}

      {linkPopoverOpen && (
        <form
          data-testid="rich-link-popover"
          onSubmit={(e) => {
            e.preventDefault();
            applyLink();
          }}
          className="flex flex-wrap items-center gap-2 px-3 py-1.5 bg-[var(--surface)] border-b border-[var(--border)] text-xs"
        >
          <Link2 className="w-3.5 h-3.5 text-[var(--text-secondary)] shrink-0" />
          <input
            type="text"
            value={linkDraft}
            onChange={(e) => setLinkDraft(e.target.value)}
            placeholder="https://example.com"
            aria-label={t('링크 URL', 'Link URL')}
            autoFocus
            className="flex-1 min-w-[200px] max-w-md px-2 py-1 rounded border border-[var(--border)] bg-[var(--paper)] text-[var(--text)] outline-none focus:border-[var(--accent)]"
          />
          <button
            type="submit"
            className="px-2.5 py-1 rounded bg-[var(--accent)] text-white font-medium hover:opacity-90"
          >
            {t('적용', 'Apply')}
          </button>
          {editor.isActive('link') && (
            <button
              type="button"
              onClick={() => {
                editor.chain().focus().unsetMark('link').run();
                setLinkPopoverOpen(false);
              }}
              className="px-2 py-1 rounded border border-[var(--border)] hover:bg-[var(--surface-hover)]"
            >
              {t('제거', 'Remove')}
            </button>
          )}
          <button
            type="button"
            onClick={() => setLinkPopoverOpen(false)}
            className="px-2 py-1 rounded border border-[var(--border)] hover:bg-[var(--surface-hover)]"
          >
            {t('취소', 'Cancel')}
          </button>
        </form>
      )}

      {model.native?.unsupported && (
        <div role="alert" className="flex items-center gap-2 px-4 py-2 text-xs text-amber-800 bg-amber-50">
          <AlertTriangle className="w-4 h-4" />
          {model.native.unsupported} {t('원본 저장이 제한됩니다. 실행 취소하거나 변환 사본으로 저장하세요.', 'Cannot save to the original. Undo the change or save a converted copy.')}
        </div>
      )}
      {/* Format notice banner (e.g. legacy .hwp) */}
      {model.warnings.length > 0 && (
        <div className="flex items-center gap-2 px-4 py-2 text-xs bg-sky-50 dark:bg-sky-950/40 text-sky-900 dark:text-sky-200 border-b border-sky-200 dark:border-sky-800 shrink-0">
          <Info className="w-4 h-4 shrink-0 text-sky-600" />
          <span>{model.warnings.join(' · ')}</span>
        </div>
      )}

      {blocked && <div role="alert" className="px-3 py-2 text-xs text-rose-700">
        {blocked} {model.formMode?t('양식 작성을 종료하면 다른 문단을 편집할 수 있습니다.', 'Finish filling the form to edit other paragraphs.'):t('구조를 변경하려면 원본 고정을 해제하세요.', 'Unlock the original layout to change the structure.')}
        <button type="button" className="ml-2 underline" onClick={()=>setBlocked('')}>{t('닫기', 'Close')}</button>
      </div>}
      {previewError && (isLayoutActive || fixed) && <div role="alert" className="px-3 py-2 text-xs text-rose-700 dark:text-rose-300 max-h-[30dvh] overflow-auto break-words">
        {previewError}
      </div>}
      {/* Main Body: Outline Sidebar + Original Layout View / Fallback Paper */}
      <div className="flex-1 min-h-0 flex overflow-hidden bg-[var(--canvas)]">
        {outlineOpen && (
          <aside
            data-testid="rich-outline-panel"
            aria-label={t('문서 목차', 'Document outline')}
            className="w-56 border-r border-[var(--border)] bg-[var(--surface)] p-3 overflow-y-auto shrink-0"
          >
            <div className="text-[11px] font-semibold uppercase tracking-wider text-[var(--text-secondary)] mb-2">
              {t('문서 목차 (', 'Document outline (')}{outlineItems.length})
            </div>
            {outlineItems.length === 0 ? (
              <p className="text-xs text-[var(--text-secondary)]">
                {t('제목(H1~H3)을 추가하면 목차가 표시됩니다.', 'Add headings (H1–H3) to show the outline.')}
              </p>
            ) : (
              <nav className="space-y-0.5">
                {outlineItems.map((item, idx) => (
                  <button
                    key={`${item.pos}-${idx}`}
                    type="button"
                    onClick={() =>
                      editor.chain().focus().setTextSelection(item.pos + 1).scrollIntoView().run()
                    }
                    style={{ paddingLeft: `${(item.level - 1) * 10 + 8}px` }}
                    className="w-full text-left py-1.5 pr-2 rounded text-xs text-[var(--text-primary)] hover:bg-[var(--surface-muted)] truncate"
                    title={item.text}
                  >
                    {item.text}
                  </button>
                ))}
              </nav>
            )}
          </aside>
        )}

        {isLayoutActive && previewError && <div className="m-auto max-h-full overflow-auto p-4 text-sm">
          <p>{t('다른 문단에 입력되지 않도록 원본 편집을 일시 중지했습니다.', 'Original layout editing is paused to prevent typing in the wrong paragraph.')}</p>
          <div className="flex flex-wrap gap-3 mt-3">
            <button className="toolbar-btn min-h-12" onClick={() => {
              setPendingDraft(true);
              setPreviewError('');
              setPreviewAttempt(value => value + 1);
            }}>{t('양식 다시 불러오기', 'Retry layout')}</button>
            <button className="toolbar-btn min-h-12" onClick={() => setViewMode('edit')}>
              {t('본문 보기', 'Show text')}
            </button>
          </div>
        </div>}
        {isLayoutActive && waitingForLayout && <LayoutViewLoading />}
        {isDocxLayoutActive && canShowLayout && model.originalBytes && (
          <OfficeLayoutView key={docId} docId={docId} resumeEnabled={resumeEnabled} format="docx" bytes={editedPreviewBytes ?? model.originalBytes} editor={editor} native={model.native} formMode={model.formMode} ignoredTexts={ignoredLayoutTexts}
            dirty={Boolean(dirty)} onSwitchToEdit={() => setViewMode('edit')} />
        )}

        {isHangulLayoutActive && canShowLayout && (editedPreviewBytes || model.originalBytes) && (
          <HangulLayoutView
            docId={docId}
            resumeEnabled={resumeEnabled}
            bytes={(editedPreviewBytes ?? model.originalBytes)!}
            format={format === 'hwp' ? 'hwp' : 'hwpx'}
            editor={editor} native={model.native} formMode={model.formMode} ignoredTexts={ignoredLayoutTexts}
            isEditedPreview={Boolean(dirty)}
            activeMatchPageIndex={activeHangulMatchPageIndex}
            onPagesTextReady={setHangulPageTexts}
            onSwitchToEdit={() => setViewMode('edit')}
          />
        )}

        {/* Fallback Paper Canvas (always mounted in hidden mode when in layout view to host TipTap editor) */}
        <div
          className={
            isLayoutActive
              ? 'hidden'
              : 'flex-1 min-h-0 overflow-auto px-3 py-4 sm:px-8 sm:py-8'
          }
        >
        <div
          className={`doc-paper mx-auto max-w-[816px] min-h-[1000px] rounded-md border border-[var(--border)] bg-[var(--paper)] px-6 py-6 sm:px-16 sm:py-10 shadow-xs flex flex-col${pageView ? ' rich-page-view' : ''}`}
        >
          {/* Page Header */}
          <div className="pb-3 mb-5 border-b border-dashed border-[var(--border)]">
            <input
              type="text"
              disabled={fixed} value={model.headerText ?? ''}
              onChange={(e) =>
                onChange({ ...model, headerText: e.target.value || undefined })
              }
              placeholder={t('머리글 입력…', 'Enter header…')}
              aria-label={t('문서 머리글', 'Document header')}
              className="w-full text-right text-xs text-[var(--text-secondary)] bg-transparent outline-none placeholder:opacity-50"
            />
          </div>

          <div className="flex-1">
            <EditorContent editor={editor} className="rich-editor-content" />
          </div>

          {/* Page Footer */}
          <div className="pt-3 mt-8 border-t border-dashed border-[var(--border)]">
            <input
              type="text"
              disabled={fixed} value={model.footerText ?? ''}
              onChange={(e) =>
                onChange({ ...model, footerText: e.target.value || undefined })
              }
              placeholder={t('바닥글 입력…', 'Enter footer…')}
              aria-label={t('문서 바닥글', 'Document footer')}
              className="w-full text-center text-xs text-[var(--text-secondary)] bg-transparent outline-none placeholder:opacity-50"
            />
          </div>
        </div>
        </div>
      </div>

      <div
        data-testid="rich-status-bar"
        className="shrink-0 border-t border-[var(--border)] bg-[var(--surface)] px-3 py-1 flex flex-wrap items-center justify-between gap-2 text-[11px] text-[var(--text-secondary)] tabular-nums"
      >
        {resumeCaret && editor?.isEditable && <button type="button" className="toolbar-btn font-medium" onClick={() => {
          setResumeCaret(false);
          if (isLayoutActive) {
            const event = new CustomEvent('opendocs:activate-caret', { detail: editor, cancelable: true });
            if (!window.dispatchEvent(event)) return;
            flushSync(() => setViewMode('edit'));
          }
          editor.commands.focus(undefined, { scrollIntoView: true });
        }}>{t('마지막 위치에서 입력', 'Resume typing')}</button>}
        <span>
          {format.toUpperCase()} {t('편집기 ·', 'Editor ·')} {docStats.words.toLocaleString()}{t('단어 ·', ' words ·')}{' '}
          {docStats.charsWithSpaces.toLocaleString()}{t('자 (공백 포함) ·', ' characters with spaces ·')}{' '}
          {docStats.charsNoSpaces.toLocaleString()}{t('자 (공백 제외)', ' characters without spaces')}
        </span>
        <div className="flex items-center gap-2">
          {canSaveInPlace && (
            <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-emerald-50 dark:bg-emerald-950/50 text-emerald-700 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-800 text-[10px] font-medium">
              {fixed && dirty ? (fitNote ? fitNote+t(' · 배치 검사 통과', ' · Layout check passed') : t('배치 검사 통과', 'Layout check passed')) : format==='hwp' ? t('HWP 직접 편집', 'Direct HWP editing') : t('원본 XML 편집', 'Original XML editing')}
            </span>
          )}
          <span>
            {t('약', 'About')} {docStats.readingMins}{t('분 읽기 · 예상', ' min read · approx.')} {docStats.estPages}{t('쪽 ·', ' pages ·')}{' '}
            {isLayoutActive ? t('원본 양식', 'Original layout') : pageView ? t('A4 페이지 뷰', 'A4 page view') : t('연속 스크롤 뷰', 'Continuous view')}
          </span>
        </div>
      </div>
    </div>
  );
}


/** The preview uses the same verified archive as save. Never rebuild silently. */
export async function serializeLiveLayout(model: RichDocumentModel, baseline?: RichDocumentModel): Promise<Uint8Array> {
  const result = await prepareOriginal(model, model.originalBaseline ?? baseline);
  if (!result) throw Error(t('원본에 적용할 수 없는 편집입니다. 변환 사본으로 저장하세요.', 'Cannot apply this edit to the original. Save a converted copy.'));
  return result.bytes;
}
