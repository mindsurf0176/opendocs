import { useEffect, useMemo, useRef, useState } from 'react';
import { useEditor, EditorContent, Extension, Mark, mergeAttributes } from '@tiptap/react';
import { UnifiedDocEditorBridge } from '../engine/adapters/UnifiedDocEditorBridge';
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
  Edit3,
} from 'lucide-react';
import type { DocumentFormat, RichDocumentModel } from '../types/document';
import { serializeHwpx } from '../formats/hwpx';
import { serializeDocx } from '../formats/docx';
import { patchDocxInPlace, patchHwpxInPlace } from '../formats/inPlaceXml';
import { HangulLayoutView } from '../components/HangulLayoutView';
import { OfficeLayoutView } from '../components/OfficeLayoutView';
import { FindBar } from '../components/FindBar';

interface RichDocEditorProps {
  docId: string;
  format: DocumentFormat;
  model: RichDocumentModel;
  dirty?: boolean;
  protectOriginal?: boolean;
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
  format,
  model,
  dirty,
  protectOriginal,
  onChange,
  onExportFormat,
  findOpen,
  onFindOpenChange,
}: RichDocEditorProps) {
  const imageInputRef = useRef<HTMLInputElement>(null);
  const lastDocIdRef = useRef(docId);
  const isHangul = format === 'hwpx' || format === 'hwp';
  const canViewDocxLayout = format === 'docx' && model.originalFormat === 'docx' && Boolean(model.originalBytes);
  const prevViewDocIdRef = useRef(docId);
  const [viewMode, setViewMode] = useState<'layout' | 'edit' | 'canvas'>(() =>
    isHangul && Boolean(model.originalBytes) ? 'layout' : 'edit',
  );
  const [editedPreviewBytes, setEditedPreviewBytes] = useState<Uint8Array | null>(null);
  const previewBaseline = useRef({ docId, model });
  const [previewError, setPreviewError] = useState('');
  const [hangulPageTexts, setHangulPageTexts] = useState<string[]>([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);
  const [outlineOpen, setOutlineOpen] = useState(false);
  const [pageView, setPageView] = useState(false);
  const [linkPopoverOpen, setLinkPopoverOpen] = useState(false);
  const [linkDraft, setLinkDraft] = useState('');
  const isHangulLayoutActive = isHangul && viewMode === 'layout';
  const isDocxLayoutActive = canViewDocxLayout && viewMode === 'layout' && !findOpen;
  const isCanvasActive = viewMode === 'canvas';
  const isLayoutActive = isHangulLayoutActive || isDocxLayoutActive;
  const ignoredLayoutTexts = useMemo(() => [model.headerText ?? '', model.footerText ?? ''], [model.headerText, model.footerText]);

  const latestModelRef = useRef(model);
  latestModelRef.current = model;
  const onChangeRef = useRef(onChange);
  onChangeRef.current = onChange;

  const editor = useEditor({
    extensions: [
      StarterKit,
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
      Placeholder.configure({ placeholder: '문서 내용을 입력하세요…' }),
    ],
    content: model.html,
    onUpdate: ({ editor: ed }) => {
      onChangeRef.current({
        ...latestModelRef.current,
        html: ed.getHTML(),
      });
    },
  });

  useEffect(() => {
    if (prevViewDocIdRef.current !== docId) {
      prevViewDocIdRef.current = docId;
      setViewMode(isHangul && Boolean(model.originalBytes) ? 'layout' : 'edit');
      setEditedPreviewBytes(null);
      setHangulPageTexts([]);
    }
  }, [docId, isHangul, model.originalBytes]);

  useEffect(() => {
    if ((canViewDocxLayout || isCanvasActive) && findOpen) setViewMode('edit');
  }, [canViewDocxLayout, isCanvasActive, findOpen]);

  useEffect(() => {
    if (previewBaseline.current.docId !== docId) previewBaseline.current = { docId, model };
    if (!isLayoutActive) return;
    if (!dirty && model.originalBytes) {
      // Compare edits against the editor's normalized HTML, while patching the untouched source ZIP.
      previewBaseline.current = { docId, model: { ...model, html: editor?.getHTML() ?? model.html } };
      setEditedPreviewBytes(null);
      return;
    }
    let cancelled = false;
    const render = () => {
      void serializeLiveLayout(model, previewBaseline.current.model).then((bytes) => {
        if (cancelled) return;
        setEditedPreviewBytes(bytes);
        setPreviewError('');
      }).catch((error: unknown) => {
        if (!cancelled) setPreviewError(error instanceof Error ? error.message : '편집 양식 생성 실패');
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
  }, [docId, isLayoutActive, dirty, model, editor]);

  useEffect(() => {
    if (!editor) return;
    if (lastDocIdRef.current !== docId) {
      lastDocIdRef.current = docId;
      editor.commands.setContent(model.html, false);
      return;
    }
    if (model.html !== editor.getHTML()) {
      editor.commands.setContent(model.html, false);
    }
  }, [docId, editor, model.html, viewMode]);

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
      <div onMouseDown={(event) => { if (isLayoutActive && (event.target as HTMLElement).closest('button')) event.preventDefault(); }} className="editor-subbar flex items-center gap-1 px-2.5 py-1.5 border-b border-[var(--border)] bg-[var(--surface)] overflow-x-auto shrink-0">
        {(
          <>
            <div
              role="group"
              aria-label={isHangul ? '한글 보기 모드' : 'DOCX 보기 모드'}
              className="inline-flex items-center p-0.5 rounded-md border border-[var(--border)] bg-[var(--surface-muted)] shrink-0"
            >
              {(isHangul || canViewDocxLayout) && <button
                type="button"
                aria-pressed={isLayoutActive}
                data-testid={`${modePrefix}-mode-layout`}
                onClick={() => {
                  if (canViewDocxLayout) {
                    onFindOpenChange(false);
                    setSearchQuery('');
                    setLinkPopoverOpen(false);
                  }
                  setViewMode('layout');
                }}
                className={`toolbar-seg ${isLayoutActive ? 'active' : ''}`}
              >
                <Eye className="w-3.5 h-3.5" />
                <span>원본 양식</span>
              </button>}
              <button
                type="button"
                aria-pressed={!isLayoutActive && !isCanvasActive}
                data-testid={`${modePrefix}-mode-edit`}
                onClick={() => setViewMode('edit')}
                className={`toolbar-seg ${!isLayoutActive && !isCanvasActive ? 'active' : ''}`}
              >
                <Edit3 className="w-3.5 h-3.5" />
                <span>텍스트 편집</span>
              </button>
              <button type="button" data-testid="rich-mode-canvas" aria-pressed={isCanvasActive}
                onClick={() => { onFindOpenChange(false); setLinkPopoverOpen(false); setViewMode('canvas'); }}
                className={`toolbar-seg ${isCanvasActive ? 'active' : ''}`}>
                <FileText className="w-3.5 h-3.5" /><span>통합 Canvas</span>
              </button>
            </div>
            {!isLayoutActive && <div className="toolbar-divider" />}
          </>
        )}

        {(
          <fieldset disabled={isCanvasActive} className="contents">
        <button
          type="button"
          onClick={() => editor.chain().focus().undo().run()}
          disabled={!editor.can().undo()}
          className="toolbar-icon-btn disabled:opacity-35"
          title="실행 취소"
          aria-label="실행 취소"
        >
          <Undo2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().redo().run()}
          disabled={!editor.can().redo()}
          className="toolbar-icon-btn disabled:opacity-35"
          title="다시 실행"
          aria-label="다시 실행"
        >
          <Redo2 className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        <select
          aria-label="문단 스타일"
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
          <option value="p">본문</option>
          <option value="h1">제목 1</option>
          <option value="h2">제목 2</option>
          <option value="h3">제목 3</option>
        </select>

        <select
          aria-label="글꼴 크기"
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
          title="글꼴 크기"
        >
          <option value="">크기</option>
          <option value="12px">12px</option>
          <option value="14px">14px</option>
          <option value="16px">16px</option>
          <option value="18px">18px</option>
          <option value="24px">24px</option>
          <option value="32px">32px</option>
        </select>

        <select
          aria-label="줄 간격"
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
          title="줄 간격"
        >
          <option value="">줄간격</option>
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
          title="굵게"
          aria-label="굵게"
        >
          <Bold className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleItalic().run()}
          className={`toolbar-icon-btn ${editor.isActive('italic') ? 'active' : ''}`}
          title="기울임"
          aria-label="기울임"
        >
          <Italic className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleUnderline().run()}
          className={`toolbar-icon-btn ${editor.isActive('underline') ? 'active' : ''}`}
          title="밑줄"
          aria-label="밑줄"
        >
          <UnderlineIcon className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleStrike().run()}
          className={`toolbar-icon-btn ${editor.isActive('strike') ? 'active' : ''}`}
          title="취소선"
          aria-label="취소선"
        >
          <Strikethrough className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleHighlight().run()}
          className={`toolbar-icon-btn ${editor.isActive('highlight') ? 'active' : ''}`}
          title="형광펜"
          aria-label="형광펜"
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
              title={`글자색 ${c}`}
              aria-label={`글자색 ${c}`}
            />
          ))}
        </div>

        <div className="toolbar-divider" />

        <button
          type="button"
          onClick={() => editor.chain().focus().setTextAlign('left').run()}
          className={`toolbar-icon-btn ${editor.isActive({ textAlign: 'left' }) ? 'active' : ''}`}
          title="왼쪽 정렬"
          aria-label="왼쪽 정렬"
        >
          <AlignLeft className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().setTextAlign('center').run()}
          className={`toolbar-icon-btn ${editor.isActive({ textAlign: 'center' }) ? 'active' : ''}`}
          title="가운데 정렬"
          aria-label="가운데 정렬"
        >
          <AlignCenter className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().setTextAlign('right').run()}
          className={`toolbar-icon-btn ${editor.isActive({ textAlign: 'right' }) ? 'active' : ''}`}
          title="오른쪽 정렬"
          aria-label="오른쪽 정렬"
        >
          <AlignRight className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        <button
          type="button"
          onClick={() => editor.chain().focus().toggleBulletList().run()}
          className={`toolbar-icon-btn ${editor.isActive('bulletList') ? 'active' : ''}`}
          title="글머리 기호"
          aria-label="글머리 기호"
        >
          <List className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleOrderedList().run()}
          className={`toolbar-icon-btn ${editor.isActive('orderedList') ? 'active' : ''}`}
          title="번호 매기기"
          aria-label="번호 매기기"
        >
          <ListOrdered className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleBlockquote().run()}
          className={`toolbar-icon-btn ${editor.isActive('blockquote') ? 'active' : ''}`}
          title="인용구"
          aria-label="인용구"
        >
          <Quote className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleCodeBlock().run()}
          className={`toolbar-icon-btn ${editor.isActive('codeBlock') ? 'active' : ''}`}
          title="코드 블록"
          aria-label="코드 블록"
        >
          <Code2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().setHorizontalRule().run()}
          className="toolbar-icon-btn"
          title="구분선 삽입"
          aria-label="구분선 삽입"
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
          title="표 삽입"
        >
          <TableIcon className="w-3.5 h-3.5" />
          <span className="hidden md:inline">표</span>
        </button>

        {isInTable && (
          <div className="flex items-center gap-1 pl-1">
            <button
              type="button"
              onClick={() => editor.chain().focus().addRowAfter().run()}
              className="toolbar-btn text-[11px]"
            >
              <Plus className="w-3 h-3" /> 행
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().deleteRow().run()}
              className="toolbar-btn text-[11px] text-rose-600"
              title="현재 행 삭제"
            >
              -행
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().addColumnAfter().run()}
              className="toolbar-btn text-[11px]"
            >
              <Plus className="w-3 h-3" /> 열
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().deleteColumn().run()}
              className="toolbar-btn text-[11px] text-rose-600"
              title="현재 열 삭제"
            >
              -열
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().mergeCells().run()}
              disabled={!editor.can().mergeCells()}
              className="toolbar-btn text-[11px] disabled:opacity-40"
              title="선택 셀 병합"
            >
              <Combine className="w-3 h-3" /> 병합
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().splitCell().run()}
              disabled={!editor.can().splitCell()}
              className="toolbar-btn text-[11px] disabled:opacity-40"
              title="셀 분할"
            >
              <SplitSquareHorizontal className="w-3 h-3" /> 분할
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().deleteTable().run()}
              className="toolbar-btn text-rose-600 text-[11px]"
            >
              <Trash2 className="w-3 h-3" /> 표 삭제
            </button>
          </div>
        )}

        <button
          type="button"
          onClick={() => imageInputRef.current?.click()}
          className="toolbar-btn"
          title="이미지 삽입"
        >
          <ImagePlus className="w-3.5 h-3.5" />
          <span className="hidden md:inline">이미지</span>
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
          title="하이퍼링크 삽입/편집"
        >
          <Link2 className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">링크</span>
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
            title="링크 제거"
          >
            <Unlink className="w-3.5 h-3.5" />
          </button>
        )}

        <button
          type="button"
          data-testid="rich-pageview-toggle"
          onClick={() => setPageView((v) => !v)}
          className={`toolbar-btn ${pageView ? 'is-active' : ''}`}
          title="A4 페이지 구분 보기 전환"
        >
          <FileText className="w-3.5 h-3.5" />
          <span className="hidden xl:inline">페이지 뷰</span>
        </button>
          </fieldset>
        )}

        <div className="flex-1" />

        <div className="flex items-center gap-1.5 shrink-0">
          {!isLayoutActive && !isCanvasActive && (
            <button
              type="button"
              data-testid="rich-outline-toggle"
              onClick={() => setOutlineOpen((v) => !v)}
              className={`toolbar-btn ${outlineOpen ? 'active' : ''}`}
              title="문서 목차(아웃라인)"
            >
              <ListTree className="w-3.5 h-3.5" />
              <span className="hidden lg:inline">목차</span>
            </button>
          )}
          <button
            type="button"
            onClick={() => onFindOpenChange(!findOpen)}
            className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
            title={isDocxLayoutActive ? '텍스트 편집에서 찾기 (Cmd/Ctrl+F)' : '찾기/바꾸기 (Cmd/Ctrl+F)'}
            aria-label="찾기"
          >
            <Search className="w-4 h-4" />
          </button>
          {format !== 'docx' && (
            <button
              type="button"
              onClick={() => onExportFormat('docx')}
              className="toolbar-btn text-[11px]"
              title="DOCX로 내보내기"
            >
              <Download className="w-3.5 h-3.5" />
              <span>DOCX 변환</span>
            </button>
          )}
          {format !== 'hwpx' && (
            <button
              type="button"
              onClick={() => onExportFormat('hwpx')}
              className="toolbar-btn text-[11px]"
              title="HWPX로 내보내기"
            >
              <Download className="w-3.5 h-3.5" />
              <span>HWPX 변환</span>
            </button>
          )}
        </div>
      </div>

      {linkPopoverOpen && !isLayoutActive && !isCanvasActive && (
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
            aria-label="링크 URL"
            autoFocus
            className="flex-1 min-w-[200px] max-w-md px-2 py-1 rounded border border-[var(--border)] bg-[var(--paper)] text-[var(--text)] outline-none focus:border-[var(--accent)]"
          />
          <button
            type="submit"
            className="px-2.5 py-1 rounded bg-[var(--accent)] text-white font-medium hover:opacity-90"
          >
            적용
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
              제거
            </button>
          )}
          <button
            type="button"
            onClick={() => setLinkPopoverOpen(false)}
            className="px-2 py-1 rounded border border-[var(--border)] hover:bg-[var(--surface-hover)]"
          >
            취소
          </button>
        </form>
      )}

      {/* Format-loss warning banner for model-rebuild saves on formatted DOCX/HWPX */}
      {dirty &&
        protectOriginal &&
        (format === 'docx' || format === 'hwpx') &&
        (model.preservedFeatures?.length ?? 0) > 0 && (
          <div
            role="alert"
            className="flex items-start gap-2 px-4 py-2 text-xs bg-amber-50 dark:bg-amber-950/40 border-b border-amber-300 dark:border-amber-800 text-amber-950 dark:text-amber-200 shrink-0"
          >
            <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
            <span>
              화면 편집 저장은 문서를 재구성하므로 원본 {format.toUpperCase()}의{' '}
              <strong>{model.preservedFeatures!.join(', ')}</strong> 서식이 달라질 수 있습니다.
              저장 시 원본 보호를 위해 <strong>다른 이름으로 저장</strong>으로 진행됩니다.
            </span>
          </div>
        )}

      {/* Format notice banner (e.g. legacy .hwp) */}
      {model.warnings.length > 0 && (
        <div className="flex items-center gap-2 px-4 py-2 text-xs bg-sky-50 dark:bg-sky-950/40 text-sky-900 dark:text-sky-200 border-b border-sky-200 dark:border-sky-800 shrink-0">
          <Info className="w-4 h-4 shrink-0 text-sky-600" />
          <span>{model.warnings.join(' · ')}</span>
        </div>
      )}

      {previewError && isLayoutActive && <div role="alert" className="px-3 py-2 text-xs text-rose-700">
        원본 화면 갱신 실패: {previewError}
      </div>}
      {isDocxLayoutActive && model.originalBytes && (
        <OfficeLayoutView key={docId} format="docx" bytes={editedPreviewBytes ?? model.originalBytes} editor={editor} ignoredTexts={ignoredLayoutTexts}
          dirty={Boolean(dirty)} onSwitchToEdit={() => setViewMode('edit')} />
      )}

      {isHangulLayoutActive && (editedPreviewBytes || model.originalBytes) && (
        <HangulLayoutView
          bytes={(editedPreviewBytes ?? model.originalBytes)!}
          format={editedPreviewBytes || format !== 'hwp' ? 'hwpx' : 'hwp'}
          editor={editor} ignoredTexts={ignoredLayoutTexts}
          isEditedPreview={Boolean(dirty)}
          activeMatchPageIndex={activeHangulMatchPageIndex}
          onPagesTextReady={setHangulPageTexts}
          onSwitchToEdit={() => setViewMode('edit')}
        />
      )}

      {isCanvasActive && <UnifiedDocEditorBridge key={docId} docId={docId} model={model} onChange={onChange}
        className="flex-1 min-h-0" />}

      {/* Paper Canvas (+ Optional Outline Sidebar) */}
      <div
        className={
          isLayoutActive || isCanvasActive
            ? 'hidden'
            : 'flex-1 min-h-0 flex overflow-hidden bg-[var(--canvas)]'
        }
      >
        {outlineOpen && (
          <aside
            data-testid="rich-outline-panel"
            aria-label="문서 목차"
            className="w-56 border-r border-[var(--border)] bg-[var(--surface)] p-3 overflow-y-auto shrink-0"
          >
            <div className="text-[11px] font-semibold uppercase tracking-wider text-[var(--text-secondary)] mb-2">
              문서 목차 ({outlineItems.length})
            </div>
            {outlineItems.length === 0 ? (
              <p className="text-xs text-[var(--text-secondary)]">
                제목(H1~H3)을 추가하면 목차가 표시됩니다.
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
        <div className="flex-1 min-h-0 overflow-auto px-3 py-4 sm:px-8 sm:py-8">
        <div
          className={`doc-paper mx-auto max-w-[816px] min-h-[1000px] rounded-md border border-[var(--border)] bg-[var(--paper)] px-6 py-6 sm:px-16 sm:py-10 shadow-xs flex flex-col${pageView ? ' rich-page-view' : ''}`}
        >
          {/* Page Header */}
          <div className="pb-3 mb-5 border-b border-dashed border-[var(--border)]">
            <input
              type="text"
              value={model.headerText ?? ''}
              onChange={(e) =>
                onChange({ ...model, headerText: e.target.value || undefined })
              }
              placeholder="머리글 입력…"
              aria-label="문서 머리글"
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
              value={model.footerText ?? ''}
              onChange={(e) =>
                onChange({ ...model, footerText: e.target.value || undefined })
              }
              placeholder="바닥글 입력…"
              aria-label="문서 바닥글"
              className="w-full text-center text-xs text-[var(--text-secondary)] bg-transparent outline-none placeholder:opacity-50"
            />
          </div>
        </div>
        <div
          data-testid="rich-status-bar"
          className="mx-auto max-w-[816px] mt-3 flex flex-wrap items-center justify-between gap-2 text-[11px] text-[var(--text-secondary)] tabular-nums px-1"
        >
          <span>
            {format.toUpperCase()} 편집기 · {docStats.words.toLocaleString()}단어 ·{' '}
            {docStats.charsWithSpaces.toLocaleString()}자 (공백 포함) ·{' '}
            {docStats.charsNoSpaces.toLocaleString()}자 (공백 제외)
          </span>
          <span>
            약 {docStats.readingMins}분 읽기 · 예상 {docStats.estPages}쪽 ·{' '}
            {pageView ? 'A4 페이지 뷰' : '연속 스크롤 뷰'}
          </span>
        </div>
        </div>
      </div>
    </div>
  );
}


/** Keep the original archive for uniquely addressable text-only edits. Structural and
 * formatting edits use the existing source-aware serializer, with the original ZIP retained.
 */
export async function serializeLiveLayout(model: RichDocumentModel, baseline: RichDocumentModel): Promise<Uint8Array> {
  const options = { headerText: model.headerText, footerText: model.footerText,
    originalBytes: model.originalFormat === baseline.originalFormat ? baseline.originalBytes : model.originalBytes };
  const parse = (html: string) => new DOMParser().parseFromString(html, 'text/html');
  const before = parse(baseline.html);
  const after = parse(model.html);
  const shape = (doc: Document) => {
    const clone = doc.body.cloneNode(true) as HTMLElement;
    const walker = doc.createTreeWalker(clone, NodeFilter.SHOW_TEXT);
    let node = walker.nextNode();
    while (node) { node.textContent = '#'; node = walker.nextNode(); }
    return clone.innerHTML;
  };
  if (options.originalBytes && model.originalFormat !== 'hwp' && shape(before) === shape(after) &&
      model.headerText === baseline.headerText && model.footerText === baseline.footerText) {
    const oldBlocks = Array.from(before.querySelectorAll('p,h1,h2,h3,h4,h5,h6'));
    const newBlocks = Array.from(after.querySelectorAll('p,h1,h2,h3,h4,h5,h6'));
    const ops: { op: 'replace_text'; find: string; replace: string; all: false }[] = [];
    let safe = oldBlocks.length === newBlocks.length;
    oldBlocks.forEach((block, index) => {
      const find = block.textContent ?? '';
      const replace = newBlocks[index]?.textContent ?? '';
      if (find === replace) return;
      // replace_text has no paragraph address: reject duplicate/substring collisions.
      if (!find || (before.body.textContent ?? '').split(find).length !== 2 || /[\r\n]/.test(replace)) safe = false;
      ops.push({ op: 'replace_text', find, replace, all: false });
    });
    if (ops.some((op, index) => ops.some((other, otherIndex) => index !== otherIndex && other.replace.includes(op.find)))) safe = false;
    if (safe && ops.length) {
      const patch = model.originalFormat === 'docx' ? patchDocxInPlace : patchHwpxInPlace;
      const result = await patch(options.originalBytes, ops);
      if (result && result.log.every((line) => !line.includes('0 hit(s)'))) return result.bytes;
    }
  }
  return model.originalFormat === 'docx' ? serializeDocx(model.html, options) : serializeHwpx(model.html, options);
}
