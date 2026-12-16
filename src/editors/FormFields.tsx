import { useEffect, useState } from 'react';
import type { Editor } from '@tiptap/react';
import type { NativeRich } from '../formats/nativeRich';
import { layoutParagraphs, replaceLayoutText } from '../components/HangulLayoutView';

/** This also exposes blank cells when the renderer emits no painted text. */
export function FormFields({ editor, native }: { editor: Editor; native: NativeRich }) {
  const entries = native.paragraphs.filter((p) => p.cell && !p.locked);
  const [selected, select] = useState('');
  useEffect(() => {
    const track = () => {
      const id = editor.state.selection.$from.parent.attrs.sourceId;
      if (id && native.paragraphs.some((p) => p.id === id && p.cell && !p.locked)) select(id);
    };
    editor.on('selectionUpdate', track);
    return () => {
      editor.off('selectionUpdate', track);
    };
  }, [editor, native]);
  const field = entries.find((p) => p.id === selected) ?? entries.find((p) => !p.text) ?? entries[0];
  if (!field) return null;
  const pos = layoutParagraphs(editor).find((p) => p.sourceId === field.id)?.pos;
  const node = pos == null ? undefined : editor.state.doc.nodeAt(pos);
  const size = node?.firstChild?.marks.find((m) => m.type.name === 'textStyle')?.attrs.fontSize as
    | string
    | undefined;
  const pt = size ? parseFloat(size) * (size.endsWith('px') ? 0.75 : 1) : 10;
  const setSize = (value: number) => {
    if (pos === undefined || !field.text.length) return;
    editor
      .chain()
      .setTextSelection({ from: pos + 1, to: pos + 1 + field.text.length })
      .setMark('textStyle', { fontSize: value + 'pt' })
      .run();
  };
  return (
    <div className="flex flex-wrap shrink-0 gap-2 px-3 py-2 text-xs items-center border-b border-[var(--border)] bg-[var(--surface)]">
      <select
        className="max-w-[30%] sm:max-w-44 rounded border border-[var(--border)] bg-[var(--surface)] p-1.5"
        aria-label="작성할 칸"
        value={field.id}
        onChange={(e) => select(e.target.value)}
      >
        {entries.map((p, i) => (
          <option key={p.id} value={p.id}>
            {i + 1}. {p.cell!.row + 1}행 {p.cell!.col + 1}열 · {p.text.slice(0, 16) || '빈 칸'}
          </option>
        ))}
      </select>
      <input
        className="min-w-20 flex-1 px-2 py-1.5 rounded border border-[var(--border)] bg-[var(--paper)]"
        key={field.id}
        aria-label="칸 내용"
        placeholder="칸에 넣을 내용"
        value={field.text}
        disabled={pos == null || node?.textContent !== field.text}
        onChange={(e) => {
          if (pos == null) return;
          select(field.id);
          replaceLayoutText(editor, pos, field.text, e.target.value);
        }}
      />
      <div className="flex items-center gap-1">
        <button
          type="button"
          className="toolbar-btn"
          aria-label="글자 줄이기"
          disabled={!field.text || pt <= 5}
          onClick={() => {
            select(field.id);
            setSize(Math.max(5, pt - 1));
          }}
        >
          가−
        </button>
        <button
          type="button"
          className="toolbar-btn"
          aria-label="글자 키우기"
          disabled={!field.text || pt >= 100}
          onClick={() => {
            select(field.id);
            setSize(pt + 1);
          }}
        >
          가+
        </button>
      </div>
      <span className="hidden sm:inline text-[var(--text-secondary)]">자동 줄바꿈 · 저장 전 배치 검사</span>
    </div>
  );
}
