import { useEffect, useRef, useState } from 'react';
import type { PdfModel } from '../../types/document';
import { editPdfOriginal, originalPdfBytes } from '../../formats/pdfOriginal';

export function PdfOriginalEditor({
  model,
  index,
  onApply,
}: {
  model: PdfModel;
  index: number;
  onApply: (next: PdfModel, preview: Uint8Array) => void;
}) {
  const [selected, setSelected] = useState('');
  const [draft, setDraft] = useState<string>();
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const current = useRef<PdfModel | null>(model);
  current.current = model;
  const page = model.pages[index];
  const src = model.original;
  const items =
    page && !page.externalPdfBytes ? src?.items.filter((i) => i.page === page.sourceIndex + 1) : undefined;
  const item = items?.find((i) => i.target === selected) ?? items?.[0];
  const previous = item ? (model.replacements?.[item.target] ?? item.value) : '';
  const value = draft ?? previous;
  useEffect(() => {
    setDraft(undefined);
    setError('');
  }, [item?.target, previous]);
  useEffect(() => {
    current.current = model;
    return () => {
      current.current = null;
    };
  }, [model]);

  const apply = async () => {
    if (!item || !src || busy || value === previous) return;
    setBusy(true);
    setError('');
    try {
      const next = editPdfOriginal(model, {
        op: 'pdf_edit_original',
        target: item.target,
        revision: src.revision,
        expectedValue: previous,
        value,
      });
      const preview = await originalPdfBytes(next);
      if (current.current !== model) throw Error('문서가 바뀌었습니다. 수정할 항목을 다시 확인하세요.');
      onApply(next, preview);
    } catch (e) {
      setError(e instanceof Error ? e.message : '원본을 수정할 수 없습니다.');
    } finally {
      setBusy(false);
    }
  };
  const css = 'text-sm rounded-md border border-[var(--border)] bg-[var(--surface)] px-2 h-8 min-w-0';
  return (
    <form
      onSubmit={(e) => {
        e.preventDefault();
        void apply();
      }}
      className="shrink-0 flex flex-wrap items-center gap-2 px-3 py-2 text-xs border-b border-[var(--border)] bg-[var(--surface-muted)]"
    >
      <span>{index + 1}쪽</span>
      {src?.restricted ? (
        <span>서명되거나 암호화된 PDF는 원본을 편집할 수 없습니다.</span>
      ) : item && items ? (
        <>
          <select
            className={css + ' max-w-full flex-1 sm:max-w-72'}
            aria-label="PDF 원본 항목"
            disabled={busy}
            value={item.target}
            onChange={(e) => setSelected(e.target.value)}
          >
            {items.map((entry, i) => (
              <option value={entry.target} key={entry.target}>
                {i + 1}. {entry.label.slice(0, 60)}
              </option>
            ))}
          </select>
          {item.kind === 'checkbox' ? (
            <label className="inline-flex items-center gap-1">
              <input
                type="checkbox"
                checked={value === 'true'}
                disabled={busy}
                onChange={(e) => setDraft(String(e.target.checked))}
              />
              선택
            </label>
          ) : (
            <input
              className={css + (item.kind === 'fill' ? ' w-16' : ' w-28 sm:w-56')}
              disabled={busy}
              type={item.kind === 'fill' ? 'color' : 'text'}
              aria-label="PDF 원본 값"
              value={value}
              onChange={(e) => setDraft(e.target.value)}
            />
          )}
          <button
            type="submit"
            disabled={busy || value === previous}
            className="toolbar-btn disabled:opacity-50"
          >
            {busy ? '확인 중…' : '적용'}
          </button>
        </>
      ) : (
        <span>이 쪽에는 직접 수정할 수 있는 글자, 단색 도형 또는 입력란이 없습니다.</span>
      )}
      {error && (
        <span role="alert" className="text-rose-600">
          {error}
        </span>
      )}
    </form>
  );
}
