import { Extension, type Editor } from '@tiptap/react';
import { Plugin, type Transaction } from '@tiptap/pm/state';
import { DOMSerializer, type Node as PMNode } from '@tiptap/pm/model';
import type { RichDocumentModel } from '../types/document';
import { changeBoundary, type NativeRich, type RunStyle } from '../formats/nativeRich';
import { colorHex, htmlBlocks, recordParagraph, sizePt, type Inline } from '../formats/nativeProjection';

/** Addresses live in the editor schema, never in exported HTML. */
export function inputHTML(model: RichDocumentModel) {
  if (!model.native || model.native.unsupported) return model.html;
  const { dom, blocks } = htmlBlocks(model.html);
  if (blocks.length !== model.native.paragraphs.length) return model.html;
  blocks.forEach((el, i) => el.setAttribute('data-source', model.native!.paragraphs[i].id));
  return dom.body.innerHTML;
}

export function sourceBinding(current: () => RichDocumentModel, onBlocked?: (message: string) => void) {
  return Extension.create({
    name: 'sourceBinding',
    addGlobalAttributes() {
      return [
        {
          types: ['paragraph', 'heading', 'codeBlock'],
          attributes: {
            sourceId: {
              default: null,
              rendered: false,
              parseHTML: (el: HTMLElement) => el.getAttribute('data-source'),
            },
          },
        },
      ];
    },
    addProseMirrorPlugins() {
      return [
        new Plugin({
          appendTransaction(transactions, prev, next) {
            if (
              next.doc.childCount !== prev.doc.childCount + 1 ||
              transactions.some((t) => t.getMeta('preventUpdate'))
            )
              return null;
            const ids = new Set<string>();
            let fix: Transaction | null = null;
            next.doc.forEach((p, pos) => {
              if (p.type.name !== 'paragraph') return;
              if (!p.attrs.sourceId || ids.has(p.attrs.sourceId)) {
                fix = next.tr.setNodeMarkup(pos, undefined, {
                  ...p.attrs,
                  sourceId: 'new:' + crypto.randomUUID(),
                });
              }
              ids.add(p.attrs.sourceId);
            });
            return fix;
          },
          filterTransaction(tx) {
            const model = current();
            if (!tx.docChanged || tx.getMeta('preventUpdate') || (!model.formMode && !model.layoutLocked)) return true;
            try {
              if (!model.native) throw Error('원본 위치를 확인할 수 없습니다.');
              if (tx.before.childCount !== tx.doc.childCount) throw Error('원본 고정 중에는 문단 수를 바꿀 수 없습니다.');
              recordTransaction(model.native, tx, tx.doc, !!model.formMode);
              return true;
            } catch (error) {
              onBlocked?.(error instanceof Error ? error.message : '원본 양식을 바꾸는 편집입니다.');
              return false;
            }
          },
        }),
      ];
    },
  });
}

function runs(node: PMNode) {
  const result: Inline[] = [];
  node.forEach((n) => {
    if (!n.isText) throw Error('문단 내부의 개체나 줄바꿈을 변경했습니다.');
    const style: RunStyle = {};
    for (const mark of n.marks) {
      const key = mark.type.name;
      if (key === 'textStyle') {
        if (mark.attrs.letterSpacing) style.letterSpacing = sizePt(mark.attrs.letterSpacing);
        if (mark.attrs.fontSize) style.fontSize = sizePt(mark.attrs.fontSize);
        if (mark.attrs.color) style.color = colorHex(mark.attrs.color);
      } else if (
        key === 'bold' ||
        key === 'italic' ||
        key === 'underline' ||
        key === 'strike' ||
        key === 'highlight'
      ) {
        style[key] = true;
      } else throw Error('링크나 코드 서식을 변경했습니다.');
    }
    result.push({ text: n.text!, style });
  });
  return result;
}

function recordTransaction(native: NativeRich, tx: Transaction, doc: PMNode, formMode: boolean) {
  if (!formMode && Math.abs(tx.before.childCount - doc.childCount) === 1) {
    const split = tx.before.childCount < doc.childCount;
    const smaller = split ? tx.before : doc;
    const bigger = split ? doc : tx.before;
    let i = 0;
    while (i < smaller.childCount && smaller.child(i).eq(bigger.child(i))) i++;
    // At the end of a paragraph its left half can be completely unchanged.
    if (
      i &&
      (i === smaller.childCount || smaller.child(i).attrs.sourceId !== bigger.child(i).attrs.sourceId)
    )
      i--;
    const whole = smaller.child(i),
      left = bigger.child(i),
      right = bigger.child(i + 1);
    if (
      whole.type.name !== 'paragraph' ||
      !whole.sameMarkup(left) ||
      !right.attrs.sourceId ||
      right.type !== whole.type ||
      !left.content.append(right.content).eq(whole.content) ||
      smaller.content.content.slice(i + 1).some((node, k) => !node.eq(bigger.child(i + 2 + k)))
    ) {
      throw Error('문서 구조가 변경됐습니다.');
    }
    return changeBoundary(native, {
      op: split ? 'split_paragraph' : 'join_paragraph',
      target: left.attrs.sourceId,
      right: right.attrs.sourceId,
      expectedText: whole.textContent,
      offset: left.textContent.length,
      revision: native.revision,
    });
  }
  const positions = new Map(native.paragraphs.map((p, i) => [p.id, i]));
  const step = tx.steps.length === 1 ? tx.steps[0].toJSON() : null;
  // Compare only changed branches of the persistent editor tree. Never infer targets by text.
  function visit(a: PMNode, b: PMNode, pos: number) {
    if (a === b || a.eq(b)) return;
    if (!a.sameMarkup(b)) throw Error('문단 또는 표의 구조나 속성이 달라졌습니다.');
    if (a.isTextblock) {
      const index = positions.get(a.attrs.sourceId);
      if (index === undefined) throw Error('원본 문단 위치를 찾지 못했습니다.');
      const start = step?.from - pos,
        end = step?.to - pos;
      const exact =
        step?.stepType === 'replace' && start >= 0 && end <= a.content.size
          ? { start, end, text: b.textContent.slice(start, b.content.size - (a.content.size - end)) }
          : undefined;
      native = recordParagraph(native, index, runs(a), runs(b), formMode, exact);
      return;
    }
    if (a.childCount !== b.childCount || a.isLeaf) throw Error('문서 구조가 변경됐습니다.');
    a.forEach((c, offset, i) => visit(c, b.child(i), pos + offset + 1));
  }
  visit(tx.before, doc, 0);
  return native;
}

/** Derive operations from the actual transaction, including history, paste and Korean IME. */
export function recordInput(model: RichDocumentModel, editor: Editor, tx: Transaction): RichDocumentModel {
  const html = editor.getHTML();
  const native = model.native;
  if (!native) return { ...model, html };
  if (native.unsupported && html === native.projection) {
    return { ...model, html, native: { ...native, unsupported: undefined } };
  }
  try {
    if (native.unsupported || native.projection !== model.html)
      throw Error(native.unsupported ?? '원본 위치가 바뀌었습니다.');
    const recorded = recordTransaction(native, tx, editor.state.doc, !!model.formMode);
    return { ...model, html, native: { ...recorded, projection: html } };
  } catch (err) {
    // Tiptap normalizes incoming tables, headings and style markup. Remember
    // the editor's actual pre-edit projection so Undo can unlock native saves.
    let projection = native.projection;
    if (!native.unsupported && native.projection === model.html) {
      const holder = document.createElement('div');
      holder.append(DOMSerializer.fromSchema(editor.schema).serializeFragment(tx.before.content));
      projection = holder.innerHTML;
    }
    return { ...model, html, native: { ...native, projection, unsupported: (err as Error).message } };
  }
}
