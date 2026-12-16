// Parsed source trees are read-only. Index siblings once, even for thousands
// of paragraphs in a single section. Serialization uses a separate mutable DOM.
const siblingIndexes = new WeakMap<Element, Map<string, WeakMap<Element, number>>>();
export function sourceOrdinal(el: Element, names: readonly string[] = []): number {
  const parent = el.parentElement;
  if (!parent) return 0;
  let index = siblingIndexes.get(parent);
  if (!index) {
    index = new Map();
    siblingIndexes.set(parent, index);
  }
  const key = names.join('|');
  let offsets = index.get(key);
  if (!offsets) {
    offsets = new WeakMap();
    index.set(key, offsets);
    let i = 0;
    for (let child = parent.firstElementChild; child; child = child.nextElementSibling) {
      if (!names.length || names.includes(child.localName)) offsets.set(child, i++);
    }
  }
  return offsets.get(el) ?? -1;
}

const space = 'http://www.w3.org/XML/1998/namespace';

export function writeText(node: Element, value: string) {
  node.textContent = value;
  if (/^\s|\s$/u.test(value)) node.setAttributeNS(space, 'xml:space', 'preserve');
}

/** XML text and DOM selections both use UTF-16. Never cut a surrogate pair. */
export function validOffset(s: string, offset: number) {
  return (
    Number.isInteger(offset) &&
    offset >= 0 &&
    offset <= s.length &&
    !(
      offset > 0 &&
      offset < s.length &&
      /[\uD800-\uDBFF]/.test(s[offset - 1]) &&
      /[\uDC00-\uDFFF]/.test(s[offset])
    )
  );
}

export function textChange(before: string, after: string) {
  let start = 0,
    end = before.length,
    next = after.length;
  while (start < end && start < next && before[start] === after[start]) start++;
  if (!validOffset(before, start) || !validOffset(after, start)) start--;
  while (end > start && next > start && before[end - 1] === after[next - 1]) {
    end--;
    next--;
  }
  if (!validOffset(before, end) || !validOffset(after, next)) {
    end++;
    next++;
  }
  return { start, end, text: after.slice(start, next) };
}

// Test the actual XML as well as the UI anchor. A nested table inherits its
// outer cell's protection. HWPX editable="0" alone is common on ordinary cells.
export function protectedSource(node: Element) {
  for (let el: Element | null = node; el; el = el.parentElement) {
    if (el.localName === 'tc' && Array.from(el.attributes).some(a =>
      a.localName === 'protect' && /^(?:1|true|on)$/i.test(a.value.trim()))) return true;
    if (el.localName === 'sdt') {
      const props = Array.from(el.children).find(c => c.localName === 'sdtPr');
      const lock = props && Array.from(props.children).find(c => c.localName === 'lock');
      if (lock && Array.from(lock.attributes).some(a =>
        a.localName === 'val' && /^(?:contentLocked|sdtContentLocked)$/i.test(a.value))) return true;
    }
  }
  return false;
}

const boundaries = new Set(['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd',
  'fldChar', 'instrText', 'fieldBegin', 'fieldEnd', 'hyperlink', 'drawing', 'tab', 'br', 'cr']);

// Ordinary style changes can span runs. Moving all replacement characters to
// the first run across a semantic boundary can detach a link or a comment.
function checkTextSpan(nodes: Element[], start: number, end: number) {
  if (protectedSource(nodes[0])) throw Error('보호된 셀이나 콘텐츠는 수정할 수 없습니다.');
  if (start === end || nodes.length < 2) return;
  let position = 0, first: Element | undefined, last: Element | undefined;
  for (const node of nodes) {
    const length = node.textContent?.length ?? 0;
    if (length && position < end && position + length > start) {
      first ??= node;
      last = node;
    }
    position += length;
    if (position >= end) break;
  }
  if (!first || !last || first === last) return;
  const scope = first.parentElement?.parentElement;
  const message = '링크·책갈피·메모 또는 필드 경계에서 나누어 수정하세요.';
  if (!scope || scope !== last.parentElement?.parentElement) throw Error(message);
  let inside = false;
  for (const part of scope.getElementsByTagName('*')) {
    if (part === last) return;
    if (inside && boundaries.has(part.localName)) throw Error(message);
    if (part === first) inside = true;
  }
}

/** Replace just the addressed interval. Untouched runs, attributes and sibling controls survive. */
export function spliceTextNodes(nodes: Element[], start: number, end: number, text: string): boolean {
  if (!nodes.length || nodes.some((n) => n.children.length)) return false;
  const before = nodes.map((n) => n.textContent ?? '').join('');
  if (!validOffset(before, start) || !validOffset(before, end) || start > end) return false;
  if (before.slice(start, end) === text) return true;
  checkTextSpan(nodes, start, end);
  let pos = 0,
    inserted = false;
  for (const node of nodes) {
    const value = node.textContent ?? '';
    const left = pos;
    pos += value.length;
    if (start === end) {
      if (pos < start || (!value && before)) continue;
      writeText(node, value.slice(0, start - left) + text + value.slice(start - left));
      return true;
    }
    if (pos <= start || left >= end || !value) continue;
    writeText(
      node,
      value.slice(0, Math.max(0, start - left)) + (inserted ? '' : text) + value.slice(end - left),
    );
    inserted = true;
  }
  return inserted;
}

export function patchTextNodes(nodes: Element[], text: string): boolean {
  const before = nodes.map((n) => n.textContent ?? '').join('');
  const change = textChange(before, text);
  return spliceTextNodes(nodes, change.start, change.end, change.text);
}
