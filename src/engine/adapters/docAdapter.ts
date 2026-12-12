import type { RichDocumentModel } from '../../types/document';
import type { EngineBlock, EngineDocument, EnginePageConfig, EngineParagraphBlock, EngineRun, EngineTextStyle } from '../types';

/** The application calls this model RichDocumentModel; retain the adapter's shorter name. */
export type RichDocModel = RichDocumentModel;

const DEFAULT_PAGE: EnginePageConfig = { width: 793.7, height: 1122.5, marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72 };
const DEFAULT_STYLE: EngineTextStyle = { fontFamily: 'sans-serif', fontSize: 16 };
const paragraphTags = /^(p|h[1-4])$/;
const ignoredTags = /^(script|style|template|noscript)$/;

function parse(html: string): HTMLElement {
  return new DOMParser().parseFromString(html, 'text/html').body;
}

function fontSize(value: string, fallback: number): number {
  const n = parseFloat(value);
  if (!Number.isFinite(n) || n <= 0) return fallback;
  return value.endsWith('pt') ? n * 4 / 3 : value.endsWith('em') ? n * fallback : value.endsWith('%') ? n * fallback / 100 : n;
}

function inheritedStyle(el: HTMLElement, parent: EngineTextStyle): EngineTextStyle {
  const style = { ...parent };
  const tag = el.tagName.toLowerCase(), css = el.style;
  if (tag === 'strong' || tag === 'b') style.bold = true;
  if (tag === 'em' || tag === 'i') style.italic = true;
  if (tag === 'u') style.underline = true;
  if (css.fontWeight) style.bold = css.fontWeight === 'bold' || Number(css.fontWeight) >= 600;
  if (css.fontStyle) style.italic = css.fontStyle === 'italic';
  if (css.textDecoration || css.textDecorationLine) style.underline = (css.textDecorationLine || css.textDecoration).includes('underline');
  if (css.color) style.color = css.color;
  if (css.backgroundColor) style.backgroundColor = css.backgroundColor;
  if (css.fontFamily) style.fontFamily = css.fontFamily;
  if (css.fontSize) style.fontSize = fontSize(css.fontSize, parent.fontSize);
  return style;
}

function paragraph(el: HTMLElement, id: string): EngineParagraphBlock {
  const level = /^H[1-4]$/.test(el.tagName) ? Number(el.tagName[1]) as 1 | 2 | 3 | 4 : undefined;
  const base = inheritedStyle(el, { ...DEFAULT_STYLE, ...(level ? { fontSize: [32, 24, 20, 18][level - 1], bold: true } : {}) });
  const runs: EngineRun[] = [];
  function visit(node: Node, style: EngineTextStyle) {
    if (node.nodeType === 3) {
      if (node.textContent) runs.push({ id: `${id}:run${runs.length}`, text: node.textContent, style: { ...style } });
    } else if (node.nodeType === 1) {
      const child = node as HTMLElement;
      if (ignoredTags.test(child.tagName.toLowerCase())) return;
      if (child.tagName === 'BR') runs.push({ id: `${id}:run${runs.length}`, text: '\n', style: { ...style } });
      else child.childNodes.forEach(n => visit(n, inheritedStyle(child, style)));
    }
  }
  el.childNodes.forEach(n => visit(n, base));
  if (!runs.length) runs.push({ id: `${id}:run0`, text: '', style: base });
  const align = el.style.textAlign;
  const rawHeight = el.style.lineHeight;
  const lineHeight = rawHeight.endsWith('px') || rawHeight.endsWith('pt') ? fontSize(rawHeight, base.fontSize) / base.fontSize : rawHeight.endsWith('%') ? parseFloat(rawHeight) / 100 : Number(rawHeight);
  return { kind: 'paragraph', id, headingLevel: level, align: align === 'center' || align === 'right' || align === 'justify' ? align : 'left', lineHeight: lineHeight > 0 ? lineHeight : 1.4, runs };
}

function blockElements(parent: Element): HTMLElement[] {
  return Array.from(parent.children).flatMap(el => {
    const tag = el.tagName.toLowerCase();
    if (ignoredTags.test(tag)) return [];
    return paragraphTags.test(tag) || tag === 'table' ? [el as HTMLElement] : blockElements(el);
  });
}

export function richDocToEngineDoc(docId: string, model: RichDocModel, page: Partial<EnginePageConfig> = {}): EngineDocument {
  const body = parse(model.html);
  let pIndex = 0, tIndex = 0;
  const blocks: EngineBlock[] = blockElements(body).map(el => {
    if (el.tagName !== 'TABLE') return paragraph(el, `b:${pIndex++}`);
    const id = `tbl:${tIndex++}`;
    const rows = Array.from(el.querySelectorAll('tr')).filter(row => row.closest('table') === el).map((row, r) =>
      Array.from(row.children).filter(cell => /^(TD|TH)$/.test(cell.tagName)).map((cell, c) => {
        const cellId = `${id}:${r}:${c}`;
        const children = blockElements(cell).filter(child => child.tagName !== 'TABLE');
        const source = children.length ? children : [cell as HTMLElement];
        return { id: cellId, colSpan: Math.max(1, Number(cell.getAttribute('colspan')) || 1), rowSpan: Math.max(1, Number(cell.getAttribute('rowspan')) || 1), backgroundColor: (cell as HTMLElement).style.backgroundColor || undefined, blocks: source.map((p, i) => paragraph(p, `${cellId}:${i}`)) };
      }));
    const columns = Math.max(1, ...rows.map(row => row.reduce((n, cell) => n + cell.colSpan, 0)));
    return { kind: 'table', id, rows, colWidthsRatio: Array.from({ length: columns }, () => 1) };
  });
  if (!blocks.length) blocks.push(paragraph(body, 'b:0'));
  return { id: docId, title: '', page: { ...DEFAULT_PAGE, ...page }, headerText: model.headerText, footerText: model.footerText, blocks };
}

function escape(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function paragraphHtml(p: EngineParagraphBlock): string {
  const tag = p.headingLevel ? `h${p.headingLevel}` : 'p';
  const css = [`text-align: ${p.align}`, `line-height: ${p.lineHeight}`];
  const content = p.runs.map(run => {
    const s = run.style;
    let text = escape(run.text).replace(/\n/g, '<br>');
    const css = [`font-family: ${s.fontFamily}`, `font-size: ${s.fontSize}px`];
    if (s.color) css.push(`color: ${s.color}`);
    if (s.backgroundColor) css.push(`background-color: ${s.backgroundColor}`);
    // Explicit normal overrides matter for unbolded text inside a heading.
    if (!s.bold && p.headingLevel) css.push('font-weight: normal');
    if (s.bold === false && !p.headingLevel) css.push('font-weight: normal');
    if (s.italic === false) css.push('font-style: normal');
    if (s.underline === false) css.push('text-decoration: none');
    text = `<span style="${escape(css.join('; '))}">${text}</span>`;
    if (s.bold) text = `<strong>${text}</strong>`;
    if (s.italic) text = `<em>${text}</em>`;
    if (s.underline) text = `<u>${text}</u>`;
    return text;
  }).join('');
  return `<${tag} style="${escape(css.join('; '))}">${content}</${tag}>`;
}

function blockHtml(block: EngineBlock): string {
  if (block.kind === 'paragraph') return paragraphHtml(block);
  return `<table><tbody>${block.rows.map(row => `<tr>${row.map(cell => `<td${(cell.colSpan ?? 1) > 1 ? ` colspan="${cell.colSpan}"` : ''}${(cell.rowSpan ?? 1) > 1 ? ` rowspan="${cell.rowSpan}"` : ''}${cell.backgroundColor ? ` style="background-color: ${escape(cell.backgroundColor)}"` : ''}>${cell.blocks.map(paragraphHtml).join('')}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
}

export function engineDocToHtml(doc: EngineDocument): string {
  return doc.blocks.map(blockHtml).join('');
}

interface SourceNode { tag: string; start: number; openEnd: number; end: number; closeStart: number; children: SourceNode[] }

/** Token offsets refer to the original bytes, never DOM-normalized outerHTML. */
function sourceTree(html: string): SourceNode {
  const root: SourceNode = { tag: '', start: 0, openEnd: 0, closeStart: html.length, end: html.length, children: [] };
  const stack = [root];
  const token = /<!--[\s\S]*?-->|<![^>]*>|<\/?[a-zA-Z][\w:-]*(?:\s+(?:[^'">]|'[^']*'|"[^"]*")*)?\s*\/?>/g;
  let match: RegExpExecArray | null;
  while ((match = token.exec(html))) {
    const raw = match[0];
    if (raw.startsWith('<!')) continue;
    const tag = /^<\/?([\w:-]+)/.exec(raw)![1].toLowerCase();
    if (raw.startsWith('</')) {
      let at = stack.length - 1;
      while (at > 0 && stack[at].tag !== tag) at--;
      if (at > 0) {
        for (let i = stack.length - 1; i >= at; i--) { stack[i].closeStart = match.index; stack[i].end = token.lastIndex; }
        stack.length = at;
      }
    } else {
      const node: SourceNode = { tag, start: match.index, openEnd: token.lastIndex, end: token.lastIndex, closeStart: token.lastIndex, children: [] };
      stack.at(-1)!.children.push(node);
      if (ignoredTags.test(tag)) {
        const close = new RegExp(`</${tag}\\s*>`, 'ig'); close.lastIndex = token.lastIndex;
        const end = close.exec(html);
        node.closeStart = end?.index ?? html.length; node.end = end ? close.lastIndex : html.length; token.lastIndex = node.end;
      } else if (!/^(area|base|br|col|embed|hr|img|input|link|meta|param|source|track|wbr)$/.test(tag) && !raw.endsWith('/>')) stack.push(node);
    }
  }
  for (const node of stack.slice(1)) { node.closeStart = html.length; node.end = html.length; }
  return root;
}

function sourceBlocks(node: SourceNode): SourceNode[] {
  return node.children.flatMap(child => ignoredTags.test(child.tag) ? [] : paragraphTags.test(child.tag) || child.tag === 'table' ? [child] : sourceBlocks(child));
}

/** Reconciles insertions/deletions using stable IDs while retaining untouched source slices. */
function patchList(html: string, nodes: SourceNode[], ids: string[], blocks: EngineBlock[], dirty: Set<string>, render: (block: EngineBlock, source: SourceNode) => string = block => blockHtml(block)): string {
  const known = new Set(ids);
  const edits: { start: number; end: number; text: string }[] = [];
  const current = new Map(blocks.map(b => [b.id, b]));
  nodes.forEach((node, i) => {
    const id = ids[i], block = current.get(id);
    let text = block ? render(block, node) : dirty.has(id) ? '' : html.slice(node.start, node.end);
    const at = blocks.findIndex(b => b.id === id);
    if (at >= 0) {
      for (let j = at + 1; j < blocks.length && !known.has(blocks[j].id); j++) if (dirty.has(blocks[j].id)) text += blockHtml(blocks[j]);
    }
    edits.push({ start: node.start, end: node.end, text });
  });
  const firstKnown = blocks.findIndex(b => known.has(b.id));
  const leading = blocks.slice(0, firstKnown < 0 ? blocks.length : firstKnown).filter(b => dirty.has(b.id)).map(blockHtml).join('');
  if (leading) edits.push({ start: nodes[0]?.start ?? 0, end: nodes[0]?.start ?? 0, text: leading });
  return edits.sort((a, b) => b.start - a.start || b.end - a.end).reduce((out, e) => out.slice(0, e.start) + e.text + out.slice(e.end), html);
}

export function applyDirtyDocBlocks(baseHtml: string, engineDoc: EngineDocument, dirtyIds: readonly string[]): string {
  if (!dirtyIds.length) return baseHtml;
  const dirty = new Set(dirtyIds), nodes = sourceBlocks(sourceTree(baseHtml));
  let p = 0, t = 0;
  const ids = nodes.map(node => node.tag === 'table' ? `tbl:${t++}` : `b:${p++}`);
  if (!nodes.length) return dirty.has('b:0') ? engineDocToHtml(engineDoc) : baseHtml;
  return patchList(baseHtml, nodes, ids, engineDoc.blocks, dirty, (block, node) => {
    if (dirty.has(block.id)) return blockHtml(block);
    if (block.kind !== 'table' || !dirtyIds.some(id => id.startsWith(`${block.id}:`))) return baseHtml.slice(node.start, node.end);
    // Patch paragraphs inside cells independently, preserving table/row/cell attributes.
    const rows: SourceNode[] = [];
    const collect = (n: SourceNode) => { for (const child of n.children) { if (child.tag === 'tr') rows.push(child); else if (child.tag !== 'table') collect(child); } };
    collect(node);
    const edits: { start: number; end: number; text: string }[] = [];
    rows.forEach((row, r) => row.children.filter(c => c.tag === 'td' || c.tag === 'th').forEach((cell, c) => {
      const next = block.rows[r]?.[c];
      if (!next || !dirtyIds.some(id => id.startsWith(`${block.id}:${r}:${c}:`))) return;
      const children = sourceBlocks(cell).filter(n => n.tag !== 'table');
      if (!children.length) {
        edits.push({ start: cell.openEnd, end: cell.closeStart, text: next.blocks.map(paragraphHtml).join('') });
      } else {
        const segment = baseHtml.slice(cell.openEnd, cell.closeStart);
        const relative = children.map(n => ({ ...n, start: n.start - cell.openEnd, end: n.end - cell.openEnd }));
        const text = patchList(segment, relative, children.map((_, i) => `${block.id}:${r}:${c}:${i}`), next.blocks, dirty, (b, n) => dirty.has(b.id) ? blockHtml(b) : segment.slice(n.start, n.end));
        edits.push({ start: cell.openEnd, end: cell.closeStart, text });
      }
    }));
    return edits.sort((a, b) => b.start - a.start).reduce((out, e) => out.slice(0, e.start - node.start) + e.text + out.slice(e.end - node.start), baseHtml.slice(node.start, node.end));
  });
}
