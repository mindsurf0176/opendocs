import { applyRange, htmlBlocks } from '../formats/nativeProjection';
import { ensureNative } from '../formats/nativeRich';
import type { DocumentPayload, OpenDocument, SheetData } from '../types/document';
import { t } from '../i18n';

function blocked(place?: string): never {
  throw Error(place ? t(place + '에서 두 변경이 겹칩니다.', 'Overlapping changes at ' + place + '.')
    : t('주소나 서식을 안전하게 확인할 수 없어 자동 병합을 건너뜁니다.', 'Automatic merge requires matching structure and formatting.'));
}

function same(a: unknown, b: unknown) {
  return JSON.stringify(a) === JSON.stringify(b);
}

function mergeLines(before: string, local: string, external: string) {
  if (before === external || local === external) return local;
  if (before === local) return external;
  const split = (text: string) => text.split(/(?<=\n)|(?<=\r)(?!\n)/);
  const a = split(before), b = split(local), c = split(external);
  if (a.length === b.length && a.length === c.length) {
    return a.map((line, i) => {
      if (b[i] === line) return c[i];
      if (c[i] === line || b[i] === c[i]) return b[i];
      return blocked(t((i+1) + '행', 'Line ' + (i+1)));
    }).join('');
  }
  // Only splice well-separated contiguous edits. Preserve original line endings.
  function edit(next: string[]) {
    let i = 0, tail = 0;
    while (i < Math.min(a.length, next.length) && a[i] === next[i]) i++;
    while (tail < Math.min(a.length, next.length) - i && a[a.length-1-tail] === next[next.length-1-tail]) tail++;
    return { start: i, end: a.length - tail, text: next.slice(i, next.length-tail) };
  }
  const [first, last] = [edit(b), edit(c)].sort((x,y) => x.start - y.start);
  if (first.end >= last.start) blocked(t('같은 줄 주변', 'adjacent lines'));
  return a.slice(0, first.start).concat(first.text, a.slice(first.end,last.start), last.text, a.slice(last.end)).join('');
}

function sheetShape({ name, merges, colWidths, freezeTopRow, rowCount, colCount }: SheetData) {
  return { name, merges, colWidths, freezeTopRow, rowCount, colCount };
}

// Build on top of the newest bytes. Never transplant a whole local archive or
// assume the same paragraph index still refers to the same text after a reflow.
export function mergePayload(base: OpenDocument, ours: OpenDocument, theirs: OpenDocument): DocumentPayload {
  if (base.format !== ours.format || ours.format !== theirs.format) blocked();
  const a = base.payload, b = ours.payload, c = theirs.payload;
  if (a.kind === 'text' && b.kind === 'text' && c.kind === 'text') {
    const content = mergeLines(a.data.content, b.data.content, c.data.content);
    if (ours.format === 'json') JSON.parse(content);
    return { kind: c.kind, data: { ...c.data, content } };
  }
  if (a.kind === 'spreadsheet' && b.kind === 'spreadsheet' && c.kind === 'spreadsheet' && ours.format !== 'xls') {
    const shape = a.data.sheets.map(sheetShape);
    if (![b,c].every(p => same(shape, p.data.sheets.map(sheetShape)) && p.data.delimiter === a.data.delimiter)) blocked();
    const sheets = c.data.sheets.map((external, i) => {
      const source = a.data.sheets[i].cells, local = b.data.sheets[i].cells;
      const cells = { ...external.cells };
      for (const key of new Set([...Object.keys(source), ...Object.keys(local)])) {
        if (same(source[key], local[key]) || same(local[key], cells[key])) continue;
        if (!same(source[key]?.style, local[key]?.style)) blocked();
        if (!same(source[key], cells[key])) {
          const [r, col] = key.split(':').map(Number);
          blocked(external.name + ' R' + (r+1) + 'C' + (col+1));
        }
        if (local[key]) cells[key] = { ...local[key] };
        else delete cells[key];
      }
      return { ...external, cells };
    });
    return { kind: c.kind, data: { ...c.data, sheets } };
  }
  if (a.kind === 'rich' && b.kind === 'rich' && c.kind === 'rich') {
    const source = ensureNative(a.data), local = ensureNative(b.data), disk = ensureNative(c.data);
    if (local.baseRevision !== source.baseRevision || !local.commands.length ||
        a.data.footerText !== b.data.footerText || a.data.headerText !== b.data.headerText ||
        source.paragraphs.length !== disk.paragraphs.length || source.paragraphs.length !== local.paragraphs.length) blocked();
    const indexes = new Map(source.paragraphs.map((p, i) => [p.id, i]));
    const before = htmlBlocks(a.data.html).blocks, after = htmlBlocks(c.data.html).blocks;
    source.paragraphs.forEach((p, i) => {
      const q = disk.paragraphs[i];
      if (p.id !== q.id || p.part !== q.part || p.layoutKey !== q.layoutKey || p.paragraphId !== q.paragraphId ||
          !same(p.cell,q.cell) || !same(p.path,q.path)) blocked();
    });
    let data = c.data;
    for (const cmd of local.commands) {
      if (cmd.op !== 'replace_range' && cmd.op !== 'format_range') blocked();
      const index = indexes.get(cmd.target);
      if (index === undefined || !before[index] || !after[index]) blocked();
      if (before[index].outerHTML !== after[index].outerHTML || source.paragraphs[index].text !== disk.paragraphs[index].text)
        blocked(t((index+1)+'번째 문단', 'paragraph ' + (index+1)));
      data = applyRange(data, { ...cmd, revision: ensureNative(data).revision });
    }
    return { kind: c.kind, data };
  }
  return blocked();
}
