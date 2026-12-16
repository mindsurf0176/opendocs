import CFB from 'cfb';
import type { HwpDocument } from '@rhwp/core';
import type { RichDocumentModel } from '../types/document';
import { ensureRhwpReady } from '../platform/rhwpRenderer';
import { sourceKey, type HangulSource } from '../platform/hangulSession';
import { advanceRevision, checkRange, nativeDocument, revisionOf, type ParagraphAnchor, type RunStyle } from './nativeRich';

type CellPath = HangulSource['cellPath'];
interface Table { section: number; para: number; path: CellPath; control: number }
interface Cell { row: number; col: number; rowSpan: number; colSpan: number }
interface Shape { startOffset: number; endOffset: number; charShapeId: number }
interface Style {
  charShapeId: number;
  bold: boolean; italic: boolean; underline: boolean; strikethrough: boolean;
  fontSize: number; textColor: string; shadeColor: string; spacings: number[];
}

function archive(bytes: Uint8Array) {
  const file = CFB.read(bytes, { type: 'array' });
  const content = CFB.find(file, '/FileHeader')?.content;
  if (!content || content.length < 40) throw Error('HWP 문서 머리 정보가 없습니다.');
  const header = new Uint8Array(content);
  if (new TextDecoder().decode(header.subarray(0, 17)) !== 'HWP Document File') throw Error('HWP 5 문서가 아닙니다.');
  const flags = new DataView(header.buffer).getUint32(36, true);
  if (flags & 0x06) throw Error('암호 또는 배포용 HWP 문서는 직접 저장할 수 없습니다.');
  return file;
}

/** A reconstructed CFB can reorder streams. Auxiliary streams, including
 * attachments and unknown extensions, must survive byte-for-byte. */
function verifyStreams(before: ReturnType<typeof archive>, bytes: Uint8Array) {
  const after = archive(bytes);
  const byName = new Map(after.FullPaths.map((path, i) => [path, after.FileIndex[i]]));
  before.FullPaths.forEach((path, index) => {
    const entry = before.FileIndex[index];
    if (entry.type !== 2 || /^[^/]+\/(BodyText\/Section\d+|DocInfo|PrvText|PrvImage|RhwpLineSegTags)$/i.test(path)) return;
    const data = byName.get(path)?.content;
    if (!data || data.length !== entry.content.length || !data.every((b, i) => b === entry.content[i]))
      throw Error('HWP 원본 부가 데이터가 달라져 저장을 중단했습니다.');
  });
}

function position(sectionIndex: number, paragraphIndex: number, cellPath: CellPath = []): HangulSource {
  return { sectionIndex, paragraphIndex, cellPath, charOffset: 0 };
}

/** The rhwp model uses Unicode scalar offsets and one outer body paragraph
 * followed by a path of physical cell addresses, even for nested tables. */
function paragraph(doc: HwpDocument, pos: HangulSource) {
  const { sectionIndex: s, paragraphIndex: p, cellPath } = pos;
  const path = cellPath.length ? JSON.stringify(cellPath) : '';
  const length = path ? doc.getCellParagraphLengthByPath(s, p, path) : doc.getParagraphLength(s, p);
  const text = path ? doc.getTextInCellByPath(s, p, path, 0, length) : doc.getTextRange(s, p, 0, length);
  const shapes = JSON.parse(path ? doc.getCharShapeRunsInCellByPath(s, p, path, 0, length)
    : doc.getCharShapeRuns(s, p, 0, length)) as Shape[];
  const styleAt = (offset: number): Style => JSON.parse(path
    ? doc.getCellCharPropertiesAtByPath(s, p, path, offset)
    : doc.getCharPropertiesAt(s, p, offset));
  return { s, p, path, text, shapes, styleAt };
}

function markedText(raw: string, props: Style) {
  let text = raw.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
  const css = ['font-size: ' + props.fontSize / 100 + 'pt'];
  if (/^#[0-9a-f]{6}$/i.test(props.textColor) && props.textColor !== '#000000') css.push('color: ' + props.textColor);
  if (props.spacings[0] && props.spacings.every(v => v === props.spacings[0]))
    css.push('letter-spacing: ' + props.spacings[0] * props.fontSize / 10000 + 'pt');
  text = '<span style="' + css.join('; ') + '">' + text + '</span>';
  if (props.bold) text = '<strong>' + text + '</strong>';
  if (props.italic) text = '<em>' + text + '</em>';
  if (props.underline) text = '<u>' + text + '</u>';
  if (props.strikethrough) text = '<s>' + text + '</s>';
  if (props.shadeColor.toLowerCase() === '#ffff00') text = '<mark>' + text + '</mark>';
  return text;
}

function inspect(doc: HwpDocument) {
  const paragraphs: ParagraphAnchor[] = [];
  const positions = new Map<string, HangulSource>();
  const tables = new Map<string, Table[]>();
  const geometry: string[] = [];
  const styles = new Map<number, Style>();
  const fingerprints = new Map<string, string>();
  const fields = doc.getFieldList();
  const protectedFields = new Set<string>();
  for (const { location } of JSON.parse(fields)) {
    if (!location || !Array.isArray(location.path)) continue;
    const path = location.path.map((step: { controlIndex: number; cellIndex: number; paraIndex: number }) =>
      ({ controlIndex: step.controlIndex, cellIndex: step.cellIndex, cellParaIndex: step.paraIndex }));
    protectedFields.add(sourceKey(position(location.sectionIndex, location.paraIndex, path)));
  }
  const controls = JSON.parse(doc.getControls()) as { ctrlId:string; list:number; para:number }[];
  const protectedBody = new Set(controls.filter(c => c.list === 0 &&
    !['secd', 'cold', 'head', 'foot'].includes(c.ctrlId)).map(c => c.para));
  for (const t of JSON.parse(doc.getControlCodes('["표"]')) as Table[]) {
    if (t.path.some(step => 'area' in step && step.area !== 'cell')) continue;
    const key = sourceKey(position(t.section, t.para, t.path));
    tables.set(key, [...tables.get(key) ?? [], t]);
  }
  function renderTable(t: Table, locked: boolean): string {
    const { section: s, para: p, control: controlIndex } = t;
    const tablePath = JSON.stringify([...t.path, { controlIndex }]);
    const { cellCount, rowCount } = JSON.parse(doc.getTableDimensionsByPath(s, p, tablePath));
    const rows = Array.from({ length: rowCount }, () => [] as string[]);
    for (let cellIndex = 0; cellIndex < cellCount; cellIndex++) {
      const path = [...t.path, { controlIndex, cellIndex, cellParaIndex: 0 }];
      const encoded = JSON.stringify(path);
      const info = JSON.parse(doc.getCellInfoByPath(s, p, encoded)) as Cell;
      const properties = doc.getCellPropertiesByPath(s, p, encoded, cellIndex);
      const { width, height, cellProtect, isHeader, textDirection, fieldName } = JSON.parse(properties);
      geometry.push(JSON.stringify(info), properties);
      const cell = { row: info.row, col: info.col, widthPt: width / 100, heightPt: height / 100 };
      const count = doc.getCellParagraphCountByPath(s, p, encoded);
      let inner = '';
      for (let i = 0; i < count; i++) {
        const cellPath = [...t.path, { controlIndex, cellIndex, cellParaIndex: i }];
        inner += renderParagraph(position(s, p, cellPath), locked || cellProtect || !!fieldName || !!textDirection, cell);
      }
      const tag = isHeader ? 'th' : 'td';
      const spans = (info.rowSpan > 1 ? ' rowspan="' + info.rowSpan + '"' : '') +
        (info.colSpan > 1 ? ' colspan="' + info.colSpan + '"' : '');
      rows[info.row].push('<' + tag + spans + '>' + inner + '</' + tag + '>');
    }
    return '<table><tbody>' + rows.map(row => '<tr>' + row.join('') + '</tr>').join('') + '</tbody></table>';
  }
  function renderParagraph(pos: HangulSource, protectedCell: boolean, cell?: ParagraphAnchor['cell']): string {
    const key = sourceKey(pos);
    const children = tables.get(key) ?? [];
    const { s, p, text, shapes, styleAt, path: cellPath } = paragraph(doc, pos);
    let html = '';
    if (text || !children.length) {
      const part = 'BodyText/Section' + s;
      const path = key.split('/').slice(1).map(Number);
      const id = part + '#' + path.join('.');
      const chars = Array.from(text);
      const locked = !!protectedCell || protectedFields.has(key) || children.length > 0 || (!cell && protectedBody.has(p)) ||
        chars.some(c => c.charCodeAt(0) < 32);
      if (positions.has(id)) throw Error('HWP 원본 문단 주소가 중복됩니다.');
      positions.set(id, pos);
      paragraphs.push({ id, part, path, text, layoutKey: key, locked, cell });
      const props = cellPath ? doc.getCellParaPropertiesAtByPath(s, p, cellPath) : doc.getParaPropertiesAt(s, p);
      geometry.push(props);
      const { alignment } = JSON.parse(props);
      const align = ['center', 'right', 'justify'].includes(alignment) ? ' style="text-align: ' + alignment + '"' : '';
      const runs = shapes.map(run => {
        let style = styles.get(run.charShapeId);
        if (!style) {
          style = styleAt(run.startOffset);
          styles.set(run.charShapeId, style);
        }
        return markedText(chars.slice(run.startOffset, run.endOffset).join(''), style);
      });
      html = '<p' + align + '>' + runs.join('') + '</p>';
      fingerprints.set(id, JSON.stringify([text, shapes]));
    }
    return html + children.map(t => renderTable(t, protectedCell)).join('');
  }
  const blocks: string[] = [];
  for (let s = 0; s < doc.getSectionCount(); s++) {
    geometry.push(doc.getPageDef(s));
    for (let p = 0; p < doc.getParagraphCount(s); p++) blocks.push(renderParagraph(position(s, p), false));
  }
  const headers = JSON.parse(doc.getHeaderFooterList(0, true, 0)).items as {
    sectionIdx: number; isHeader: boolean; applyTo: number;
  }[];
  const parts = headers.map(h => JSON.parse(doc.getHeaderFooter(h.sectionIdx, h.isHeader, h.applyTo)));
  const headerText: string | undefined = parts.find(p => p.kind === 'header')?.text;
  const footerText: string | undefined = parts.find(p => p.kind === 'footer')?.text;
  const structure = JSON.stringify([geometry, controls.map(c => [c.ctrlId, c.list, c.para]), parts, fields]);
  return { html: blocks.join('\n') || '<p></p>', paragraphs, positions, structure, headerText, footerText, fingerprints, styles };
}

export async function parseNativeHwp(bytes: Uint8Array): Promise<RichDocumentModel> {
  archive(bytes);
  const { HwpDocument } = await ensureRhwpReady();
  const doc = new HwpDocument(bytes);
  try {
    const { html, paragraphs, headerText, footerText } = inspect(doc);
    return {
      originalFormat: 'hwp', originalBytes: new Uint8Array(bytes), html, headerText, footerText, warnings: [],
      native: nativeDocument(bytes, paragraphs, html),
    };
  } finally { doc.free(); }
}

function requireSuccess(raw: string) {
  if (JSON.parse(raw).ok !== true) throw Error('한글 엔진이 원본 변경을 적용하지 못했습니다.');
}

function styleProps(style: RunStyle, existing: Style) {
  const props: Partial<Style> = {};
  if (style.bold != null) props.bold = style.bold;
  if (style.italic != null) props.italic = style.italic;
  if (style.underline != null) props.underline = style.underline;
  if (style.strike != null) props.strikethrough = style.strike;
  if (style.highlight != null) props.shadeColor = style.highlight ? '#ffff00' : '#ffffff';
  if (style.color !== undefined) props.textColor = style.color?.toLowerCase() ?? '#000000';
  if (style.fontSize !== undefined) props.fontSize = Math.round((style.fontSize ?? 10) * 100);
  if (style.letterSpacing !== undefined) {
    // HWP stores a percentage of character size for each of its seven scripts.
    const percent = Math.round((style.letterSpacing ?? 0) * 10000 / (props.fontSize ?? existing.fontSize));
    if (percent < -50 || percent > 50) throw Error('HWP에서 지원하는 자간 범위를 벗어났습니다.');
    props.spacings = Array(7).fill(percent);
  }
  return props;
}

function replace(doc: HwpDocument, at: HangulSource, start: number, end: number, text: string) {
  const { s, p, path, shapes, styleAt } = paragraph(doc, at);
  const donor = start === end ? Math.max(0, start - 1) : start;
  const style = shapes.find(r => r.startOffset <= donor && donor < r.endOffset) ?? styleAt(donor);
  if (end > start) requireSuccess(path ? doc.deleteTextInCellByPath(s, p, path, start, end - start)
    : doc.deleteText(s, p, start, end - start));
  if (text) {
    requireSuccess(path ? doc.insertTextInCellByPath(s, p, path, start, text) : doc.insertText(s, p, start, text));
    // Removing the complete contents of a styled run makes the engine inherit
    // its neighbour. Restore the original shape on just the inserted text.
    if (style) {
      const to = start + Array.from(text).length;
      requireSuccess(path ? doc.setCharShapeIdInCellByPath(s, p, path, start, to, style.charShapeId)
        : doc.setCharShapeId(s, p, start, to, style.charShapeId));
    }
  }
}

function format(doc: HwpDocument, at: HangulSource, start: number, end: number, style: RunStyle) {
  const { s, p, path, shapes, styleAt } = paragraph(doc, at);
  for (const run of shapes) {
    const from = Math.max(run.startOffset, start);
    const to = Math.min(run.endOffset, end);
    if (from >= to) continue;
    const props = styleProps(style, styleAt(from));
    const json = JSON.stringify(props);
    requireSuccess(path ? doc.applyCharFormatInCellByPath(s, p, path, from, to, json)
      : doc.applyCharFormat(s, p, from, to, json));
    const applied = styleAt(from);
    for (const k of Object.keys(props) as (keyof Style)[]) {
      if (JSON.stringify(applied[k]) !== JSON.stringify(props[k])) throw Error('HWP 서식 적용을 검증하지 못했습니다.');
    }
  }
}

function checkSurroundingStyles(before: Shape[], after: Shape[], start: number, end: number, inserted: number) {
  const slice = (runs: Shape[], left: number, right: number) => runs.flatMap(run => {
    const from = Math.max(run.startOffset, left);
    const to = Math.min(run.endOffset, right);
    return from < to ? [[from - left, to - left, run.charShapeId]] : [];
  });
  if (JSON.stringify(slice(before, 0, start)) !== JSON.stringify(slice(after, 0, start)) ||
      JSON.stringify(slice(before, end, Infinity)) !== JSON.stringify(slice(after, start + inserted, Infinity))) {
    throw Error('HWP 편집 범위 밖의 글자 서식이 달라졌습니다.');
  }
}

/** Replay the recorded ranges on a private instance. No intermediate HWPX
 * package or HTML serializer participates in the binary save path. */
export async function serializeNativeHwp(model: RichDocumentModel): Promise<{ bytes: Uint8Array; log: string[] } | null> {
  const { originalBytes, native } = model;
  if (model.originalFormat !== 'hwp' || !originalBytes || !native || native.unsupported ||
      model.html !== native.projection || revisionOf(originalBytes) !== native.baseRevision) return null;
  if (model.originalBaseline && (model.headerText !== model.originalBaseline.headerText ||
      model.footerText !== model.originalBaseline.footerText)) return null;
  const { HwpDocument } = await ensureRhwpReady();
  const doc = new HwpDocument(originalBytes);
  try {
    const before = inspect(doc);
    if (before.headerText !== model.headerText || before.footerText !== model.footerText) return null;
    let revision = native.baseRevision;
    const log: string[] = [];
    const changed = new Set<string>();
    const anchors = new Map(before.paragraphs.map(p => [p.id, p]));
    for (const cmd of native.commands) {
      if (cmd.revision !== revision || (cmd.op !== 'replace_range' && cmd.op !== 'format_range')) return null;
      const pos = before.positions.get(cmd.target);
      const anchor = anchors.get(cmd.target);
      if (!pos || !anchor || anchor.locked || (model.formMode && !anchor.cell)) return null;
      const { text, shapes } = paragraph(doc, pos);
      checkRange(text, cmd);
      const start = Array.from(text.slice(0, cmd.start)).length;
      const end = start + Array.from(cmd.expectedText).length;
      if (cmd.op === 'replace_range') replace(doc, pos, start, end, cmd.text);
      else format(doc, pos, start, end, cmd.style);
      const inserted = cmd.op === 'replace_range' ? Array.from(cmd.text).length : end - start;
      checkSurroundingStyles(shapes, paragraph(doc, pos).shapes, start, end, inserted);
      changed.add(cmd.target);
      revision = advanceRevision(revision, cmd);
      log.push('hwp ' + cmd.op + ' ' + cmd.target);
    }
    if (revision !== native.revision) return null;
    if (!log.length) return { bytes: originalBytes, log: ['hwp: no changes'] };
    const edited = inspect(doc);
    if (edited.structure !== before.structure || edited.paragraphs.length !== native.paragraphs.length ||
        before.paragraphs.some(p => !changed.has(p.id) && before.fingerprints.get(p.id) !== edited.fingerprints.get(p.id)) ||
        [...before.styles].some(([id, style]) => edited.styles.has(id) &&
          JSON.stringify(style) !== JSON.stringify(edited.styles.get(id))) ||
        edited.paragraphs.some((p, i) => p.id !== native.paragraphs[i].id || p.text !== native.paragraphs[i].text))
      throw Error('HWP 본문 또는 표 구조가 달라져 저장을 중단했습니다.');
    const result = doc.exportHwpWithReport();
    try {
      const report = JSON.parse(result.contentLoss());
      if (report.outputFormat !== 'hwp' || report.count !== 0 || report.losses?.length !== 0)
        throw Error('한글 엔진이 HWP 내용 손실을 감지해 저장을 중단했습니다.');
      const bytes = result.takeBytes();
      verifyStreams(archive(originalBytes), bytes);
      const reopened = new HwpDocument(bytes);
      try {
        const saved = inspect(reopened);
        if (doc.pageCount() !== reopened.pageCount() || saved.structure !== edited.structure ||
            JSON.stringify([...saved.styles]) !== JSON.stringify([...edited.styles]) ||
            JSON.stringify([...saved.fingerprints]) !== JSON.stringify([...edited.fingerprints]) ||
            saved.html !== edited.html || JSON.stringify(saved.paragraphs) !== JSON.stringify(edited.paragraphs))
          throw Error('HWP 저장본을 다시 열었을 때 문서 구조나 서식이 달라졌습니다.');
        return { bytes, log: [...log, 'hwp: verified binary round trip'] };
      } finally { reopened.free(); }
    } finally { result.free(); }
  } finally { doc.free(); }
}
