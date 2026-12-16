import {
  PDFArray,
  PDFCheckBox,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFRawStream,
  PDFRef,
  PDFString,
  PDFTextField,
  StandardFontEmbedder,
  StandardFonts,
  decodePDFRawStream,
  defaultTextFieldAppearanceProvider,
  normalizeAppearance,
  setTextRise,
} from 'pdf-lib';
import type { PdfModel } from '../types/document';
import { embedUnicode } from './pdfUnicode';
import { revisionOf } from './nativeRich';

export type PdfOriginalItem = {
  target: string;
  page: number;
  kind: 'text' | 'fill' | 'checkbox' | 'field';
  label: string;
  value: string;
};
export interface PdfOriginalEdit {
  op: 'pdf_edit_original';
  target: string;
  revision: string;
  expectedValue: string;
  value: string;
}
export type PdfBox = { page: number; x: number; y: number; w: number; h: number };
type Patch = { start: number; end: number; value: string };
type Entry = PdfOriginalItem & { box: PdfBox; change: (value: string) => void };
const name = PDFName.of;
const literal = (val: number) => val.toFixed(4).replace(/\.?0+$/, '') || '0';
const hex = (v: number) =>
  Math.round(255 * v)
    .toString(16)
    .padStart(2, '0');
const standard = new Set(
  Object.values(StandardFonts).filter((f) => !f.includes('Symbol') && !f.includes('Zapf')),
);
const failure = '원본 PDF의 편집 위치를 다시 확인하세요.';
const tooWide = '원래 글자 영역을 벗어납니다. 내용을 줄여 주세요.';

type EmbeddedFontName = Parameters<typeof StandardFontEmbedder.for>[0];
const fontFor = (name: string) => StandardFontEmbedder.for(name as EmbeddedFontName);
// Tj emits individual glyphs without kerning pairs.
const textWidth = (font: StandardFontEmbedder, text: string, pt: number) =>
  Array.from(text).reduce((n, char) => n + font.widthOfTextAtSize(char, pt), 0);

function fitText(font: StandardFontEmbedder, value: string, pt: number, width: number, locked: boolean) {
  if (/[\r\n\t]/.test(value) || value.length > 4096) throw Error('한 줄에 들어갈 텍스트를 입력하세요.');
  let encoded;
  try {
    encoded = font.encodeText(value).toString();
  } catch {
    throw Error('원본 PDF 글꼴에 없는 글자가 들어 있습니다.');
  }
  const length = Array.from(value).length;
  const natural = textWidth(font, value, pt);
  if (!locked || natural <= width) return { size: pt, spacing: 0, encoded };
  const trim = Math.min(pt * 0.05, (natural - width) / Math.max(1, length - 1));
  const size = Math.floor((pt * 1000 * width) / (natural - trim * Math.max(0, length - 1))) / 1000;
  if (size < Math.min(7.5, pt) || size < pt * 0.8) throw Error(tooWide);
  return { size, spacing: (-trim * size) / pt, encoded };
}

function decodeText(s: string) {
  const bytes = s.startsWith('<')
    ? PDFHexString.of(s.slice(1, -1).replace(/\s/g, '')).asBytes()
    : PDFString.of(s.slice(1, -1)).asBytes();
  // Only expose text with a reversible single-byte representation.
  const value = new TextDecoder('windows-1252').decode(bytes);
  return { value, bytes };
}

function elements(doc: PDFDocument, locked: boolean, unicodeFontBytes?: Uint8Array) {
  let unicode: ReturnType<typeof embedUnicode> | undefined;
  const entries: Entry[] = [];
  const flush: Array<() => void> = [];
  const pages = doc.getPages();
  const widgets = new Map<string, number>();
  const streams = new Map<string, { stream: PDFRawStream; ref: PDFRef; page: number; shared: boolean }>();
  for (const [index, page] of pages.entries()) {
    const annots = page.node.Annots();
    for (const ref of annots?.asArray() ?? []) widgets.set(String(ref), index + 1);
    const contents = page.node.Contents();
    const refs = contents instanceof PDFArray ? contents.asArray() : [page.node.get(name('Contents'))];
    for (const ref of refs) {
      if (!(ref instanceof PDFRef)) continue;
      const existing = streams.get(ref.toString());
      if (existing) {
        existing.shared = true;
        continue;
      }
      const stream = doc.context.lookup(ref);
      if (stream instanceof PDFRawStream)
        streams.set(ref.toString(), { page: index + 1, ref, stream, shared: false });
    }
  }
  for (const { stream, ref, page, shared } of streams.values()) {
    if (
      shared ||
      stream.getContentsSize() > 4_000_000 ||
      stream.dict.keys().some((key) => !['/Length', '/Filter'].includes(String(key)))
    )
      continue;
    let raw;
    try {
      raw = decodePDFRawStream(stream).decode();
    } catch {
      continue;
    }
    if (raw.length > 8_000_000) continue;
    let content = '';
    for (let off = 0; off < raw.length; off += 8192)
      content += String.fromCharCode(...raw.subarray(off, off + 8192));
    const changes: Patch[] = [];
    const fonts = pages[page - 1].node.Resources()?.lookupMaybe(name('Font'), PDFDict);
    const add = (start: number, end: number, value: string) => {
      changes.push({ start, end, value });
    };
    // A single, balanced graphics state bounds each supported change. Skip
    // inline images, nested strings and comments instead of scanning their data.
    const tokens = Array.from(
      content.matchAll(/%[^\r\n]*|\((?:\\[\s\S]|[^()\\])*\)|<[0-9a-fA-F\s]*>|[^\s()<>[\]%]+|[\S]/g),
    );
    if (
      tokens.some((t) =>
        ['BI', 'ID', 'EI', '(', ')', '<', '>', 'BT/', 'BX', 'BDC', 'BMC', 'gs', 'Do'].includes(t[0]),
      )
    )
      continue;
    let first = -1,
      depth = 0,
      opaque = false;
    const offset = (item: RegExpMatchArray) => item.index!;
    const begin = entries.length;
    for (let k = 0; k < tokens.length; k++) {
      const op = tokens[k][0];
      if (op === 'q') {
        if (!depth) first = k;
        else opaque = true;
        depth++;
        continue;
      }
      if (op !== 'Q') {
        if (!depth && !op.startsWith('%')) {
          depth = -1;
          break;
        }
        continue;
      }
      if (--depth !== 0) continue;
      if (opaque) {
        opaque = false;
        continue;
      }
      const block = tokens.slice(first + 1, k);
      const values = block.map((v) => v[0]);
      const target = 'p' + page + '/' + ref.objectNumber + '/' + offset(tokens[first]);
      const at = (i: number) => offset(block[i]);
      const end = (i: number) => at(i) + values[i].length;
      const numbers = (i: number, count: number) => values.slice(i - count, i).map(Number);
      if (values.includes('BT')) {
        const tf = values.indexOf('Tf'),
          tm = values.indexOf('Tm'),
          tj = values.indexOf('Tj');
        const tc = values.indexOf('Tc');
        const bt = values.indexOf('BT'),
          et = values.indexOf('ET');
        if (
          bt !== 0 ||
          et !== values.length - 1 ||
          tf < 3 ||
          tf >= tm ||
          tm >= tj ||
          tm < 7 ||
          (tc === -1 ? tj !== tm + 2 : tc !== tm + 2 || tj !== tc + 2 || values.lastIndexOf('Tc') !== tc) ||
          values.lastIndexOf('Tf') !== tf ||
          values.lastIndexOf('Tm') !== tm ||
          values.lastIndexOf('Tj') !== tj ||
          values.some(
            (v) =>
              !/^(?:BT|ET|Tf|Tm|Tj|Tc|TL|T\*|rg|g|[-+.\d]+|\/[\w.-]+|<[0-9a-fA-F\s]*>|\([\s\S]*\))$/.test(
                v,
              ),
          )
        )
          continue;
        const [a, b, c, d, x, y] = numbers(tm, 6);
        if (a !== 1 || b !== 0 || c !== 0 || d !== 1 || !Number.isFinite(x + y)) continue;
        const pt = Number(values[tf - 1]),
          token = values[tj - 1];
        if (!(pt > 0) || !/^[<(]/.test(token)) continue;
        const dict = fonts?.lookupMaybe(name(values[tf - 2].slice(1)), PDFDict);
        if (
          !dict ||
          String(dict.get(name('Subtype'))) !== '/Type1' ||
          dict.has(name('ToUnicode')) ||
          dict.has(name('FontDescriptor')) ||
          dict.has(name('Widths')) ||
          !['/WinAnsiEncoding', 'undefined'].includes(String(dict.get(name('Encoding'))))
        )
          continue;
        const base = String(dict.get(name('BaseFont'))).slice(1) as StandardFonts;
        if (!standard.has(base)) continue;
        const font = fontFor(base);
        const { value, bytes } = decodeText(token);
        if (!value.trim() || (!dict.has(name('Encoding')) && /[^\x20-\x7e]/.test(value))) continue;
        try {
          if (String(font.encodeText(value).asBytes()) !== String(bytes)) continue;
        } catch {
          continue;
        }
        const width =
          textWidth(font, value, pt) +
          (tc < 0 ? 0 : Number(values[tc - 1]) * Math.max(0, value.length - 1));
        if (!(width > 0) || !Number.isFinite(width)) continue;
        entries.push({
          target,
          page,
          kind: 'text',
          value,
          label: value,
          box: { page, x: x - pt * 0.15, y: y - pt * 0.35, w: width + pt * 0.3, h: pt * 1.5 },
          change(text) {
            if (!dict.has(name('Encoding')) && /[^\x20-\x7e]/.test(text))
              throw Error('원본 글꼴 인코딩에서 지원하지 않는 글자입니다.');
            const fit = fitText(font, text, pt, width, locked);
            if (fit.size !== pt) add(at(tf - 1), end(tf - 1), literal(fit.size));
            add(
              at(tc < 0 ? tj - 1 : tc - 1),
              end(tj - 1),
              (fit.spacing ? literal(fit.spacing) + ' Tc ' : '') + fit.encoded,
            );
          },
        });
        continue;
      }
      // A solid RGB vector path. Recolour the existing paint operand only.
      const rg = values.indexOf('rg');
      if (
        rg < 3 ||
        rg !== values.lastIndexOf('rg') ||
        !['f', 'f*', 'B', 'B*'].includes(values.at(-1) ?? '') ||
        values.some((v) => !/^(?:[-+.\d]+|cm|re|m|l|h|w|rg|RG|d|\[|\]|f\*?|B\*?)$/.test(v))
      )
        continue;
      const rgb = numbers(rg, 3);
      if (rgb.some((n) => !Number.isFinite(n) || n < 0 || n > 1)) continue;
      const points: number[][] = [];
      let dx = 0,
        dy = 0,
        valid = true;
      for (const [i, t] of values.entries()) {
        if (t === 'cm') {
          const [a, b, c, d, x, y] = numbers(i, 6);
          if (a !== 1 || b || c || d !== 1) valid = false;
          dx += x;
          dy += y;
        }
        if (t === 'm' || t === 'l' || t === 're') {
          const [x, y, w = 0, h = 0] = numbers(i, t === 're' ? 4 : 2);
          points.push([dx + x, dy + y], [dx + x + w, dy + y + h]);
        }
      }
      if (!valid || !points.length || points.length > 2000) continue;
      const xs = points.map((p) => p[0]),
        ys = points.map((p) => p[1]);
      const x = Math.min(...xs),
        y = Math.min(...ys),
        w = Math.max(...xs) - x,
        h = Math.max(...ys) - y;
      if (!(w > 0 && h > 0)) continue;
      entries.push({
        target,
        page,
        kind: 'fill',
        label: '도형 채우기 (' + Math.round(x) + ', ' + Math.round(y) + ')',
        value: '#' + rgb.map(hex).join(''),
        box: { page, x, y, w, h },
        change(value) {
          if (!/^#[0-9a-f]{6}$/i.test(value)) throw Error('색상은 #RRGGBB 형식으로 입력하세요.');
          add(
            at(rg - 3),
            end(rg - 1),
            [1, 3, 5].map((n) => literal(parseInt(value.slice(n, n + 2), 16) / 255)).join(' '),
          );
        },
      });
    }
    if (depth !== 0) entries.splice(begin);
    flush.push(() => {
      if (!changes.length) return;
      let result = content;
      for (const c of changes.sort((a, b) => b.start - a.start))
        result = result.slice(0, c.start) + c.value + result.slice(c.end);
      doc.context.assign(ref, doc.context.flateStream(Uint8Array.from(result, (c) => c.charCodeAt(0))));
    });
  }
  const fields: Array<() => Promise<void>> = [];
  if (doc.catalog.has(name('AcroForm')) && !doc.getForm().hasXFA()) {
    for (const field of doc.getForm().getFields()) {
      if (field.isReadOnly()) continue;
      const children = field.acroField.getWidgets();
      if (children.length !== 1) continue;
      const widget = children[0];
      const ref = doc.context.getObjectRef(widget.dict) ?? field.ref;
      const page = widgets.get(String(ref));
      if (!page) continue;
      const { x, y, width: w, height: h } = widget.getRectangle();
      const common = {
        target: 'field/' + field.ref.objectNumber,
        page,
        label: field.getName(),
        box: { page, x, y, w, h },
      };
      if (field instanceof PDFCheckBox) {
        entries.push({
          ...common,
          kind: 'checkbox',
          value: String(field.isChecked()),
          change(v) {
            if (!['true', 'false'].includes(v)) throw Error('체크박스는 true 또는 false로 지정하세요.');
            if (v === 'true') field.check();
            else field.uncheck();
          },
        });
      } else if (
        field instanceof PDFTextField &&
        !field.isPassword() &&
        !field.isRichFormatted() &&
        !field.isMultiline() &&
        !field.isCombed()
      ) {
        const da = widget.getDefaultAppearance() ?? field.acroField.getDefaultAppearance() ?? '';
        const m = da.match(/\/([\w-]+)\s+([\d.]+)\s+Tf/);
        if (!m || !standard.has(m[1] as StandardFonts)) continue;
        const rotation = widget.getAppearanceCharacteristics()?.getRotation() ?? 0;
        const margin = ((widget.getBorderStyle()?.getWidth() ?? 0) + 1) * 2;
        const width = (rotation % 180 ? h : w) - margin;
        const height = (rotation % 180 ? w : h) - margin;
        const pt = Number(m[2]) || Math.min(height * 0.65, 12);
        if (!(width > 0 && height > 0 && pt > 0)) continue;
        entries.push({
          ...common,
          kind: 'field',
          value: field.getText() ?? '',
          change(value) {
            fields.push(async () => {
              if (/[\r\n\t]/.test(value) || value.length > 4096) throw Error('한 줄에 들어갈 텍스트를 입력하세요.');
              const original = fontFor(m[1]);
              let needsFont = false;
              try { original.encodeText(value); } catch { needsFont = true; }
              const font = needsFont
                ? (await (unicode ??= embedUnicode(doc, unicodeFontBytes)))?.(value)
                : await doc.embedFont(m[1] as StandardFonts);
              if (!font) throw Error('이 PDF 입력란에 쓸 수 있는 글꼴이 없습니다.');
              const natural = font.widthOfTextAtSize(value, pt);
              const high = font.heightAtSize(pt, { descender: false });
              const factor = locked ? Math.min(1, width / Math.max(0.01, natural), height / high) : 1;
              const size = Math.floor(pt * factor * 1000) / 1000;
              if (size < Math.max(Math.min(7.5, pt), 0.8 * pt)) throw Error(tooWide);

              // The appearance stream owns the subset. Keep both original DA
              // dictionaries valid for other editors and subsequent form edits.
              const defaults = [field.acroField.dict, widget.dict].map(dict => [dict, dict.get(name('DA'))] as const);
              field.setText(value || undefined);
              field.acroField.setDefaultAppearance(da);
              field.setFontSize(size);
              if (widget.getDefaultAppearance()) widget.setDefaultAppearance(field.acroField.getDefaultAppearance()!);
              field.updateAppearances(font, needsFont ? (textField, control, face) => {
                // pdf-lib centers the ascent only. Account for descenders so
                // final consonants aren't cut off by the widget's clip path.
                const appearance = normalizeAppearance(defaultTextFieldAppearanceProvider(textField, control, face));
                const start = appearance.normal.findIndex(op => op.toString() === 'BT');
                const descent = face.heightAtSize(size) - face.heightAtSize(size, { descender: false });
                if (start >= 0 && descent > 0) appearance.normal.splice(start + 1, 0, setTextRise(descent / 2));
                return appearance;
              } : undefined);
              for (const [dict, entry] of defaults) {
                if (entry) dict.set(name('DA'), entry);
                else dict.delete(name('DA'));
              }
            });
          },
        });
      }
    }
  }
  return {
    entries,
    async write() {
      for (const commit of flush) commit();
      for (const commit of fields) await commit();
      return doc.save({ updateFieldAppearances: false });
    },
  };
}

export function inspectPdfOriginal(doc: PDFDocument, bytes: Uint8Array) {
  const revision = revisionOf(bytes);
  if (
    doc.isEncrypted ||
    doc.catalog.has(name('Perms')) ||
    doc.context.enumerateIndirectObjects().some(([, o]) => o instanceof PDFDict && o.has(name('ByteRange')))
  ) {
    return { revision, items: [] as PdfOriginalItem[], restricted: true };
  }
  try {
    const items = elements(doc, true).entries.map(({ target, page, kind, label, value }) => ({
      target,
      page,
      kind,
      label,
      value,
    }));
    return { revision, items, restricted: false };
  } catch {
    return { revision, items: [] as PdfOriginalItem[], restricted: false };
  }
}

export function editPdfOriginal(model: PdfModel, op: PdfOriginalEdit): PdfModel {
  const src = model.original;
  const item = src?.items.find((i) => i.target === op.target);
  if (
    !src ||
    !item ||
    src.restricted ||
    op.revision !== src.revision ||
    typeof op.value !== 'string' ||
    (model.replacements?.[op.target] ?? item.value) !== op.expectedValue
  )
    throw Error(failure);
  const replacements = { ...model.replacements, [op.target]: op.value };
  if (op.value === item.value) delete replacements[op.target];
  return { ...model, replacements };
}

export async function originalPdfBytes(model: PdfModel, unicodeFontBytes?: Uint8Array) {
  const changes = Object.entries(model.replacements ?? {});
  if (!changes.length) return model.sourceBytes;
  const src = model.original;
  if (!src || src.restricted || revisionOf(model.sourceBytes) !== src.revision) throw Error(failure);
  const doc = await PDFDocument.load(model.sourceBytes, { updateMetadata: false });
  const { entries, write } = elements(doc, !!model.layoutLocked, unicodeFontBytes);
  const boxes: PdfBox[] = [];
  for (const [target, value] of changes) {
    const found = entries.find((e) => e.target === target);
    if (!found || found.value !== src.items.find((e) => e.target === target)?.value) throw Error(failure);
    found.change(value);
    boxes.push(found.box);
  }
  const bytes = await write();
  if (model.layoutLocked) {
    const { verifyPdfLayout } = await import('../platform/pdfLayout');
    await verifyPdfLayout(model.sourceBytes, bytes, boxes);
  }
  return bytes;
}
