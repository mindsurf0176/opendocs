import type { XlsxPrintHeaderFooter } from '../formats/xlsxInPlace';
import type { PrintTextRun } from './officeLayout';

export interface XlsxPageFields {
  first: boolean;
  page: number;
  pages: number;
  sheet: string;
  fileName: string;
  date: string;
  time: string;
}

type Side = 'L' | 'C' | 'R';
type Style = {
  family: string;
  size: number;
  color: string;
  bold: boolean;
  italic: boolean;
  underline: 0 | 1 | 2;
  strike: boolean;
  script: -1 | 0 | 1;
};
type Run = Style & { text: string };
const sides: Side[] = ['L', 'C', 'R'];
const defaultStyle = (): Style => ({
  family: 'Arial', size: 11, color: '#000000', bold: false, italic: false, underline: 0, strike: false, script: 0,
});

function parseRegion(raw: string, fields: XlsxPageFields): Record<Side, Run[][]> {
  // OOXML header and footer fields are ordinarily limited to 255 characters.
  const source = raw.slice(0, 4096).replace(/\r\n?/g, '\n');
  const sections = { L: [[]], C: [[]], R: [[]] } as Record<Side, Run[][]>;
  const styles = { L: defaultStyle(), C: defaultStyle(), R: defaultStyle() };
  let side: Side = 'C';
  let buffer = '';
  const line = () => sections[side][sections[side].length - 1];
  const flush = () => {
    if (buffer) line().push({ ...styles[side], text: buffer });
    buffer = '';
  };
  for (let i = 0; i < source.length; i++) {
    const ch = source[i];
    if (ch === '\n') { flush(); sections[side].push([]); continue; }
    if (ch !== '&' || i + 1 === source.length) { buffer += ch; continue; }
    const code = source[++i];
    if (code === '&') { buffer += '&'; continue; }
    if (code === 'L' || code === 'C' || code === 'R') { flush(); side = code; continue; }
    if (code === 'A') { buffer += fields.sheet; continue; }
    if (code === 'F') { buffer += fields.fileName; continue; }
    if (code === 'N') { buffer += fields.pages; continue; }
    if (code === 'D') { buffer += fields.date; continue; }
    if (code === 'T') { buffer += fields.time; continue; }
    if (code === 'P') {
      const offset = /^[+-]\d{1,6}/.exec(source.slice(i + 1))?.[0] ?? '';
      buffer += fields.page + Number(offset);
      i += offset.length;
      continue;
    }
    // OOXML &Z is the source directory; don't put a local path in the exported document.
    // &G uses separate VML image relationships and is intentionally left out.
    if (code === 'G' || code === 'Z' || code === 'O' || code === 'H') continue;
    flush();
    const style = styles[side];
    if (code === '"') {
      const end = source.indexOf('"', i + 1);
      if (end < 0) break;
      const font = source.slice(i + 1, end);
      const comma = font.lastIndexOf(',');
      const rawFamily = (comma < 0 ? font : font.slice(0, comma)).trim();
      const family = Array.from(rawFamily).filter((ch) => ch !== '"' && ch !== '\\' && ch.charCodeAt(0) >= 0x20).join('');
      const face = comma < 0 ? '' : font.slice(comma + 1);
      if (family) style.family = family === '-' ? 'Arial' : family;
      if (face) { style.bold = /bold|heavy/i.test(face); style.italic = /italic|oblique/i.test(face); }
      i = end;
    } else if (/\d/.test(code)) {
      const size = /^\d+(?:\.\d+)?/.exec(source.slice(i))![0];
      style.size = Math.max(1, Math.min(100, Number(size)));
      i += size.length - 1;
    } else if (code === 'K') {
      const value = source.slice(i + 1, i + 7);
      if (value.length === 6 && /^[\da-f]{6}$/i.test(value)) { style.color = `#${value}`; i += 6; }
      else if (/^\d{2}[+-]\d{3}$/.test(value)) i += 6; // themed colors require the workbook theme and tint tables
    } else if (code === 'B') style.bold = !style.bold;
    else if (code === 'I') style.italic = !style.italic;
    else if (code === 'U') style.underline = style.underline === 1 ? 0 : 1;
    else if (code === 'E') style.underline = style.underline === 2 ? 0 : 2;
    else if (code === 'S') style.strike = !style.strike;
    else if (code === 'X') style.script = style.script === 1 ? 0 : 1;
    else if (code === 'Y') style.script = style.script === -1 ? 0 : -1;
    else buffer += `&${code}`;
  }
  flush();
  return sections;
}

interface PageMargins {
  widthPt: number; heightPt: number;
  left: number; right: number; top: number; bottom: number; header: number; footer: number;
}

type MeasuredRun = { run: Run; font: string; size: number; width: number };

/** Draw saved Excel text in the header/footer margins and return the same text in page points. */
export function drawXlsxHeaderFooter(
  ctx: CanvasRenderingContext2D,
  options: XlsxPrintHeaderFooter,
  paper: PageMargins,
  fields: XlsxPageFields,
  pixelsPerPt: number,
  documentScale: number,
): PrintTextRun[] {
  const first = fields.first && options.differentFirst;
  const even = fields.page % 2 === 0 && options.differentOddEven;
  const header = first ? options.firstHeader : even ? options.evenHeader : options.oddHeader;
  const footer = first ? options.firstFooter : even ? options.evenFooter : options.oddFooter;
  const scale = options.scaleWithDoc ? documentScale : 1;
  const left = options.alignWithMargins ? paper.left : 0;
  const right = paper.widthPt - (options.alignWithMargins ? paper.right : 0);
  const width = right - left;
  const result: PrintTextRun[] = [];
  ctx.save();
  try {
    ctx.scale(pixelsPerPt, pixelsPerPt);
    ctx.textAlign = 'left';
    ctx.textBaseline = 'alphabetic';
    const drawRegion = (raw: string, top: number, bottom: number, atBottom: boolean) => {
      if (!raw || top >= bottom || width <= 0) return;
      ctx.save();
      ctx.beginPath();
      ctx.rect(left, top, width, bottom - top);
      ctx.clip();
      const sections = parseRegion(raw, fields);
      for (const side of sides) {
        const lines = sections[side].map((runs) => {
          let height = 0;
          let advance = 0;
          const measured: MeasuredRun[] = [];
          for (const run of runs) {
            const size = run.size * scale * (run.script ? 0.66 : 1);
            const font = `${run.italic ? 'italic ' : ''}${run.bold ? 'bold ' : ''}${size}px "${run.family}", Arial, sans-serif`;
            ctx.font = font;
            const width = ctx.measureText(run.text).width;
            advance += width;
            height = Math.max(height, run.size * scale * 1.28);
            measured.push({ run, font, width, size });
          }
          return { measured, advance, height: height || 11 * scale * 1.28 };
        });
        let lineTop = atBottom ? Math.max(top, bottom - lines.reduce((total, line) => total + line.height, 0)) : top;
        for (const line of lines) {
          if (lineTop + line.height > bottom + 1e-6) break;
          let x = side === 'L' ? left : side === 'C' ? left + (width - line.advance) / 2 : right - line.advance;
          for (const { run, font, width: advance, size } of line.measured) {
            if (x >= right) break;
            if (advance > 0 && x + advance > left) {
              ctx.font = font;
              ctx.fillStyle = run.color;
              const baseline = lineTop + line.height * 0.8 - run.script * run.size * scale * 0.22;
              let text = run.text;
              let start = x;
              let end = x + advance;
              if (start < left || end > right) {
                // Drop whole glyphs at the paper boundary rather than exporting hidden text.
                const glyphs = Array.from(text);
                while (glyphs.length && start < left) start += ctx.measureText(glyphs.shift()!).width;
                while (glyphs.length && end > right) end -= ctx.measureText(glyphs.pop()!).width;
                text = glyphs.join('');
                end = Math.min(right, start + ctx.measureText(text).width);
              }
              if (text && end > start) {
                ctx.fillText(text, start, baseline);
                if (run.underline) {
                  ctx.fillRect(start, baseline + size * 0.07, end - start, size * 0.06);
                  if (run.underline === 2) ctx.fillRect(start, baseline + size * 0.19, end - start, size * 0.06);
                }
                if (run.strike) ctx.fillRect(start, baseline - size * 0.27, end - start, size * 0.06);
                result.push({ text, x: start, y: baseline - size * 0.83, width: end - start, height: size });
              }
            }
            x += advance;
          }
          lineTop += line.height;
        }
      }
      ctx.restore();
    };
    drawRegion(header, paper.header, paper.top, false);
    drawRegion(footer, paper.heightPt - paper.bottom, paper.heightPt - paper.footer, true);
  } finally {
    ctx.restore();
  }
  return result;
}
