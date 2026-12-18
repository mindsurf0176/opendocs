import { maxScanCharacters, maxScanLines, type ScanLine } from '../formats/scanLines';

function pixels(field: string) {
  const value = Number(field);
  if (!field?.trim() || !Number.isSafeInteger(value) || value < 0) throw Error('bounds');
  return value;
}

// TSV levels 1, 4 and 5 describe a page, a line box and its words respectively.
// Keep the engine's reading order and coordinates, including for multi-column pages.
export function readOcrLines(tsv: string): ScanLine[] {
  let width = 0, height = 0;
  let line: (ScanLine & { confSum?: number; confCount?: number }) | undefined;
  const lines: (ScanLine & { confSum?: number; confCount?: number })[] = [];
  for (const row of tsv.split('\n')) {
    const fields = row.split('\t');
    if (fields[0] === '1') {
      if (width) throw Error('image');
      width = pixels(fields[8]);
      height = pixels(fields[9]);
      if (!(width > 0 && height > 0)) throw Error('image');
    } else if (fields[0] === '4') {
      const [x, y, w, h] = fields.slice(6, 10).map(pixels);
      if (!width || !height || !w || !h || x+w > width || y+h > height) throw Error('bounds');
      line = { x: x / width, y: y / height, w: w / width, h: h / height, text: '', confSum: 0, confCount: 0 };
    } else if (fields[0] === '5') {
      if (!line) throw Error('line');
      const word = fields[11]?.trim();
      if (!word) continue;
      const conf = Number(fields[10]);
      // Filter obvious single-punctuation/noise artifacts below 25% confidence
      if (Number.isFinite(conf) && conf >= 0 && conf < 25 && word.length <= 2 && !/[가-힣A-Za-z0-9]/.test(word)) {
        continue;
      }
      if (!line.text) lines.push(line);
      line.text += (line.text ? ' ' : '') + word;
      if (Number.isFinite(conf) && conf >= 0) {
        line.confSum = (line.confSum ?? 0) + conf;
        line.confCount = (line.confCount ?? 0) + 1;
      }
      if (lines.length > maxScanLines || line.text.length > maxScanCharacters) throw Error('limit');
    }
  }
  return lines.map(({ confSum: _sum, confCount: _cnt, ...rest }) => rest);
}
