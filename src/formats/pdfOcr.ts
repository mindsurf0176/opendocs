import { PDFDocument, StandardFonts, beginText, concatTransformationMatrix, endText,
  popGraphicsState, pushGraphicsState, rgb, setTextRenderingMode, TextRenderingMode } from 'pdf-lib';
import { beginAnnotationLayer } from './pdf';
import { embedUnicode } from './pdfUnicode';
import { t } from '../i18n';
import { pdfResources } from '../platform/pdfResources';
import { compactText, uniquePdfText } from './pdfText';
import type { PDFPageProxy } from 'pdfjs-dist';

import { maxScanCharacters, scanLineError, type ScanLine } from './scanLines';
export type { ScanLine } from './scanLines';

export function scanScale(width: number, height: number) {
  if (!(Math.min(width, height) > 0 && Number.isFinite(width * height))) throw Error('Invalid PDF size');
  return Math.min(3, 2560 / Math.max(width, height), Math.sqrt(4000000 / (width * height)));
}

export function validateLines(lines: ScanLine[]) {
  if (scanLineError(lines) || !lines.length) {
    throw Error(t('인식한 줄의 위치나 길이를 확인할 수 없습니다.', 'Invalid scanned text or position.'));
  }
}

export async function searchableRuns(page: PDFPageProxy): Promise<ScanLine[]> {
  const view = page.getViewport({ scale: 1 });
  const content = await page.getTextContent();
  const runs: ScanLine[] = [];
  for (const item of uniquePdfText(content.items)) {
    if (!item.str.trim() || !item.width || !item.height) continue;
    const [a,b,,,x,y] = item.transform;
    const length = Math.hypot(a,b);
    if (!length) continue;
    const [left,base] = view.convertToViewportPoint(x,y);
    const [right,end] = view.convertToViewportPoint(x+a/length*item.width,y+b/length*item.width);
    const isVert = Math.abs(end - base) > Math.abs(right - left) * 1.5;
    // Skip diagonal labels unless nearly upright horizontal or vertical
    if (!isVert && Math.abs(end-base) > Math.abs(right-left)*0.15) continue;
    const h = item.height * view.scale * page.userUnit / view.height;
    if (isVert) {
      runs.push({ text: item.str, x: Math.max(0, left / view.width - h * 0.5), y: Math.min(base, end) / view.height,
        w: h, h: Math.max(0.01, Math.abs(end - base) / view.height), vertical: true });
    } else {
      runs.push({text:item.str, x:Math.min(left,right)/view.width, y:base/view.height-0.8*h,
        w:Math.abs(right-left)/view.width, h});
    }
  }
  return runs;
}

async function readRuns(bytes: Uint8Array, pageIndex: number) {
  const node = import.meta.env.SSR || import.meta.env.MODE === 'test';
  const pdfjs = node ? await import('pdfjs-dist/legacy/build/pdf.mjs') : await import('pdfjs-dist');
  let root: string | undefined;
  if (import.meta.env.SSR || import.meta.env.MODE === 'test') {
    const {createRequire} = await import('node:module');
    root = createRequire(import.meta.url).resolve('pdfjs-dist/package.json').replace(/package\.json$/, '');
  }
  const task = pdfjs.getDocument({data:Uint8Array.from(bytes), ...pdfResources(root)});
  try {
    return await searchableRuns(await (await task.promise).getPage(pageIndex+1));
  } finally {
    await task.destroy();
  }
}

// Match within the same row only. In a mixed row, keep the words from the
// scanned image even when a native PDF label is on the same baseline.
function missingText(line: ScanLine, existing: ScanLine[]): ScanLine[] {
  const near = existing.filter(run => {
    const overlap = Math.min(line.x+line.w,run.x+run.w)-Math.max(line.x,run.x);
    const dy = Math.abs(line.y+line.h/2-run.y-run.h/2);
    return overlap >= 0.55*Math.min(line.w,run.w) && dy < 0.5*Math.max(line.h,run.h);
  }).sort((a,b)=>a.x-b.x);
  if (!near.length) return [line];
  const text = compactText(line.text);
  const matches = near.map(run=>compactText(run.text));
  if (matches.includes(text) || matches.join('') === text) return [];
  // An unrelated label can overlap a line already covered by multiple runs.
  // Only remove a complete run group, never a substring of a neighbouring cell.
  for (let start=0; start<near.length; start++) {
    let part = matches[start];
    for (let end=start+1; end<near.length && part.length<text.length; end++) {
      if (!text.startsWith(part)) break;
      part += matches[end];
      if (part === text) return [];
    }
  }
  // OCR sometimes splits a single native run into separate labels.
  if (near.some((run,i) => matches[i].includes(text) && run.x <= line.x+line.w*0.1 &&
      run.x+run.w >= line.x+line.w*0.9)) return [];
  const words = [...line.text.matchAll(/\S+/gu)];
  const covered = new Set<number>();
  for (const [index,run] of near.entries()) {
    let best = -1, count = 0, distance = Infinity;
    for (let i=0; i<words.length; i++) {
      let part = '';
      for (let j=i; j<words.length && !covered.has(j); j++) {
        part += compactText(words[j][0]);
        if (!matches[index].startsWith(part)) break;
        if (part !== matches[index]) continue;
        const center = (words[i].index + words[j].index + words[j][0].length)/2;
        const delta = Math.abs(line.x+line.w*center/line.text.length-run.x-run.w/2);
        if (delta < distance) { best=i; count=j-i+1; distance=delta; }
        break;
      }
    }
    for (let j=0; j<count; j++) covered.add(best+j);
  }
  if (!covered.size) return [line];
  const parts: ScanLine[] = [];
  for (let i=0; i<words.length; i++) {
    if (covered.has(i)) continue;
    const start = words[i].index;
    while (i+1<words.length && !covered.has(i+1)) i++;
    const end = words[i].index+words[i][0].length;
    const unit = line.w/line.text.length;
    parts.push({...line,text:line.text.slice(start,end),x:line.x+start*unit,w:(end-start)*unit});
  }
  return parts;
}

export async function applyScan(bytes: Uint8Array, pageIndex: number, lines: ScanLine[],
  edits: string[], fontBytes?: Uint8Array, existing?: ScanLine[]) {
  validateLines(lines);
  if (edits.length !== lines.length || edits.some(s => typeof s !== 'string' || s.length > maxScanCharacters || /[\r\n\t]/.test(s))) {
    throw Error(t('한 줄씩 512자 이내로 입력하세요.', 'Enter up to 512 characters per line.'));
  }
  const known = [...(existing ?? await readRuns(bytes,pageIndex))];
  const pending = lines.flatMap((line,i) => {
    const changed = edits[i] !== line.text;
    const parts = changed ? [{...line,text:edits[i]}] : missingText(line,known);
    known.push(...parts.filter(part => part.text.trim()));
    return parts.map(part => ({...part,changed,i}));
  });
  if (!pending.length) return bytes.slice();
  const doc = await PDFDocument.load(bytes, { updateMetadata: false });
  const page = doc.getPage(pageIndex);
  const { width, height } = beginAnnotationLayer(page);
  const ascii = await doc.embedFont(StandardFonts.Helvetica);
  const unicode = pending.some(line => /[^ -~]/.test(line.text)) ? await embedUnicode(doc, fontBytes) : undefined;
  for (const line of pending) {
    const {text,changed,i,vertical} = line;
    const x = line.x * width, y = (1-line.y-line.h) * height;
    const w = line.w * width, h = line.h * height;
    if (changed) page.drawRectangle({ x, y, width: w, height: h, color: rgb(1,1,1) });
    if (!text.trim()) continue;
    const font = /^[ -~]+$/.test(text) ? ascii : unicode?.(text);
    if (!font) throw Error(t(`${i+1}번째 줄에 지원하지 않는 문자가 있습니다. 교정 후 다시 시도하세요.`,
      `Unsupported character on line ${i+1}. Edit the line and retry.`));
    if (vertical && h > w) {
      const size = Math.max(6, Math.min(24, w * 0.85));
      const textWidth = font.widthOfTextAtSize(text, size);
      const scaleX = textWidth > 0 ? h / textWidth : 1;
      if (!Number.isFinite(scaleX)) throw Error(t('텍스트 폭을 확인하세요.', 'Invalid text width.'));
      // Write invisible searchable vertical text rotated -90 deg down the column
      page.pushOperators(pushGraphicsState(), concatTransformationMatrix(0, -scaleX, 1, 0, x + w * 0.15, y + h),
        beginText(), setTextRenderingMode(changed ? TextRenderingMode.Fill : TextRenderingMode.Invisible), endText());
      page.drawText(text, { font, size, x: 0, y: 0, color: rgb(0,0,0) });
      page.pushOperators(popGraphicsState());
      continue;
    }
    const size = h / font.heightAtSize(1);
    const scaleX = w / font.widthOfTextAtSize(text, size);
    if (!Number.isFinite(scaleX)) throw Error(t('텍스트 폭을 확인하세요.', 'Invalid text width.'));
    const baseline = y + h - font.heightAtSize(size, { descender: false });
    page.pushOperators(pushGraphicsState(), concatTransformationMatrix(changed ? Math.min(1, scaleX) : scaleX, 0, 0, 1, x, baseline),
      beginText(), setTextRenderingMode(changed ? TextRenderingMode.Fill : TextRenderingMode.Invisible), endText());
    page.drawText(text, { font, size, x: 0, y: 0, color: rgb(0,0,0) });
    page.pushOperators(popGraphicsState());
  }
  page.pushOperators(popGraphicsState());
  return doc.save();
}
