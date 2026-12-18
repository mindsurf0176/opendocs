import CFB from 'cfb';
import pako from 'pako';
import type { RichDocumentModel } from '../types/document';

const HWPTAG_PARA_TEXT = 67;
const HWPTAG_LIST_HEADER = 72;
const HWPTAG_TABLE = 77;

// HWP 5.0 extended control characters (occupy 8 UTF-16 code units = 16 bytes total)
const EXTENDED_CONTROLS = new Set([1, 2, 3, 11, 12, 14, 15, 16, 17, 18, 21, 22, 23]);
// HWP 5.0 inline control characters (also occupy 8 UTF-16 code units = 16 bytes total)
const INLINE_CONTROLS = new Set([4, 5, 6, 7, 8, 9, 19, 20]);

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function decodeHwpParaText(data: Uint8Array): string {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  let out = '';
  let offset = 0;

  while (offset + 1 < data.byteLength) {
    const code = view.getUint16(offset, true);
    if (EXTENDED_CONTROLS.has(code) || INLINE_CONTROLS.has(code)) {
      if (code === 9) {
        out += '\t';
      }
      offset += 16;
      continue;
    }

    offset += 2;
    if (code === 0 || code === 13) continue;
    if (code === 10) {
      out += '\n';
      continue;
    }
    if (code === 24) {
      out += '-';
      continue;
    }
    if (code === 30 || code === 31) {
      out += ' ';
      continue;
    }
    if (code < 32) continue;
    out += String.fromCharCode(code);
  }

  return out;
}

interface HwpRecord {
  tagId: number;
  level: number;
  data: Uint8Array;
}

function readRecords(sectionBytes: Uint8Array): HwpRecord[] {
  const records: HwpRecord[] = [];
  const view = new DataView(
    sectionBytes.buffer,
    sectionBytes.byteOffset,
    sectionBytes.byteLength,
  );
  let offset = 0;

  while (offset + 4 <= sectionBytes.byteLength) {
    const header = view.getUint32(offset, true);
    offset += 4;
    const tagId = header & 0x3ff;
    const level = (header >>> 10) & 0x3ff;
    let size = (header >>> 20) & 0xfff;
    if (size === 0xfff) {
      if (offset + 4 > sectionBytes.byteLength) throw Error('HWP 본문 레코드 길이가 잘렸습니다.');
      size = view.getUint32(offset, true);
      offset += 4;
    }
    if (offset + size > sectionBytes.byteLength) throw Error('HWP 본문 레코드가 잘렸습니다.');
    records.push({
      tagId,
      level,
      data: sectionBytes.subarray(offset, offset + size),
    });
    offset += size;
  }

  if (offset !== sectionBytes.byteLength || !records.length) throw Error('HWP 본문 레코드가 없거나 잘렸습니다.');
  return records;
}

interface HwpTableCell {
  row: number;
  col: number;
  rowSpan: number;
  colSpan: number;
  paragraphs: string[];
}

function renderSectionRecordsToHtml(records: HwpRecord[]): string[] {
  const htmlBlocks: string[] = [];
  let i = 0;

  while (i < records.length) {
    const rec = records[i];

    // Table block (HWPTAG_TABLE followed by HWPTAG_LIST_HEADER per cell at same/higher level)
    if (rec.tagId === HWPTAG_TABLE && rec.data.byteLength >= 8) {
      const tblView = new DataView(rec.data.buffer, rec.data.byteOffset, rec.data.byteLength);
      const rowCount = tblView.getUint16(4, true);
      const colCount = tblView.getUint16(6, true);
      const tableLevel = rec.level;

      const cells: HwpTableCell[] = [];
      let currentCell: HwpTableCell | null = null;
      let j = i + 1;

      while (j < records.length && records[j].level >= tableLevel) {
        const sub = records[j];
        if (sub.tagId === HWPTAG_LIST_HEADER && sub.level === tableLevel) {
          // Cell list header: after 6-byte list header + 2-byte attr, cell addr/span at offset 8
          // col(2), row(2), colSpan(2), rowSpan(2) in standard HWP 5.0 table cell properties
          let col = cells.length % Math.max(1, colCount);
          let row = Math.floor(cells.length / Math.max(1, colCount));
          let colSpan = 1;
          let rowSpan = 1;
          if (sub.data.byteLength >= 16) {
            const cv = new DataView(sub.data.buffer, sub.data.byteOffset, sub.data.byteLength);
            const parsedCol = cv.getUint16(8, true);
            const parsedRow = cv.getUint16(10, true);
            const parsedColSpan = cv.getUint16(12, true);
            const parsedRowSpan = cv.getUint16(14, true);
            if (parsedCol < 256 && parsedRow < 2000) {
              col = parsedCol;
              row = parsedRow;
              colSpan = Math.max(1, Math.min(64, parsedColSpan || 1));
              rowSpan = Math.max(1, Math.min(256, parsedRowSpan || 1));
            }
          }
          currentCell = { row, col, rowSpan, colSpan, paragraphs: [] };
          cells.push(currentCell);
        } else if (sub.tagId === HWPTAG_PARA_TEXT && currentCell) {
          currentCell.paragraphs.push(decodeHwpParaText(sub.data));
        } else if (sub.tagId === HWPTAG_TABLE && sub.level === tableLevel) {
          break;
        }
        j++;
      }

      if (cells.length > 0 && rowCount > 0) {
        const rowsByIdx = new Map<number, HwpTableCell[]>();
        for (const c of cells) {
          const list = rowsByIdx.get(c.row) ?? [];
          list.push(c);
          rowsByIdx.set(c.row, list);
        }
        const sortedRowKeys = Array.from(rowsByIdx.keys()).sort((a, b) => a - b);
        const trHtml = sortedRowKeys
          .map((rKey, rPos) => {
            const rowCells = (rowsByIdx.get(rKey) ?? []).sort((a, b) => a.col - b.col);
            const tag = rPos === 0 ? 'th' : 'td';
            const cellsHtml = rowCells
              .map((cell) => {
                const attrs: string[] = [];
                if (cell.colSpan > 1) attrs.push(`colspan="${cell.colSpan}"`);
                if (cell.rowSpan > 1) attrs.push(`rowspan="${cell.rowSpan}"`);
                const attrStr = attrs.length > 0 ? ` ${attrs.join(' ')}` : '';
                const inner =
                  cell.paragraphs
                    .map((p) => `<p>${escapeHtml(p).replace(/\n/g, '<br />')}</p>`)
                    .join('') || '<p></p>';
                return `<${tag}${attrStr}>${inner}</${tag}>`;
              })
              .join('');
            return `<tr>${cellsHtml}</tr>`;
          })
          .join('');
        htmlBlocks.push(`<table><tbody>${trHtml}</tbody></table>`);
        i = j;
        continue;
      }
    }

    if (rec.tagId === HWPTAG_PARA_TEXT) {
      const text = decodeHwpParaText(rec.data);
      const escaped = escapeHtml(text).replace(/\n/g, '<br />');
      htmlBlocks.push(`<p>${escaped}</p>`);
    }

    i++;
  }

  return htmlBlocks;
}

/**
 * Parses legacy binary HWP 5.x (OLE2/CFB) documents client-side into editable HTML,
 * including body paragraphs and structured tables with merged cells.
 */
export function parseLegacyHwp(bytes: Uint8Array): RichDocumentModel {
  const warnings: string[] = [
    'HWP 원본에서 편집 위치를 확인할 수 없어 읽기 전용으로 열었습니다.',
  ];

  const cfb = CFB.read(bytes, { type: 'array' });
  const headerEntry = CFB.find(cfb, '/FileHeader');
  if (!headerEntry || !headerEntry.content) {
    throw new Error('유효한 HWP 5.x 바이너리 파일이 아닙니다 (FileHeader 없음).');
  }

  const headerBytes = new Uint8Array(headerEntry.content as Uint8Array);
  const sig = new TextDecoder('ascii').decode(headerBytes.subarray(0, 17));
  if (!sig.startsWith('HWP Document File')) {
    throw new Error('지원하지 않는 HWP 파일 헤더입니다.');
  }

  if (headerBytes.length < 40) throw Error('HWP 파일 머리 정보가 잘렸습니다.');
  const headerView = new DataView(
    headerBytes.buffer,
    headerBytes.byteOffset,
    headerBytes.byteLength,
  );
  const flags = headerView.getUint32(36, true);
  const isCompressed = Boolean(flags & 0x01);
  const isEncrypted = Boolean(flags & 0x02);
  const isDistribution = Boolean(flags & 0x04);

  if (isEncrypted) {
    throw new Error('암호로 보호된 HWP 파일은 복호화할 수 없습니다.');
  }
  if (isDistribution) {
    warnings.push('배포용 문서 플래그가 감지되어 일부 텍스트 추출이 제한될 수 있습니다.');
  }

  const sectionEntries = cfb.FullPaths.map((fullPath, idx) => ({
    fullPath,
    entry: cfb.FileIndex[idx],
  }))
    .filter(({ fullPath }) => /\/BodyText\/Section\d+$/i.test(fullPath))
    .sort((a, b) => {
      const na = Number(a.fullPath.match(/Section(\d+)$/i)?.[1] ?? 0);
      const nb = Number(b.fullPath.match(/Section(\d+)$/i)?.[1] ?? 0);
      return na - nb;
    });

  const htmlBlocks: string[] = [];

  if (!sectionEntries.length || sectionEntries.some(({ fullPath, entry }, i) =>
    !fullPath.toLowerCase().endsWith('/section' + i) || !entry.content?.length))
    throw Error('HWP 본문 구역을 읽을 수 없습니다. 원본 앱에서 HWPX로 다시 저장해 주세요.');
  for (const { entry } of sectionEntries) {
    const raw = new Uint8Array(entry.content as Uint8Array);
    let streamBytes = raw;
    if (isCompressed) {
      try {
        streamBytes = pako.inflateRaw(raw);
      } catch {
        streamBytes = pako.inflate(raw);
      }
    }
    const records = readRecords(streamBytes);
    htmlBlocks.push(...renderSectionRecordsToHtml(records));
  }

  // Extract embedded BinData images (PNG / JPEG / GIF) from OLE2 container
  const binEntries = cfb.FullPaths.map((fullPath, idx) => ({
    fullPath,
    entry: cfb.FileIndex[idx],
  })).filter(({ fullPath }) => /\/BinData\/[^/]+$/i.test(fullPath));

  for (const { fullPath, entry } of binEntries) {
    if (!entry.content) continue;
    const raw = new Uint8Array(entry.content as Uint8Array);
    let imgBytes = raw;
    if (isCompressed) {
      try {
        imgBytes = pako.inflateRaw(raw);
      } catch {
        imgBytes = raw;
      }
    }
    let mime: string | null = null;
    if (
      imgBytes.length >= 4 &&
      imgBytes[0] === 0x89 &&
      imgBytes[1] === 0x50 &&
      imgBytes[2] === 0x4e &&
      imgBytes[3] === 0x47
    ) {
      mime = 'image/png';
    } else if (imgBytes.length >= 3 && imgBytes[0] === 0xff && imgBytes[1] === 0xd8) {
      mime = 'image/jpeg';
    } else if (
      imgBytes.length >= 4 &&
      imgBytes[0] === 0x47 &&
      imgBytes[1] === 0x49 &&
      imgBytes[2] === 0x46
    ) {
      mime = 'image/gif';
    }
    if (mime) {
      let binary = '';
      for (let k = 0; k < imgBytes.length; k++) binary += String.fromCharCode(imgBytes[k]);
      const dataUrl = `data:${mime};base64,${btoa(binary)}`;
      htmlBlocks.push(`<p><img src="${dataUrl}" alt="${escapeHtml(fullPath)}" /></p>`);
    }
  }

  return {
    html: htmlBlocks.join('\n') || '<p></p>',
    warnings,
    originalFormat: 'hwp',
    originalBytes: new Uint8Array(bytes),
  };
}
