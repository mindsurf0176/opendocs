import { requiredXml } from './zipEntry';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import type {
  CellNumberFormat,
  SheetCell,
  SheetCellStyle,
  SheetData,
  SheetMerge,
  WorkbookModel,
} from '../types/document';
import {
  createWorkbookBaseline,
  resolveWorksheetList,
  inspectXlsxPreservedFeatures,
  patchXlsxCellsInPlace,
  planXlsxModelInPlacePatch,
  type XlsxInPlacePatchResult,
} from './xlsxInPlace';

export function cellKey(row: number, col: number): string {
  return `${row}:${col}`;
}

export function colIndexToLetter(col: number): string {
  let n = col;
  let result = '';
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}

export function letterToColIndex(letters: string): number {
  let result = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    result = result * 26 + (upper.charCodeAt(i) - 64);
  }
  return result - 1;
}

export function parseCellRef(ref: string): { row: number; col: number } | null {
  const m = ref.trim().match(/^\$?([A-Za-z]+)\$?(\d+)$/);
  if (!m) return null;
  const row = Number(m[2]) - 1;
  const col = letterToColIndex(m[1]);
  return row >= 0 && row < 1048576 && col >= 0 && col < 16384 ? { row, col } : null;
}

/** Apply one command to a draft sheet. Covered cells are not separate editable addresses. */
export function editSheetCell(sheet: SheetData, row: number, col: number, value: string,
  expectedValue?: string, style?: SheetCellStyle): void {
  if (!Number.isInteger(row) || !Number.isInteger(col) || row < 0 || row >= 1048576 || col < 0 || col >= 16384) {
    throw new Error('워크시트의 셀 범위를 벗어났습니다.');
  }
  const key = cellKey(row, col);
  const current = sheet.cells[key];
  if (expectedValue !== undefined && (current?.raw ?? '') !== expectedValue) {
    throw new Error(`${sheet.name}!${colIndexToLetter(col)}${row + 1} 값이 변경되었습니다. 다시 확인해 주세요.`);
  }
  const merge = sheet.merges?.find((m) => row >= m.sRow && row <= m.eRow && col >= m.sCol && col <= m.eCol);
  if (merge && (row !== merge.sRow || col !== merge.sCol)) {
    throw new Error(`병합된 셀은 ${sheet.name}!${colIndexToLetter(merge.sCol)}${merge.sRow + 1}에서 편집해 주세요.`);
  }
  if (!value && !current?.style && !style) delete sheet.cells[key];
  else sheet.cells[key] = { raw: value, style: style ? { ...current?.style, ...style } : current?.style };
  sheet.rowCount = Math.max(sheet.rowCount, row + 1);
  sheet.colCount = Math.max(sheet.colCount, col + 1);
}

export function parseRangeRef(range: string): SheetMerge | null {
  const parts = range.split(':');
  if (parts.length !== 2) return null;
  const a = parseCellRef(parts[0]);
  const b = parseCellRef(parts[1]);
  if (!a || !b) return null;
  return {
    sRow: Math.min(a.row, b.row),
    sCol: Math.min(a.col, b.col),
    eRow: Math.max(a.row, b.row),
    eCol: Math.max(a.col, b.col),
  };
}

export function formatCellDisplay(evaluated: string, numFmt?: CellNumberFormat): string {
  if (!numFmt || numFmt === 'general' || evaluated === '') return evaluated;
  const trimmed = evaluated.trim();
  if (!trimmed || trimmed.startsWith('#')) return evaluated;
  const n = Number(trimmed);
  if (Number.isNaN(n) || !Number.isFinite(n)) return evaluated;
  if (numFmt === 'number') {
    return new Intl.NumberFormat('ko-KR', { maximumFractionDigits: 4 }).format(n);
  }
  if (numFmt === 'currency_krw') {
    return `₩${new Intl.NumberFormat('ko-KR', { maximumFractionDigits: 0 }).format(Math.round(n))}`;
  }
  if (numFmt === 'currency_usd') {
    return `$${new Intl.NumberFormat('en-US', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(n)}`;
  }
  if (numFmt === 'percent') {
    return `${(n * 100).toFixed(1)}%`;
  }
  return evaluated;
}

export function detectCellNumberFormat(rawFmt?: string): CellNumberFormat | undefined {
  if (!rawFmt || rawFmt.toLowerCase() === 'general') return undefined;
  if (rawFmt.includes('%')) return 'percent';
  if (rawFmt.includes('₩') || rawFmt.includes('원')) return 'currency_krw';
  if (rawFmt.includes('$')) return 'currency_usd';
  if (/#,##0/.test(rawFmt)) return 'number';
  return undefined;
}

function numFmtToExcelPattern(numFmt?: CellNumberFormat): string | undefined {
  switch (numFmt) {
    case 'number':
      return '#,##0';
    case 'currency_krw':
      return '₩#,##0';
    case 'currency_usd':
      return '$#,##0.00';
    case 'percent':
      return '0.0%';
    default:
      return undefined;
  }
}

function resolveSheetPrefix(
  raw: string,
  currentSheet: SheetData,
  workbook?: WorkbookModel,
): { sheet: SheetData | null; refPart: string } {
  const trimmed = raw.trim();
  const m = trimmed.match(/^(?:'([^']+)'|([^!'\s]+))!(.+)$/);
  if (!m) {
    return { sheet: currentSheet, refPart: trimmed };
  }
  const sheetName = (m[1] ?? m[2]).trim();
  const refPart = m[3].trim();
  if (workbook?.sheets?.length) {
    const exact = workbook.sheets.find((s) => s.name === sheetName);
    if (exact) return { sheet: exact, refPart };
    const lower = sheetName.toLowerCase();
    const ci = workbook.sheets.find((s) => s.name.toLowerCase() === lower);
    if (ci) return { sheet: ci, refPart };
    return { sheet: null, refPart };
  }
  if (currentSheet.name.toLowerCase() === sheetName.toLowerCase()) {
    return { sheet: currentSheet, refPart };
  }
  return { sheet: null, refPart };
}

function parseQualifiedCellRef(
  raw: string,
  currentSheet: SheetData,
  workbook?: WorkbookModel,
): { sheet: SheetData | null; row: number; col: number } | null {
  const { sheet, refPart } = resolveSheetPrefix(raw, currentSheet, workbook);
  const parsed = parseCellRef(refPart);
  if (!parsed) return null;
  return { sheet, row: parsed.row, col: parsed.col };
}

function parseQualifiedRangeRef(
  raw: string,
  currentSheet: SheetData,
  workbook?: WorkbookModel,
): ({ sheet: SheetData | null } & SheetMerge) | null {
  const { sheet, refPart } = resolveSheetPrefix(raw, currentSheet, workbook);
  const parsed = parseRangeRef(refPart);
  if (!parsed) return null;
  return { sheet, ...parsed };
}

function splitFormulaArgs(argStr: string): string[] {
  const args: string[] = [];
  let cur = '';
  let depth = 0;
  let inQuotes = false;
  for (let i = 0; i < argStr.length; i++) {
    const ch = argStr[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
      cur += ch;
    } else if (!inQuotes && ch === '(') {
      depth++;
      cur += ch;
    } else if (!inQuotes && ch === ')') {
      depth--;
      cur += ch;
    } else if (!inQuotes && depth === 0 && ch === ',') {
      args.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  if (cur.trim().length > 0 || args.length > 0) args.push(cur.trim());
  return args;
}

function resolveArgValue(
  expr: string,
  sheet: SheetData,
  visited: Set<string>,
  row = 0,
  col = 0,
  workbook?: WorkbookModel,
): string {
  const trimmed = expr.trim();
  if (/^".*"$/.test(trimmed)) return trimmed.slice(1, -1);
  const qRef = parseQualifiedCellRef(trimmed, sheet, workbook);
  if (qRef) {
    if (!qRef.sheet) return '#REF!';
    return evaluateCellValue(qRef.sheet, qRef.row, qRef.col, visited, workbook);
  }
  return evaluateFormulaExpression(trimmed, sheet, visited, row, col, workbook);
}

function getRangeCells(
  sheet: SheetData,
  rangeExpr: string,
  visited: Set<string>,
  row: number,
  col: number,
  workbook?: WorkbookModel,
): Array<{ row: number; col: number; val: string }> {
  const out: Array<{ row: number; col: number; val: string }> = [];
  const parts = splitFormulaArgs(rangeExpr);

  for (const part of parts) {
    if (part.includes(':')) {
      const m = parseQualifiedRangeRef(part, sheet, workbook);
      if (!m) continue;
      if (!m.sheet) {
        out.push({ row: -1, col: -1, val: '#REF!' });
        continue;
      }
      for (let r = m.sRow; r <= m.eRow; r++) {
        for (let c = m.sCol; c <= m.eCol; c++) {
          out.push({
            row: r,
            col: c,
            val: evaluateCellValue(m.sheet, r, c, visited, workbook),
          });
        }
      }
    } else {
      const qRef = parseQualifiedCellRef(part, sheet, workbook);
      if (qRef) {
        out.push({
          row: qRef.row,
          col: qRef.col,
          val: qRef.sheet
            ? evaluateCellValue(qRef.sheet, qRef.row, qRef.col, visited, workbook)
            : '#REF!',
        });
      } else {
        out.push({
          row: -1,
          col: -1,
          val: resolveArgValue(part, sheet, visited, row, col, workbook),
        });
      }
    }
  }
  return out;
}

function matchesCriteria(value: string, criteria: string): boolean {
  const crit = criteria.trim();
  const opMatch = crit.match(/^(>=|<=|<>|!=|>|<|=)(.*)$/);
  if (opMatch) {
    const op = opMatch[1];
    const rhs = opMatch[2].trim();
    const nVal = Number(value);
    const nRhs = Number(rhs);
    if (value !== '' && rhs !== '' && !Number.isNaN(nVal) && !Number.isNaN(nRhs)) {
      if (op === '>') return nVal > nRhs;
      if (op === '<') return nVal < nRhs;
      if (op === '>=') return nVal >= nRhs;
      if (op === '<=') return nVal <= nRhs;
      if (op === '=') return nVal === nRhs;
      return nVal !== nRhs;
    }
    if (op === '=') return value.toLowerCase() === rhs.toLowerCase();
    if (op === '<>' || op === '!=') return value.toLowerCase() !== rhs.toLowerCase();
    return false;
  }
  return value.toLowerCase() === crit.toLowerCase();
}

function roundNice(n: number): number {
  return Math.round(n * 1e10) / 1e10;
}

function replaceCellRefs(
  expr: string,
  sheet: SheetData,
  visited: Set<string>,
  workbook?: WorkbookModel,
): string {
  return expr.replace(
    /"[^"]*"|(?:'[^']+'|[A-Za-z0-9_가-힣]+)!\$?[A-Za-z]+\$?\d+|\$?[A-Za-z]+\$?\d+/g,
    (token) => {
      if (token.startsWith('"')) return token;
      const qRef = parseQualifiedCellRef(token, sheet, workbook);
      if (!qRef) return token;
      if (!qRef.sheet) return '__REF_ERR__';
      const val = evaluateCellValue(qRef.sheet, qRef.row, qRef.col, visited, workbook);
      if (val === '#REF!' || val === '#CYCLE!' || val === '#DIV/0!') return '__REF_ERR__';
      const num = Number(val);
      return val === '' || Number.isNaN(num) ? '0' : String(num);
    },
  );
}

function safeEvalArithmetic(expr: string): number | null {
  const input = expr.trim();
  if (!input || !/^[0-9eE+\-*/().%\s]+$/.test(input)) return null;

  let pos = 0;
  const skipWs = () => {
    while (pos < input.length && /\s/.test(input[pos])) pos++;
  };

  const parseExpression = (): number | null => {
    let left = parseTerm();
    if (left === null) return null;
    while (true) {
      skipWs();
      const ch = input[pos];
      if (ch !== '+' && ch !== '-') break;
      pos++;
      const right = parseTerm();
      if (right === null) return null;
      left = ch === '+' ? left + right : left - right;
    }
    return Number.isFinite(left) ? left : null;
  };

  const parseTerm = (): number | null => {
    let left = parseUnary();
    if (left === null) return null;
    while (true) {
      skipWs();
      const ch = input[pos];
      if (ch !== '*' && ch !== '/') break;
      pos++;
      const right = parseUnary();
      if (right === null) return null;
      if (ch === '/') {
        if (right === 0) return null;
        left = left / right;
      } else {
        left = left * right;
      }
    }
    return Number.isFinite(left) ? left : null;
  };

  const parseUnary = (): number | null => {
    skipWs();
    if (input[pos] === '+') {
      pos++;
      return parseUnary();
    }
    if (input[pos] === '-') {
      pos++;
      const inner = parseUnary();
      return inner === null ? null : -inner;
    }
    return parsePostfix();
  };

  const parsePostfix = (): number | null => {
    let val = parsePrimary();
    if (val === null) return null;
    while (true) {
      skipWs();
      if (input[pos] === '%') {
        pos++;
        val *= 0.01;
      } else {
        break;
      }
    }
    return val;
  };

  const parsePrimary = (): number | null => {
    skipWs();
    if (input[pos] === '(') {
      pos++;
      const inner = parseExpression();
      skipWs();
      if (inner === null || input[pos] !== ')') return null;
      pos++;
      return inner;
    }
    const start = pos;
    let sawDigit = false;
    let sawDot = false;
    while (pos < input.length) {
      const ch = input[pos];
      if (ch >= '0' && ch <= '9') {
        sawDigit = true;
        pos++;
      } else if (ch === '.' && !sawDot) {
        sawDot = true;
        pos++;
      } else {
        break;
      }
    }
    if (!sawDigit) return null;
    if (pos < input.length && (input[pos] === 'e' || input[pos] === 'E')) {
      const expStart = pos;
      pos++;
      if (input[pos] === '+' || input[pos] === '-') pos++;
      const digitsStart = pos;
      while (pos < input.length && input[pos] >= '0' && input[pos] <= '9') pos++;
      if (pos === digitsStart) {
        pos = expStart;
      }
    }
    const parsed = Number(input.slice(start, pos));
    return Number.isFinite(parsed) ? parsed : null;
  };

  const result = parseExpression();
  skipWs();
  if (result === null || pos !== input.length || !Number.isFinite(result)) return null;
  return result;
}

function evaluateCondition(
  condExpr: string,
  sheet: SheetData,
  visited: Set<string>,
  row = 0,
  col = 0,
  workbook?: WorkbookModel,
): boolean {
  const m = condExpr.match(/^\s*(.+?)\s*(>=|<=|!=|<>|=|>|<)\s*(.+?)\s*$/);
  if (!m) return false;
  const op = m[2];
  const leftStr = resolveArgValue(m[1], sheet, visited, row, col, workbook);
  const rightStr = resolveArgValue(m[3], sheet, visited, row, col, workbook);
  const leftNum = Number(leftStr);
  const rightNum = Number(rightStr);
  const bothNum =
    leftStr !== '' && rightStr !== '' && !Number.isNaN(leftNum) && !Number.isNaN(rightNum);

  if (bothNum) {
    switch (op) {
      case '>':
        return leftNum > rightNum;
      case '<':
        return leftNum < rightNum;
      case '>=':
        return leftNum >= rightNum;
      case '<=':
        return leftNum <= rightNum;
      case '=':
        return leftNum === rightNum;
      case '!=':
      case '<>':
        return leftNum !== rightNum;
    }
  }
  if (op === '=') return leftStr === rightStr;
  if (op === '!=' || op === '<>') return leftStr !== rightStr;
  return false;
}

function evaluateFormulaExpression(
  expr: string,
  sheet: SheetData,
  visited: Set<string>,
  curRow = 0,
  curCol = 0,
  workbook?: WorkbookModel,
): string {
  const trimmed = expr.trim();
  if (/^".*"$/.test(trimmed)) return trimmed.slice(1, -1);

  const fnMatch = trimmed.match(/^([A-Za-z][A-Za-z0-9_]*)\(([\s\S]*)\)$/);
  if (fnMatch) {
    const fn = fnMatch[1].toUpperCase();
    const rawArgs = fnMatch[2];
    const args = splitFormulaArgs(rawArgs);

    if (fn === 'TODAY') {
      return new Date().toISOString().slice(0, 10);
    }

    if (fn === 'ROW') {
      if (!rawArgs.trim()) return String(curRow + 1);
      const ref = parseQualifiedCellRef(rawArgs.trim(), sheet, workbook);
      return ref ? String(ref.row + 1) : '#REF!';
    }

    if (fn === 'COLUMN') {
      if (!rawArgs.trim()) return String(curCol + 1);
      const ref = parseQualifiedCellRef(rawArgs.trim(), sheet, workbook);
      return ref ? String(ref.col + 1) : '#REF!';
    }

    if (fn === 'IFERROR' && args.length >= 2) {
      const val = resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook);
      return /^#(ERR|CYCLE!|REF!|VALUE!|N\/A|DIV\/0!)$/.test(val)
        ? resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook)
        : val;
    }

    if (fn === 'IFNA' && args.length >= 2) {
      const val = resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook);
      return val === '#N/A'
        ? resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook)
        : val;
    }

    if (fn === 'SUM' || fn === 'AVERAGE' || fn === 'AVG' || fn === 'COUNT' || fn === 'MIN' || fn === 'MAX') {
      const cells = getRangeCells(sheet, rawArgs, visited, curRow, curCol, workbook);
      if (cells.some((c) => c.val === '#REF!')) return '#REF!';
      const nums = cells
        .map((c) => Number(c.val))
        .filter((n, idx) => cells[idx].val !== '' && !Number.isNaN(n));
      if (fn === 'COUNT') return String(nums.length);
      if (nums.length === 0) return '0';
      if (fn === 'SUM') return String(roundNice(nums.reduce((a, b) => a + b, 0)));
      if (fn === 'AVERAGE' || fn === 'AVG') {
        return String(roundNice(nums.reduce((a, b) => a + b, 0) / nums.length));
      }
      if (fn === 'MIN') return String(Math.min(...nums));
      if (fn === 'MAX') return String(Math.max(...nums));
    }

    if (fn === 'COUNTA') {
      const cells = getRangeCells(sheet, rawArgs, visited, curRow, curCol, workbook);
      return String(cells.filter((c) => c.val.trim() !== '').length);
    }

    if (fn === 'COUNTIF' && args.length >= 2) {
      const rangeCells = getRangeCells(sheet, args[0], visited, curRow, curCol, workbook);
      const criteria = resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook);
      return String(rangeCells.filter((c) => matchesCriteria(c.val, criteria)).length);
    }

    if (fn === 'COUNTIFS' && args.length >= 2 && args.length % 2 === 0) {
      const pairs: Array<{
        cells: Array<{ row: number; col: number; val: string }>;
        criteria: string;
      }> = [];
      for (let i = 0; i < args.length; i += 2) {
        pairs.push({
          cells: getRangeCells(sheet, args[i], visited, curRow, curCol, workbook),
          criteria: resolveArgValue(args[i + 1], sheet, visited, curRow, curCol, workbook),
        });
      }
      const len = pairs[0]?.cells.length ?? 0;
      let count = 0;
      for (let i = 0; i < len; i++) {
        if (pairs.every((p) => matchesCriteria(p.cells[i]?.val ?? '', p.criteria))) {
          count++;
        }
      }
      return String(count);
    }

    if (fn === 'SUMIF' && args.length >= 2) {
      const critCells = getRangeCells(sheet, args[0], visited, curRow, curCol, workbook);
      const criteria = resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook);
      const sumCells = args[2]
        ? getRangeCells(sheet, args[2], visited, curRow, curCol, workbook)
        : critCells;
      let total = 0;
      critCells.forEach((c, idx) => {
        if (matchesCriteria(c.val, criteria)) {
          const val = Number(sumCells[idx]?.val ?? '0');
          if (!Number.isNaN(val)) total += val;
        }
      });
      return String(roundNice(total));
    }

    if (fn === 'SUMIFS' && args.length >= 3 && args.length % 2 === 1) {
      const sumCells = getRangeCells(sheet, args[0], visited, curRow, curCol, workbook);
      const pairs: Array<{
        cells: Array<{ row: number; col: number; val: string }>;
        criteria: string;
      }> = [];
      for (let i = 1; i < args.length; i += 2) {
        pairs.push({
          cells: getRangeCells(sheet, args[i], visited, curRow, curCol, workbook),
          criteria: resolveArgValue(args[i + 1], sheet, visited, curRow, curCol, workbook),
        });
      }
      let total = 0;
      for (let i = 0; i < sumCells.length; i++) {
        if (pairs.every((p) => matchesCriteria(p.cells[i]?.val ?? '', p.criteria))) {
          const val = Number(sumCells[i]?.val ?? '0');
          if (!Number.isNaN(val)) total += val;
        }
      }
      return String(roundNice(total));
    }

    if (fn === 'VLOOKUP' && args.length >= 3) {
      const needle = resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook);
      const tbl = parseQualifiedRangeRef(args[1], sheet, workbook);
      const colIdx = Math.floor(
        Number(resolveArgValue(args[2], sheet, visited, curRow, curCol, workbook)),
      );
      if (!tbl || !tbl.sheet || Number.isNaN(colIdx) || colIdx < 1) return '#REF!';
      const targetCol = tbl.sCol + colIdx - 1;
      if (targetCol > tbl.eCol) return '#REF!';
      for (let r = tbl.sRow; r <= tbl.eRow; r++) {
        const keyVal = evaluateCellValue(tbl.sheet, r, tbl.sCol, visited, workbook);
        if (keyVal.toLowerCase() === needle.toLowerCase()) {
          return evaluateCellValue(tbl.sheet, r, targetCol, visited, workbook);
        }
      }
      return '#N/A';
    }

    if (fn === 'MATCH' && args.length >= 2) {
      const needle = resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook);
      const arr = getRangeCells(sheet, args[1], visited, curRow, curCol, workbook);
      const matchTypeRaw = args[2]
        ? Number(resolveArgValue(args[2], sheet, visited, curRow, curCol, workbook))
        : 1;
      const matchType = Number.isNaN(matchTypeRaw) ? 1 : matchTypeRaw;
      const needleNum = Number(needle);
      const needleIsNum = needle !== '' && !Number.isNaN(needleNum);

      if (matchType === 0) {
        for (let i = 0; i < arr.length; i++) {
          const cur = arr[i].val;
          if (needleIsNum) {
            const cn = Number(cur);
            if (cur !== '' && !Number.isNaN(cn) && cn === needleNum) return String(i + 1);
          } else if (cur.toLowerCase() === needle.toLowerCase()) {
            return String(i + 1);
          }
        }
        return '#N/A';
      }

      if (matchType > 0) {
        let bestIdx = -1;
        for (let i = 0; i < arr.length; i++) {
          const cur = arr[i].val;
          if (cur === '') continue;
          if (needleIsNum) {
            const cn = Number(cur);
            if (!Number.isNaN(cn) && cn <= needleNum) bestIdx = i;
          } else if (cur.toLowerCase() <= needle.toLowerCase()) {
            bestIdx = i;
          }
        }
        return bestIdx >= 0 ? String(bestIdx + 1) : '#N/A';
      }

      let bestIdx = -1;
      for (let i = 0; i < arr.length; i++) {
        const cur = arr[i].val;
        if (cur === '') continue;
        if (needleIsNum) {
          const cn = Number(cur);
          if (!Number.isNaN(cn) && cn >= needleNum) bestIdx = i;
        } else if (cur.toLowerCase() >= needle.toLowerCase()) {
          bestIdx = i;
        }
      }
      return bestIdx >= 0 ? String(bestIdx + 1) : '#N/A';
    }

    if (fn === 'INDEX' && args.length >= 2) {
      let qRange = parseQualifiedRangeRef(args[0], sheet, workbook);
      if (!qRange) {
        const single = parseQualifiedCellRef(args[0], sheet, workbook);
        if (single) {
          qRange = {
            sheet: single.sheet,
            sRow: single.row,
            eRow: single.row,
            sCol: single.col,
            eCol: single.col,
          };
        }
      }
      if (!qRange || !qRange.sheet) return '#REF!';
      const rNum = Math.floor(
        Number(resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook)),
      );
      if (Number.isNaN(rNum) || rNum < 1) return '#VALUE!';

      let targetRow: number;
      let targetCol: number;
      if (qRange.sRow === qRange.eRow && !args[2]) {
        targetRow = qRange.sRow;
        targetCol = qRange.sCol + rNum - 1;
      } else {
        const cNum = args[2]
          ? Math.floor(
              Number(resolveArgValue(args[2], sheet, visited, curRow, curCol, workbook)),
            )
          : 1;
        if (Number.isNaN(cNum) || cNum < 1) return '#VALUE!';
        targetRow = qRange.sRow + rNum - 1;
        targetCol = qRange.sCol + cNum - 1;
      }

      if (
        targetRow < qRange.sRow ||
        targetRow > qRange.eRow ||
        targetCol < qRange.sCol ||
        targetCol > qRange.eCol
      ) {
        return '#REF!';
      }
      return evaluateCellValue(qRange.sheet, targetRow, targetCol, visited, workbook);
    }

    if (fn === 'IF' && args.length >= 3) {
      const passed = evaluateCondition(args[0], sheet, visited, curRow, curCol, workbook);
      return resolveArgValue(
        passed ? args[1] : args[2],
        sheet,
        visited,
        curRow,
        curCol,
        workbook,
      );
    }

    if ((fn === 'ROUND' || fn === 'ROUNDUP' || fn === 'ROUNDDOWN') && args.length >= 1) {
      const num = Number(resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook));
      const digits = args[1]
        ? Number(resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook))
        : 0;
      if (Number.isNaN(num)) return '#VALUE!';
      if (!Number.isFinite(num) || !Number.isFinite(digits)) return '#VALUE!';
      const factor = 10 ** Math.trunc(digits);
      const magnitude = Math.abs(num * factor);
      const round = fn === 'ROUNDUP' ? Math.ceil : fn === 'ROUNDDOWN' ? Math.floor : Math.round;
      const result = (Math.sign(num) * round(magnitude)) / factor;
      return Number.isFinite(result) ? String(result) : '#VALUE!';
    }

    if (fn === 'MOD' && args.length >= 2) {
      const n = Number(resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook));
      const d = Number(resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook));
      if (Number.isNaN(n) || Number.isNaN(d)) return '#VALUE!';
      if (d === 0) return '#DIV/0!';
      return String(roundNice(n - d * Math.floor(n / d)));
    }

    if (fn === 'POWER' && args.length >= 2) {
      const base = Number(resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook));
      const exp = Number(resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook));
      if (Number.isNaN(base) || Number.isNaN(exp)) return '#VALUE!';
      const res = Math.pow(base, exp);
      return Number.isFinite(res) ? String(roundNice(res)) : '#VALUE!';
    }

    if (fn === 'ABS' && args.length >= 1) {
      const num = Number(resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook));
      return Number.isNaN(num) ? '#VALUE!' : String(Math.abs(num));
    }

    if (fn === 'INT' && args.length >= 1) {
      const num = Number(resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook));
      return Number.isNaN(num) ? '#VALUE!' : String(Math.floor(num));
    }

    if (fn === 'CONCAT' || fn === 'CONCATENATE') {
      return args
        .map((a) => resolveArgValue(a, sheet, visited, curRow, curCol, workbook))
        .join('');
    }

    if (fn === 'TRIM' && args.length >= 1) {
      return resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook)
        .trim()
        .replace(/\s+/g, ' ');
    }

    if (fn === 'UPPER' && args.length >= 1) {
      return resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook).toUpperCase();
    }

    if (fn === 'LOWER' && args.length >= 1) {
      return resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook).toLowerCase();
    }

    if (fn === 'LEN' && args.length >= 1) {
      return String(
        resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook).length,
      );
    }

    if (fn === 'LEFT' && args.length >= 2) {
      const s = resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook);
      const n = Number(resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook)) || 0;
      return s.slice(0, Math.max(0, n));
    }

    if (fn === 'RIGHT' && args.length >= 2) {
      const s = resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook);
      const n = Number(resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook)) || 0;
      return n <= 0 ? '' : s.slice(-n);
    }

    if (fn === 'MID' && args.length >= 3) {
      const s = resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook);
      const start = Math.floor(
        Number(resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook)),
      );
      const len = Math.floor(
        Number(resolveArgValue(args[2], sheet, visited, curRow, curCol, workbook)),
      );
      if (Number.isNaN(start) || Number.isNaN(len) || start < 1 || len < 0) return '#VALUE!';
      return s.slice(start - 1, start - 1 + len);
    }

    if (fn === 'SUBSTITUTE' && args.length >= 3) {
      const s = resolveArgValue(args[0], sheet, visited, curRow, curCol, workbook);
      const oldText = resolveArgValue(args[1], sheet, visited, curRow, curCol, workbook);
      const newText = resolveArgValue(args[2], sheet, visited, curRow, curCol, workbook);
      if (!oldText) return s;
      return s.split(oldText).join(newText);
    }
  }

  // Plain cell reference (including Sheet2!A1)
  const singleQRef = parseQualifiedCellRef(trimmed, sheet, workbook);
  if (singleQRef) {
    if (!singleQRef.sheet) return '#REF!';
    return evaluateCellValue(
      singleQRef.sheet,
      singleQRef.row,
      singleQRef.col,
      visited,
      workbook,
    );
  }

  // Substitute inline function calls inside compound arithmetic expressions (e.g. ROW()-2, SUM(A1:A5)*10%)
  let expanded = trimmed.replace(
    /\b(ROW|COLUMN)\(([^)]*)\)/gi,
    (_m, name: string, arg: string) =>
      evaluateFormulaExpression(`${name}(${arg})`, sheet, visited, curRow, curCol, workbook),
  );
  for (let pass = 0; pass < 2; pass++) {
    expanded = expanded.replace(
      /\b(SUM|AVERAGE|AVG|COUNT|MIN|MAX|ABS|INT|ROUND|MOD|POWER|SUMIFS|COUNTIFS|INDEX|MATCH|IFNA)\(([^()]+)\)/gi,
      (_m, name: string, arg: string) =>
        evaluateFormulaExpression(`${name}(${arg})`, sheet, visited, curRow, curCol, workbook),
    );
  }

  // Arithmetic expression with cell references
  const substituted = replaceCellRefs(expanded, sheet, visited, workbook);
  if (substituted.includes('__REF_ERR__')) return '#REF!';
  const computed = safeEvalArithmetic(substituted);
  if (computed !== null && Number.isFinite(computed)) {
    return String(roundNice(computed));
  }

  return '#ERR';
}

export function evaluateCellValue(
  sheet: SheetData,
  row: number,
  col: number,
  visited: Set<string> = new Set(),
  workbook?: WorkbookModel,
): string {
  const key = cellKey(row, col);
  const cell = sheet.cells[key];
  if (!cell) return '';
  const raw = cell.raw.trim();
  if (!raw.startsWith('=')) return cell.raw;

  const visitKey = `${sheet.id}:${sheet.name}:${row}:${col}`;
  if (visited.has(visitKey)) return '#CYCLE!';
  const nextVisited = new Set(visited);
  nextVisited.add(visitKey);

  return evaluateFormulaExpression(raw.slice(1), sheet, nextVisited, row, col, workbook);
}

export function insertSheetRow(sheet: SheetData, atRow: number): SheetData {
  const at = Math.max(0, Math.min(sheet.rowCount, atRow));
  const nextCells: Record<string, SheetCell> = {};
  for (const [k, cell] of Object.entries(sheet.cells)) {
    const [r, c] = k.split(':').map(Number);
    const nextR = r >= at ? r + 1 : r;
    nextCells[cellKey(nextR, c)] = cell;
  }
  const nextMerges: SheetMerge[] = (sheet.merges ?? []).map((m) => {
    if (m.sRow >= at) return { ...m, sRow: m.sRow + 1, eRow: m.eRow + 1 };
    if (m.eRow >= at) return { ...m, eRow: m.eRow + 1 };
    return m;
  });
  return {
    ...sheet,
    cells: nextCells,
    merges: nextMerges,
    rowCount: sheet.rowCount + 1,
  };
}

export function deleteSheetRow(sheet: SheetData, atRow: number): SheetData {
  if (sheet.rowCount <= 1 || atRow < 0 || atRow >= sheet.rowCount) return sheet;
  const nextCells: Record<string, SheetCell> = {};
  for (const [k, cell] of Object.entries(sheet.cells)) {
    const [r, c] = k.split(':').map(Number);
    if (r === atRow) continue;
    nextCells[cellKey(r > atRow ? r - 1 : r, c)] = cell;
  }
  const nextMerges: SheetMerge[] = [];
  for (const m of sheet.merges ?? []) {
    if (m.eRow < atRow) {
      nextMerges.push(m);
    } else if (m.sRow > atRow) {
      nextMerges.push({ ...m, sRow: m.sRow - 1, eRow: m.eRow - 1 });
    } else {
      const nextERow = m.eRow - 1;
      if (nextERow >= m.sRow && !(nextERow === m.sRow && m.eCol === m.sCol)) {
        nextMerges.push({ ...m, eRow: nextERow });
      }
    }
  }
  return {
    ...sheet,
    cells: nextCells,
    merges: nextMerges,
    rowCount: Math.max(1, sheet.rowCount - 1),
  };
}

export function insertSheetCol(sheet: SheetData, atCol: number): SheetData {
  const at = Math.max(0, Math.min(sheet.colCount, atCol));
  const nextCells: Record<string, SheetCell> = {};
  for (const [k, cell] of Object.entries(sheet.cells)) {
    const [r, c] = k.split(':').map(Number);
    const nextC = c >= at ? c + 1 : c;
    nextCells[cellKey(r, nextC)] = cell;
  }
  const nextColWidths: Record<number, number> = {};
  for (const [cStr, w] of Object.entries(sheet.colWidths ?? {})) {
    const c = Number(cStr);
    if (!Number.isNaN(c)) nextColWidths[c >= at ? c + 1 : c] = w;
  }
  const nextMerges: SheetMerge[] = (sheet.merges ?? []).map((m) => {
    if (m.sCol >= at) return { ...m, sCol: m.sCol + 1, eCol: m.eCol + 1 };
    if (m.eCol >= at) return { ...m, eCol: m.eCol + 1 };
    return m;
  });
  return {
    ...sheet,
    cells: nextCells,
    colWidths: nextColWidths,
    merges: nextMerges,
    colCount: sheet.colCount + 1,
  };
}

export function roundNiceExport(n: number): number {
  return Math.round(n * 1e10) / 1e10;
}

/**
 * Shifts relative A1 references inside a formula by (dRow, dCol) while keeping
 * `$`-anchored rows/columns, string literals, and sheet prefixes intact.
 */
export function shiftFormulaRefs(raw: string, dRow: number, dCol: number): string {
  const trimmed = raw.trim();
  if (!trimmed.startsWith('=')) return raw;
  const shifted = trimmed
    .slice(1)
    .replace(
      /"[^"]*"|((?:'[^']+'|[A-Za-z0-9_가-힣]+)!)?(\$?)([A-Za-z]+)(\$?)(\d+)/g,
      (
        token: string,
        sheetPrefix: string | undefined,
        colAnchor: string,
        colLetters: string,
        rowAnchor: string,
        rowDigits: string,
        offset: number,
        full: string,
      ) => {
        if (token.startsWith('"')) return token;
        const nextCh = full[offset + token.length];
        if (nextCh === '(') return token;
        const prevCh = offset > 0 ? full[offset - 1] : '';
        if (/[0-9A-Za-z_.]/.test(prevCh)) return token;
        const col = letterToColIndex(colLetters);
        const row = Number(rowDigits) - 1;
        if (col < 0 || Number.isNaN(row) || row < 0) return token;
        const nextCol = colAnchor === '$' ? col : Math.max(0, col + dCol);
        const nextRow = rowAnchor === '$' ? row : Math.max(0, row + dRow);
        return `${sheetPrefix ?? ''}${colAnchor}${colIndexToLetter(nextCol)}${rowAnchor}${nextRow + 1}`;
      },
    );
  return `=${shifted}`;
}

/**
 * Computes fill-series values for drag-fill extensions: numeric arithmetic progression
 * when >= 2 source numbers share a constant step, otherwise cyclic repetition.
 */
export function computeFillSeries(sourceValues: string[], targetCount: number): string[] {
  if (sourceValues.length === 0 || targetCount <= 0) return [];
  if (sourceValues.length >= 2) {
    const nums = sourceValues.map((v) => {
      const t = v.trim();
      if (!t || t.startsWith('=')) return Number.NaN;
      return Number(t);
    });
    if (nums.every((n) => Number.isFinite(n))) {
      const step = nums[1] - nums[0];
      const isLinear = nums.every((n, i) => i === 0 || Math.abs(n - nums[i - 1] - step) < 1e-9);
      if (isLinear) {
        const last = nums[nums.length - 1];
        return Array.from({ length: targetCount }, (_, i) =>
          String(roundNiceExport(last + step * (i + 1))),
        );
      }
    }
  }
  return Array.from({ length: targetCount }, (_, i) => sourceValues[i % sourceValues.length]);
}

export function deleteSheetCol(sheet: SheetData, atCol: number): SheetData {
  if (sheet.colCount <= 1 || atCol < 0 || atCol >= sheet.colCount) return sheet;
  const nextCells: Record<string, SheetCell> = {};
  for (const [k, cell] of Object.entries(sheet.cells)) {
    const [r, c] = k.split(':').map(Number);
    if (c === atCol) continue;
    nextCells[cellKey(r, c > atCol ? c - 1 : c)] = cell;
  }
  const nextColWidths: Record<number, number> = {};
  for (const [cStr, w] of Object.entries(sheet.colWidths ?? {})) {
    const c = Number(cStr);
    if (Number.isNaN(c) || c === atCol) continue;
    nextColWidths[c > atCol ? c - 1 : c] = w;
  }
  const nextMerges: SheetMerge[] = [];
  for (const m of sheet.merges ?? []) {
    if (m.eCol < atCol) {
      nextMerges.push(m);
    } else if (m.sCol > atCol) {
      nextMerges.push({ ...m, sCol: m.sCol - 1, eCol: m.eCol - 1 });
    } else {
      const nextECol = m.eCol - 1;
      if (nextECol >= m.sCol && !(m.eRow === m.sRow && nextECol === m.sCol)) {
        nextMerges.push({ ...m, eCol: nextECol });
      }
    }
  }
  return {
    ...sheet,
    cells: nextCells,
    colWidths: nextColWidths,
    merges: nextMerges,
    colCount: Math.max(1, sheet.colCount - 1),
  };
}

// --- CSV / TSV ---
export function parseDelimitedText(
  bytes: Uint8Array,
  delimiter: ',' | '\t' = ',',
  sheetName = 'Sheet1',
): WorkbookModel {
  const text = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      row.push(field);
      field = '';
    } else if (ch === '\r') {
      if (text[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  const cells: Record<string, SheetCell> = {};
  let maxCols = 10;
  rows.forEach((r, rIdx) => {
    if (r.length > maxCols) maxCols = r.length;
    r.forEach((val, cIdx) => {
      if (val !== '') {
        cells[cellKey(rIdx, cIdx)] = { raw: val };
      }
    });
  });

  return {
    sheets: [
      {
        id: 'sheet-1',
        name: sheetName,
        cells,
        rowCount: Math.max(30, rows.length + 10),
        colCount: Math.max(12, maxCols + 4),
        merges: [],
      },
    ],
    activeSheetIndex: 0,
    delimiter,
  };
}

export function serializeCsv(model: WorkbookModel): Uint8Array {
  const sheet = model.sheets[model.activeSheetIndex] ?? model.sheets[0];
  const delimiter = model.delimiter ?? ',';
  if (!sheet) return new Uint8Array();

  let maxRow = -1;
  let maxCol = -1;
  for (const [k, cell] of Object.entries(sheet.cells)) {
    if (!cell.raw) continue;
    const [r, c] = k.split(':').map(Number);
    if (r > maxRow) maxRow = r;
    if (c > maxCol) maxCol = c;
  }

  if (maxRow < 0 || maxCol < 0) return new Uint8Array();

  const lines: string[] = [];
  for (let r = 0; r <= maxRow; r++) {
    const cols: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      const val = sheet.cells[cellKey(r, c)]?.raw ?? '';
      const needsQuotes =
        val.includes(delimiter) || val.includes('"') || val.includes('\n') || val.includes('\r');
      cols.push(needsQuotes ? `"${val.replace(/"/g, '""')}"` : val);
    }
    lines.push(cols.join(delimiter));
  }

  return new TextEncoder().encode(lines.join('\n'));
}

// --- XLSX via ExcelJS ---
function argbToHex(argb?: string): string | undefined {
  if (!argb) return undefined;
  if (argb.length === 8) return `#${argb.slice(2)}`;
  if (argb.length === 6) return `#${argb}`;
  return undefined;
}

function hexToArgb(hex?: string): string | undefined {
  if (!hex) return undefined;
  const clean = hex.replace('#', '').toUpperCase();
  if (clean.length === 6) return `FF${clean}`;
  return undefined;
}

export async function parseXlsx(bytes: Uint8Array): Promise<WorkbookModel> {
  const zip = await JSZip.loadAsync(bytes);
  const book = await requiredXml(zip, 'xl/workbook.xml', 'workbook');
  const worksheets = await resolveWorksheetList(zip, book);
  if (!worksheets?.length) throw Error('XLSX 워크시트 연결을 확인할 수 없습니다. 원본 앱에서 다시 저장해 주세요.');
  const declared = Array.from(book.getElementsByTagNameNS('*', 'sheet'));
  if (declared.length !== worksheets.length) {
    // Chartsheets and dialogsheets are intentionally omitted by resolveWorksheetList.
    const rels = await requiredXml(zip, 'xl/_rels/workbook.xml.rels', 'Relationships');
    const auxiliary = new Set(Array.from(rels.getElementsByTagNameNS('*', 'Relationship'))
      .filter(rel => /\/(chartsheet|dialogsheet)$/.test(rel.getAttribute('Type') ?? ''))
      .map(rel => rel.getAttribute('Id')));
    const resolved = new Set(worksheets.map(sheet => sheet.localSheetId));
    for (const [index, sheet] of declared.entries()) {
      if (resolved.has(index)) continue;
      const id = Array.from(sheet.attributes).find(attr => attr.localName === 'id')?.value;
      if (!id || !auxiliary.has(id)) throw Error('XLSX 워크시트 파일이 누락되었습니다. (' + sheet.getAttribute('name') + ')');
    }
  }
  const wb = new ExcelJS.Workbook();
  const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  await wb.xlsx.load(ab);

  const sheets: SheetData[] = [];
  wb.eachSheet((ws, idx) => {
    const cells: Record<string, SheetCell> = {};
    const colWidths: Record<number, number> = {};
    const merges: SheetMerge[] = [];
    let maxRow = 25;
    let maxCol = 10;

    // Extract column widths (Excel character width -> approximate px)
    ws.columns?.forEach((col, cIdx) => {
      if (col && typeof col.width === 'number' && col.width > 0) {
        colWidths[cIdx] = Math.max(60, Math.min(480, Math.round(col.width * 8.5)));
      }
    });

    // Extract merged cell ranges
    const rawMerges = (ws.model as { merges?: string[] })?.merges ?? [];
    for (const ref of rawMerges) {
      const parsed = parseRangeRef(ref);
      if (parsed) merges.push(parsed);
    }

    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber > maxRow) maxRow = rowNumber;
      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        if (colNumber > maxCol) maxCol = colNumber;
        // Skip slave cells inside a merged range so we don't duplicate values
        if (cell.isMerged && cell.master !== cell) return;

        let raw = '';
        const val = cell.value;
        if (val === null || val === undefined) {
          raw = '';
        } else if (cell.type === ExcelJS.ValueType.Formula) {
          // ExcelJS는 공유 수식의 상대 주소를 현재 셀 기준으로 풀어 준다.
          raw = `=${cell.formula ?? ''}`;
        } else if (typeof val === 'object' && 'richText' in val && Array.isArray(val.richText)) {
          raw = val.richText.map((r) => r.text).join('');
        } else if (typeof val === 'object' && 'text' in val && typeof val.text === 'string') {
          raw = val.text;
        } else if (val instanceof Date) {
          raw = val.toISOString().slice(0, 10);
        } else {
          raw = String(val);
        }

        const fill = cell.fill;
        const fillBg =
          fill && fill.type === 'pattern' && fill.fgColor?.argb
            ? argbToHex(fill.fgColor.argb)
            : undefined;
        const alignRaw = cell.alignment?.horizontal;
        const align =
          alignRaw === 'center' || alignRaw === 'right' || alignRaw === 'left'
            ? alignRaw
            : undefined;

        cells[cellKey(rowNumber - 1, colNumber - 1)] = {
          raw,
          style: {
            bold: Boolean(cell.font?.bold),
            italic: Boolean(cell.font?.italic),
            color: argbToHex(cell.font?.color?.argb),
            bg: fillBg,
            align,
            numFmt: detectCellNumberFormat(
              typeof cell.numFmt === 'string' ? cell.numFmt : undefined,
            ),
          },
        };
      });
    });

    sheets.push({
      id: `sheet-${idx}`,
      name: ws.name || `Sheet${idx}`,
      freezeTopRow: ws.views?.some((v) => v.state === 'frozen' && v.ySplit === 1) ?? false,
      cells,
      rowCount: Math.max(30, maxRow + 10),
      colCount: Math.max(12, maxCol + 4),
      colWidths,
      merges,
    });
  });

  if (sheets.length !== worksheets.length)
    throw Error('XLSX 워크시트를 모두 읽지 못했습니다. 원본 파일을 확인해 주세요.');

  // Only reparse apparently empty sheets. ExcelJS can accept a wrong root as a blank worksheet.
  const byName = new Map(worksheets.map(sheet => [sheet.name, sheet.targetPath]));
  for (const sheet of sheets) {
    const path = byName.get(sheet.name);
    if (!path) throw Error('XLSX 워크시트 이름과 연결 정보가 일치하지 않습니다.');
    if (Object.keys(sheet.cells).length) continue;
    const xml = await requiredXml(zip, path, 'worksheet');
    if (!xml.getElementsByTagNameNS('*', 'sheetData').length)
      throw Error('XLSX 워크시트 본문이 없습니다. (' + path + ')');
  }

  const originalCopy = new Uint8Array(bytes);
  const preservedFeatures = await inspectXlsxPreservedFeatures(originalCopy);

  return {
    sheets,
    activeSheetIndex: 0,
    originalBytes: originalCopy,
    originalBaseline: createWorkbookBaseline(sheets),
    preservedFeatures,
  };
}

/**
 * Parses standard OpenDocument Spreadsheets (.ods) directly via JSZip + XML
 * without relying on vulnerable legacy binary XLS packages.
 */
export async function parseLegacySpreadsheet(bytes: Uint8Array): Promise<WorkbookModel> {
  // Check ZIP header for .ods (PK\x03\x04)
  const isZip =
    bytes.length >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04;

  if (!isZip) {
    throw new Error(
      '구형 바이너리 .xls(Excel 97-2003) 포맷은 보안상 지원하지 않습니다. Excel/LibreOffice에서 표준 .xlsx, .ods, 또는 .csv로 저장한 뒤 열어주세요.',
    );
  }

  const zip = await JSZip.loadAsync(bytes);
  const doc = await requiredXml(zip, 'content.xml', 'document-content');
  const tables: Element[] = [];
  const all = doc.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === 'table') tables.push(all[i]);
  }

  const sheets: SheetData[] = tables.map((tbl, idx) => {
    const name = tbl.getAttribute('table:name') || tbl.getAttribute('name') || `Sheet${idx + 1}`;
    const cells: Record<string, SheetCell> = {};
    const merges: SheetMerge[] = [];
    let rowIdx = 0;
    let maxCol = 10;

    for (const child of Array.from(tbl.children)) {
      if (child.localName !== 'table-row') continue;
      const rowRepeat = Math.min(
        50,
        Math.max(1, Number(child.getAttribute('table:number-rows-repeated') ?? '1')),
      );
      let colIdx = 0;
      const rowCells = Array.from(child.children).filter(
        (c) => c.localName === 'table-cell' || c.localName === 'covered-table-cell',
      );
      const parsedRowValues: Array<{ col: number; raw: string; colSpan: number; rowSpan: number }> = [];

      for (const tc of rowCells) {
        const colRepeat = Math.min(
          100,
          Math.max(1, Number(tc.getAttribute('table:number-columns-repeated') ?? '1')),
        );
        const colSpan = Math.max(1, Number(tc.getAttribute('table:number-columns-spanned') ?? '1'));
        const rowSpan = Math.max(1, Number(tc.getAttribute('table:number-rows-spanned') ?? '1'));

        if (tc.localName === 'table-cell') {
          const formulaAttr = tc.getAttribute('table:formula');
          const valAttr = tc.getAttribute('office:value');
          const textVal = (tc.textContent ?? '').trim();
          let raw = textVal;
          if (formulaAttr) {
            const eqIdx = formulaAttr.indexOf('=');
            raw = eqIdx >= 0 ? formulaAttr.slice(eqIdx).replace(/\[\.([A-Za-z]+\d+)\]/g, '$1') : textVal;
          } else if (valAttr && !textVal) {
            raw = valAttr;
          }
          if (raw) {
            for (let k = 0; k < colRepeat; k++) {
              parsedRowValues.push({ col: colIdx + k, raw, colSpan, rowSpan });
            }
          }
        }
        colIdx += colRepeat;
      }

      if (parsedRowValues.length > 0) {
        for (let rr = 0; rr < rowRepeat; rr++) {
          for (const item of parsedRowValues) {
            cells[cellKey(rowIdx + rr, item.col)] = { raw: item.raw };
            if (item.col + 1 > maxCol) maxCol = item.col + 1;
            if (item.colSpan > 1 || item.rowSpan > 1) {
              merges.push({
                sRow: rowIdx + rr,
                sCol: item.col,
                eRow: rowIdx + rr + item.rowSpan - 1,
                eCol: item.col + item.colSpan - 1,
              });
            }
          }
        }
      }
      rowIdx += rowRepeat;
    }

    return {
      id: `sheet-${idx + 1}`,
      name,
      cells,
      rowCount: Math.max(30, rowIdx + 10),
      colCount: Math.max(12, maxCol + 4),
      merges,
    };
  });

  if (!sheets.length) throw Error('ODS 문서에 열 수 있는 시트가 없습니다. 원본 파일을 확인해 주세요.');
  const originalCopy = new Uint8Array(bytes);
  const preservedFeatures = await inspectXlsxPreservedFeatures(originalCopy);

  return {
    sheets,
    activeSheetIndex: 0,
    originalBytes: originalCopy,
    originalBaseline: createWorkbookBaseline(sheets),
    preservedFeatures,
  };
}

export interface XlsxSaveStrategy {
  mode: 'in-place-xml' | 'model-rebuild';
  reason?: string;
  preservedFeatures: string[];
  lossy: boolean;
  editCount: number;
}

export function inspectXlsxSaveStrategy(model: WorkbookModel): XlsxSaveStrategy {
  const preservedFeatures = model.preservedFeatures ?? [];
  if (!model.originalBytes || !model.originalBaseline) {
    return {
      mode: 'model-rebuild',
      preservedFeatures,
      lossy: false,
      editCount: 0,
    };
  }
  const plan = planXlsxModelInPlacePatch(model);
  if (plan.canPatchInPlace) {
    return {
      mode: 'in-place-xml',
      preservedFeatures,
      lossy: false,
      editCount: plan.edits.length,
    };
  }
  return {
    mode: 'model-rebuild',
    reason: plan.reason,
    preservedFeatures,
    lossy: preservedFeatures.length > 0,
    editCount: 0,
  };
}

export function originalWorkbook(model: WorkbookModel): WorkbookModel {
  return {
    activeSheetIndex: model.activeSheetIndex,
    sheets: (model.originalBaseline ?? []).map((bs, idx) => ({
      ...model.sheets[idx],
      name: bs.name,
      cells: Object.fromEntries(Object.entries(bs.cells).map(([k, v]) => [k, { raw: v.raw }])),
    })),
  };
}

/** Plan and execute before granting permission to write an original workbook. */
export async function patchWorkbookModel(model: WorkbookModel): Promise<XlsxInPlacePatchResult> {
  const plan = planXlsxModelInPlacePatch(model);
  if (!model.originalBytes || !plan.canPatchInPlace) {
    return { ok: false, reason: plan.reason ?? '원본 XLSX가 없습니다.' };
  }
  return patchXlsxCellsInPlace(
    model.originalBytes, plan.edits, originalWorkbook(model), model,
    (s, r, c) => evaluateCellValue(s, r, c, new Set(), model),
  );
}

export async function serializeXlsx(model: WorkbookModel, options: { allowRebuild?: boolean; onFit?: (note: string) => void } = {}): Promise<Uint8Array> {
  if (model.originalBytes) {
    const result = await patchWorkbookModel(model);
    if (result.ok) {
      if (model.layoutLocked && !options.allowRebuild && result.updatedSheets.length) {
        const { fitOfficeLayout } = await import('../platform/sheetSlideLayout');
        const saved = await fitOfficeLayout('xlsx', model.originalBytes, result.bytes);
        if (saved.note) options.onFit?.(saved.note);
        return saved.bytes;
      }
      return result.bytes;
    }
    if (!options.allowRebuild) throw new Error(`${result.reason} 변환 사본으로 저장해 주세요.`);
  }

  const wb = new ExcelJS.Workbook();
  wb.creator = 'OpenDocs';
  wb.created = new Date();

  for (const sheet of model.sheets) {
    const ws = wb.addWorksheet(sheet.name || 'Sheet');
    if (sheet.freezeTopRow) ws.views = [{ state: 'frozen', ySplit: 1 }];

    // Apply custom column widths
    if (sheet.colWidths) {
      for (const [colStr, px] of Object.entries(sheet.colWidths)) {
        const cIdx = Number(colStr);
        if (!Number.isNaN(cIdx) && px > 0) {
          ws.getColumn(cIdx + 1).width = Math.max(6, Math.round((px / 8.5) * 10) / 10);
        }
      }
    }

    for (const [key, cellData] of Object.entries(sheet.cells)) {
      if (!cellData.raw && !cellData.style?.bg) continue;
      const [r, c] = key.split(':').map(Number);
      const cell = ws.getCell(r + 1, c + 1);
      const raw = cellData.raw.trim();

      if (raw.startsWith('=')) {
        const evaluated = evaluateCellValue(sheet, r, c, new Set(), model);
        const numResult = Number(evaluated);
        cell.value = {
          formula: raw.slice(1),
          result: evaluated !== '' && !Number.isNaN(numResult) ? numResult : evaluated,
        };
      } else if (raw !== '' && !Number.isNaN(Number(raw)) && !/^0\d+/.test(raw)) {
        cell.value = Number(raw);
      } else {
        cell.value = cellData.raw;
      }

      if (cellData.style) {
        const font: Partial<ExcelJS.Font> = {};
        if (cellData.style.bold) font.bold = true;
        if (cellData.style.italic) font.italic = true;
        const colorArgb = hexToArgb(cellData.style.color);
        if (colorArgb) font.color = { argb: colorArgb };
        if (Object.keys(font).length > 0) cell.font = font;

        const bgArgb = hexToArgb(cellData.style.bg);
        if (bgArgb) {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: bgArgb },
          };
        }
        if (cellData.style.align) {
          cell.alignment = { horizontal: cellData.style.align };
        }
        const excelNumFmt = numFmtToExcelPattern(cellData.style.numFmt);
        if (excelNumFmt) {
          cell.numFmt = excelNumFmt;
        }
      }
    }

    // Apply merged ranges
    for (const m of sheet.merges ?? []) {
      try {
        ws.mergeCells(m.sRow + 1, m.sCol + 1, m.eRow + 1, m.eCol + 1);
      } catch {
        // Ignore overlapping merge definitions
      }
    }
  }

  const outBuf = await wb.xlsx.writeBuffer();
  return new Uint8Array(outBuf as ArrayBuffer);
}
