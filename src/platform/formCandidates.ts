import type { NativeRich, ParagraphAnchor } from '../formats/nativeRich';
import { cellKey, colIndexToLetter } from '../formats/spreadsheet';
import type { OpenDocument, WorkbookModel } from '../types/document';
import { t } from '../i18n';

export type FormFieldGroup =
  | 'name'
  | 'phone'
  | 'email'
  | 'address'
  | 'org'
  | 'dept'
  | 'title'
  | 'date'
  | 'birthdate'
  | 'idNumber'
  | 'bank'
  | 'fax'
  | 'zip';

export type FormCandidateKind =
  | 'table-cell'
  | 'placeholder'
  | 'inline-label'
  | 'pdf-field'
  | 'xlsx-cell';

export interface FormCandidate {
  sourceId: string;
  label: string;
  value: string;
  signature: boolean;
  row: number;
  col: number;
  table: number;
  group?: string;
  canonicalGroup?: FormFieldGroup;
  page?: number;
  kind?: FormCandidateKind;
  sheet?: number;
  cell?: string;
  fieldName?: string;
  replaceStart?: number;
  replaceEnd?: number;
}

// Render keys describe the owning table, even when two tables share the same grid coordinates.
function tableKey(p: ParagraphAnchor) {
  if (!p.layoutKey) return;
  const parts = p.layoutKey.split('/');
  const suffix = p.part.startsWith('word/') ? 3 : 2;
  if (parts.length <= suffix) return;
  return p.part + '#' + parts.slice(0, -suffix).join('/');
}

const signature = /서명|날인|도장|직인|인감|\(\s*인\s*\)|\bsign(?:ature)?\b/i;
const reusable = /^(?:성명|이름|주소|소속|이메일|전자우편|연락처|전화번호|휴대폰|휴대전화|부서|직위|신청인성명|신청인주소|name|fullname|address|email|phone|department|organization)$/i;
const inlinePlaceholderRe = /(_{3,}|\[\s*(?:입력|작성|미작성|기입|fill in|name|enter[^[\]]*)\s*\]|여기에\s*입력|입력하세요|\(\s{2,}\)|\b(?:TODO|TBD|click here to enter text)\b)/i;
const inlineLabelRe = /^\s*([가-힣A-Za-z0-9\s()/·]{1,24}?)\s*[:：]\s*(?:(_{2,}|\[\s*[^\]]*\]|\(\s*\)|입력하세요))?\s*$/;

const GROUP_PATTERNS: Array<{ group: FormFieldGroup; pattern: RegExp }> = [
  { group: 'email', pattern: /(?:이메일|전자우편|메일|email|e-mail)/i },
  { group: 'fax', pattern: /(?:팩스|fax)/i },
  { group: 'phone', pattern: /(?:연락처|전화번호|휴대폰|휴대전화|핸드폰|전화|mobile|cellphone|phone|tel)/i },
  { group: 'zip', pattern: /(?:우편번호|zipcode|zip|postal)/i },
  { group: 'address', pattern: /(?:주소|거주지|소재지|거소|address)/i },
  { group: 'birthdate', pattern: /(?:생년월일|생일|출생일|birthdate|birth|dob)/i },
  { group: 'idNumber', pattern: /(?:주민등록번호|주민번호|사업자등록번호|법인등록번호|ssn|taxid|registrationno)/i },
  { group: 'bank', pattern: /(?:계좌번호|계좌|예금주|은행명|accountnumber|bankaccount)/i },
  { group: 'dept', pattern: /(?:부서|소속팀|팀명|학과|dept|department)/i },
  { group: 'org', pattern: /(?:소속기관|소속|기관명|회사명|법인명|단체명|업체명|organization|company|affiliation|org)/i },
  { group: 'title', pattern: /(?:직위|직급|직책|담당|position|jobtitle|role|title)/i },
  { group: 'date', pattern: /(?:작성일|신청일|제출일|계약일|날짜|일자|date)/i },
  { group: 'name', pattern: /(?:성명|이름|성함|신청인성명|대표자명|대표자|신청인|작성자|담당자|fullname|name)/i },
];

export function classifyFormFieldGroup(label: string): FormFieldGroup | undefined {
  const normalized = label.normalize('NFKC').replace(/[\s:*＊·•\-_()[\]]+/g, '').toLowerCase();
  if (!normalized || signature.test(label)) return undefined;
  for (const { group, pattern } of GROUP_PATTERNS) {
    if (pattern.test(normalized)) return group;
  }
  return undefined;
}

export function candidateFields(native: NativeRich): FormCandidate[] {
  if (native.unsupported) return [];
  const byTable = new Map<string, Map<string, ParagraphAnchor[]>>();
  const original = new Map((native.originalParagraphs ?? native.paragraphs).map((p) => [p.id, p.text]));
  // Not every adapter retains originalParagraphs for a simple replacement.
  for (let i = native.commands.length - 1; i >= 0 && !native.originalParagraphs; i--) {
    const op = native.commands[i];
    if (op.op !== 'replace_range') continue;
    const value = original.get(op.target);
    if (value != null) {
      original.set(op.target, value.slice(0, op.start) + op.expectedText + value.slice(op.start + op.text.length));
    }
  }

  for (const p of native.paragraphs) {
    if (!p.cell) continue;
    const key = tableKey(p);
    if (!key) continue;
    let table = byTable.get(key);
    if (!table) byTable.set(key, table = new Map());
    const address = p.cell.row + ',' + p.cell.col;
    const entry = table.get(address);
    if (entry) entry.push(p);
    else table.set(address, [p]);
  }

  const fields: FormCandidate[] = [];
  const seenIds = new Set<string>();
  let table = 0;

  for (const cells of byTable.values()) {
    table++;
    for (const group of cells.values()) {
      const p = group[0];
      // Never treat existing content, ambiguous merged cells, or decorations as blank inputs.
      if (group.length !== 1 || p.locked || !p.cell || original.get(p.id)?.trim()) continue;
      const { row, col } = p.cell;
      const readLabel = (r: number, c: number) => {
        const neighbor = cells.get(r + ',' + c);
        if (neighbor?.length !== 1) return '';
        const label = original.get(neighbor[0].id)?.trim() ?? '';
        return label.length <= 45 ? label : '';
      };
      const left = readLabel(row, col - 1);
      const above = readLabel(row - 1, col);
      const label = left || above || t('빈칸', 'Empty field');
      const key = label.normalize('NFKC').replace(/[\s:＊*]+/g, '').toLowerCase();
      const isSignature = signature.test(label);
      const canonical = !isSignature ? classifyFormFieldGroup(label) : undefined;
      seenIds.add(p.id);
      fields.push({
        sourceId: p.id,
        label,
        row,
        col,
        table,
        value: p.text,
        signature: isSignature,
        group: !isSignature && reusable.test(key) ? key : undefined,
        canonicalGroup: canonical,
        kind: 'table-cell',
      });
    }
  }

  // Non-table inline blanks and explicit placeholder runs
  for (const p of native.paragraphs) {
    if (p.locked || seenIds.has(p.id)) continue;
    const origText = original.get(p.id) ?? p.text;
    const trimmed = origText.trim();
    if (!trimmed) continue;

    const phMatch = origText.match(inlinePlaceholderRe);
    if (phMatch && phMatch.index !== undefined) {
      const beforeText = origText.slice(0, phMatch.index).replace(/[:：\s]+$/, '').trim();
      const label = beforeText.slice(-36) || t('입력 항목', 'Placeholder field');
      const isSignature = signature.test(label) || signature.test(origText);
      const currentSub = p.text.slice(phMatch.index);
      const stillPlaceholder = inlinePlaceholderRe.test(currentSub) || currentSub === origText.slice(phMatch.index);
      const filledVal = stillPlaceholder ? '' : p.text.slice(phMatch.index).trim();
      fields.push({
        sourceId: p.id,
        label,
        row: p.cell?.row ?? -1,
        col: p.cell?.col ?? -1,
        table: 0,
        value: filledVal,
        signature: isSignature,
        group: !isSignature ? classifyFormFieldGroup(label) : undefined,
        canonicalGroup: !isSignature ? classifyFormFieldGroup(label) : undefined,
        kind: 'placeholder',
        replaceStart: phMatch.index,
        replaceEnd: phMatch.index + phMatch[0].length,
      });
      seenIds.add(p.id);
      continue;
    }

    const labelMatch = origText.match(inlineLabelRe);
    if (labelMatch && !p.cell) {
      const label = labelMatch[1].trim();
      const canonical = classifyFormFieldGroup(label);
      const isSignature = signature.test(label);
      if (!canonical && !isSignature) continue;
      const colonIdx = origText.search(/[:：]/);
      const prefixEnd = colonIdx >= 0 ? colonIdx + 1 : origText.length;
      const afterOrig = origText.slice(prefixEnd);
      const prefixWithSpace = /^\s/.test(afterOrig) ? prefixEnd + 1 : prefixEnd;
      const currentTail = p.text.slice(prefixEnd).trim();
      fields.push({
        sourceId: p.id,
        label,
        row: -1,
        col: -1,
        table: 0,
        value: afterOrig.trim() && currentTail === afterOrig.trim() ? '' : currentTail,
        signature: isSignature,
        group: !isSignature ? canonical : undefined,
        canonicalGroup: !isSignature ? canonical : undefined,
        kind: 'inline-label',
        replaceStart: prefixWithSpace,
        replaceEnd: origText.length,
      });
      seenIds.add(p.id);
    }
  }

  return fields;
}

export function spreadsheetFormCandidates(model: WorkbookModel): FormCandidate[] {
  const fields: FormCandidate[] = [];
  model.sheets.forEach((sheet, sheetIdx) => {
    const entries = Object.entries(sheet.cells);
    const seenCells = new Set<string>();
    for (const [key, cell] of entries) {
      const label = cell.raw.trim();
      if (!label || label.startsWith('=') || label.length > 40) continue;
      const canonical = classifyFormFieldGroup(label);
      const isSig = signature.test(label);
      if (!canonical && !isSig) continue;

      const [r, c] = key.split(':').map(Number);
      if (!Number.isInteger(r) || !Number.isInteger(c)) continue;
      const rightTarget = c + 1 < sheet.colCount ? { r, c: c + 1 } : undefined;
      const belowTarget = r + 1 < sheet.rowCount ? { r: r + 1, c } : undefined;
      const chosen = rightTarget && !sheet.cells[cellKey(rightTarget.r, rightTarget.c)]?.raw.trim()
        ? rightTarget
        : belowTarget && !sheet.cells[cellKey(belowTarget.r, belowTarget.c)]?.raw.trim()
          ? belowTarget
          : undefined;
      if (!chosen) continue;

      const addr = `${colIndexToLetter(chosen.c)}${chosen.r + 1}`;
      const uniq = `${sheetIdx}:${addr}`;
      if (seenCells.has(uniq)) continue;
      seenCells.add(uniq);
      fields.push({
        sourceId: `xlsx:${sheetIdx}:${chosen.r}:${chosen.c}`,
        label,
        value: sheet.cells[cellKey(chosen.r, chosen.c)]?.raw ?? '',
        signature: isSig,
        row: chosen.r,
        col: chosen.c,
        table: sheetIdx + 1,
        sheet: sheetIdx + 1,
        cell: addr,
        group: !isSig ? canonical : undefined,
        canonicalGroup: !isSig ? canonical : undefined,
        kind: 'xlsx-cell',
      });
    }
  });
  return fields;
}

export async function pdfAcroFormCandidates(bytes: Uint8Array): Promise<FormCandidate[]> {
  try {
    const { PDFDocument, PDFTextField } = await import('pdf-lib');
    const pdf = await PDFDocument.load(bytes, { ignoreEncryption: true });
    const pageLookup = new Map<string, number>();
    pdf.getPages().forEach((page, i) => {
      pageLookup.set(String(page.ref), i + 1);
      for (const annot of page.node.Annots()?.asArray() ?? []) {
        pageLookup.set(String(annot), i + 1);
      }
    });

    const fields: FormCandidate[] = [];
    for (const field of pdf.getForm().getFields()) {
      if (!(field instanceof PDFTextField) || field.isReadOnly()) continue;
      const name = field.getName();
      const widget = field.acroField.getWidgets()[0];
      const ref = widget && (widget.P() ?? pdf.context.getObjectRef(widget.dict));
      const page = pageLookup.get(String(ref ?? field.ref)) ?? 1;
      const isSig = signature.test(name);
      fields.push({
        sourceId: `pdf-field:${name}`,
        fieldName: name,
        label: name.slice(0, 60),
        value: field.getText() ?? '',
        signature: isSig,
        row: -1,
        col: -1,
        table: 0,
        page,
        group: !isSig ? classifyFormFieldGroup(name) : undefined,
        canonicalGroup: !isSig ? classifyFormFieldGroup(name) : undefined,
        kind: 'pdf-field',
      });
    }
    return fields;
  } catch {
    return [];
  }
}

export function formCandidates(doc: OpenDocument): FormCandidate[] {
  const native = doc.payload.kind === 'rich' && doc.payload.data.native;
  if (native) return candidateFields(native);
  if (doc.payload.kind === 'spreadsheet') return spreadsheetFormCandidates(doc.payload.data);
  return [];
}
