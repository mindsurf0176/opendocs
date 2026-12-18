import { openDocumentFromBytes } from '../formats';
import { colIndexToLetter } from '../formats/spreadsheet';
import { t } from '../i18n';
import type { FileSnapshot, ProofTarget, SaveChange } from './saveComparison';
import { checkPackage, checkpoint, MiB, TooLarge, type RecordItem, type Warn } from './proofPackage';
import { comparePages, inspectLayout, type LayoutProof } from './proofLayout';

type Items = Map<string, { value: string; target?: ProofTarget }>;
export interface Issue { label: string; target?: ProofTarget }
export type Progress = (message: string) => void;

function collector(warn: Warn) {
  const items: Items = new Map();
  let length = 0;
  const add: RecordItem = (location, value, target) => {
    length += location.length + value.length;
    if (items.size >= 30_000 || length > 3_000_000) {
      warn(t('일부 항목 미확인 · 3만 개 또는 300만 자 초과', 'Partial results · over 30,000 items or 3M characters'));
      return;
    }
    items.set(location, { value, target });
  };
  return { items, add };
}

async function readItems(file: FileSnapshot, add: RecordItem, signal: AbortSignal, warn: Warn, record: RecordItem) {
  if (file.format === 'pdf') {
    const { inspectPdf } = await import('./proofPdf');
    const { count, original } = await inspectPdf(file.bytes, signal, record, warn);
    if (original?.restricted) warn(t('보호된 PDF · 원본 항목 미확인', 'Protected PDF · original items unverified'));
    add(t('쪽 수', 'Pages'), String(count));
    const positions = new Map<number, number>();
    for (const item of original?.items ?? []) {
      const index = (positions.get(item.page) ?? 0) + 1;
      positions.set(item.page, index);
      const field = item.kind === 'checkbox' || item.kind === 'field' ? ' · ' + item.label : '';
      add(t('쪽 ', 'Page ') + item.page + t(' · 항목 ', ' · Item ') + index + field, item.value, { page: item.page });
    }
    if (!original?.items.length) warn(t('PDF 원본 텍스트·필드 미확인', 'PDF original text/fields unverified'));
    return [];
  }
  const { payload } = await openDocumentFromBytes(file.name, file.bytes, { forceFormat: file.format });
  signal.throwIfAborted();
  const sheets: string[] = [];
  switch (payload.kind) {
    case 'text': break;
    case 'rich': {
      const { headerText, footerText, html, native } = payload.data;
      add(t('머리말', 'Header'), headerText ?? '');
      add(t('꼬리말', 'Footer'), footerText ?? '');
      if (native?.paragraphs.length) {
        native.paragraphs.forEach(({ text, cell, id }, i) => {
          const address = cell ? ' · ' + colIndexToLetter(cell.col) + (cell.row + 1) : '';
          add(t('문단 ', 'Paragraph ') + (i + 1) + address, text, { sourceId: id });
        });
      } else {
        const template = document.createElement('template');
        template.innerHTML = html;
        Array.from(template.content.children).forEach((el, i) => add(t('블록 ', 'Block ') + (i + 1), el.textContent ?? '', { query: el.textContent?.slice(0, 50) }));
      }
      break;
    }
    case 'spreadsheet':
      payload.data.sheets.forEach((sheet, index) => {
        sheets.push(sheet.name);
        add(t('시트 ', 'Sheet ') + sheet.name, sheet.name, { sheet: index + 1 });
        for (const key in sheet.cells) {
          const [row, col] = key.split(':').map(Number);
          const cell = colIndexToLetter(col) + (row + 1);
          const raw = sheet.cells[key].raw;
          add(sheet.name + '!' + cell, raw, { sheet: index + 1, cell });
          if (/#(REF!|ERR|CYCLE!|DIV\/0!|VALUE!)/.test(raw)) warn(t('수식 오류 확인 · ', 'Check formula error · ') + sheet.name + '!' + cell, { sheet: index + 1, cell });
        }
      });
      break;
    case 'presentation':
      payload.data.slides.forEach((slide, i) => {
        const prefix = t('슬라이드 ', 'Slide ') + (i + 1) + ' · ';
        add(prefix + t('노트', 'Notes'), slide.notes, { slide: i + 1 });
        slide.elements.forEach((el, j) => {
          const label = prefix + t('개체 ', 'Object ') + (j + 1);
          if (el.tableRows) el.tableRows.forEach((row, r) =>
            row.forEach((v, c) => add(label + ' · ' + colIndexToLetter(c) + (r + 1), v, { slide: i + 1 })));
          else add(label, el.text ?? '', { slide: i + 1 });
        });
      });
      break;
    case 'pdf': break;
  }
  return sheets;
}

async function inspect(file: FileSnapshot, signal: AbortSignal, progress: Progress, date: number) {
  if (file.bytes.length > 64 * MiB) throw new TooLarge();
  const issues = new Map<string, Issue>();
  const warn: Warn = (label, target) => {
    const key = label + JSON.stringify(target);
    if (issues.size < 120) issues.set(key, { label, target });
    else issues.set('limit', { label: t('주의 항목은 처음 120건까지 표시합니다.', 'Only the first 120 warnings are shown.') });
  };
  const structure = collector(warn), content = collector(warn);
  progress(t('파일 구조', 'File structure'));
  await checkPackage(file, signal, structure.add, warn);
  await checkpoint(signal);
  progress(t('내용 읽기', 'Reading content'));
  let sheets: string[] = [];
  let readable = true;
  try {
    sheets = await readItems(file, content.add, signal, warn, structure.add);
  } catch {
    signal.throwIfAborted();
    readable = false;
    warn(t('내용을 다시 읽지 못했습니다.', 'Could not reopen content.'));
  }
  await checkpoint(signal);
  let layout: LayoutProof = { pages: new Map(), printed: new Set() };
  try {
    layout = await inspectLayout(file, signal, date, warn, progress, sheets);
  } catch {
    signal.throwIfAborted();
    warn(t('인쇄 엔진 실행 실패 · 조판 미확인', 'Print engine failed · layout unverified'));
  }
  if (file.format === 'xlsx' && layout.pages.size) {
    for (const [key, { value, target }] of content.items) {
      if (target?.cell && value.trim() && !layout.printed.has(key))
        warn(t('출력에서 셀 미확인 · 숨김 또는 인쇄 영역 확인 ', 'Cell not found in print · check visibility or print area ') + key, target);
    }
  }
  if (file.format === 'hwp' || file.format === 'xls')
    warn(t('이 형식의 표·이미지·글꼴·여백은 개별 구조 대조 미지원', 'Individual table, image, font and margin structures unavailable for this format'));
  return { content: content.items, structure: structure.items, layout, issues: [...issues.values()], readable };
}

function diff(a: Items, b: Items, issues: Issue[]) {
  const changes: SaveChange[] = [];
  let count = 0;
  for (const location of new Set([...a.keys(), ...b.keys()])) {
    const left = a.get(location), right = b.get(location);
    if (left?.value === right?.value) continue;
    count++;
    const target = right?.target ?? left?.target;
    if (changes.length < 80) changes.push({ location, before: left?.value, after: right?.value, target });
    if (left?.value.trim() && !right?.value.trim() && issues.length < 160)
      issues.push({ label: t('삭제·누락 확인 · ', 'Check deletion or omission · ') + location, target });
  }
  return { changes, count };
}

export async function proofDocument(before: FileSnapshot | undefined, after: FileSnapshot, signal: AbortSignal, progress: Progress, identical = false) {
  const date = Date.now();
  const a = before && !identical ? await inspect(before, signal, stage => progress(t('원본 · ', 'Original · ') + stage), date) : undefined;
  signal.throwIfAborted();
  const b = await inspect(after, signal, stage => progress(t('저장본 · ', 'Saved · ') + stage), date);
  signal.throwIfAborted();
  const issues = [...b.issues];
  if (a) {
    for (const issue of a.issues) if (!issues.some(other => other.label === issue.label) && /미확인|실패|unverified|incomplete|failed|Partial|다시 읽지/i.test(issue.label))
      issues.push({ label: t('원본 · ', 'Original · ') + issue.label, target: issue.target });
  }
  const content = a?.readable && b.readable ? diff(a.content, b.content, issues) : { changes: [], count: 0 };
  const structure = a ? diff(a.structure, b.structure, issues) : { changes: [], count: 0 };
  const pages = comparePages(identical ? b.layout : a?.layout, b.layout);
  const oldCount = identical ? b.layout.count : a?.layout.count;
  if (oldCount !== undefined && b.layout.count !== undefined && oldCount !== b.layout.count)
    issues.push({ label: t('인쇄 쪽 수 변화 · ', 'Printed page count changed · ') + oldCount + ' → ' + b.layout.count });
  return { state: 'compared' as const, ...content, structure, pages, issues, identical, hasBaseline: !!before };
}
