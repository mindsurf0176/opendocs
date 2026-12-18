import { serializeDocumentToBytes } from '../formats';
import { t } from '../i18n';
import type { OpenDocument } from '../types/document';
import { formCandidates } from './formCandidates';
import { checkPackage, checkpoint, TooLarge } from './proofPackage';
import type { Issue, Progress } from './proofDocument';
import { compareSaveBytes, MAX_SNAPSHOT_BYTES, type ComparisonResult, type FileSnapshot, type ProofTarget } from './saveComparison';

export type SubmissionCategory = 'blank' | 'signature' | 'overflow' | 'formatting' | 'save';

export interface SubmissionIssue extends Issue {
  id: string;
  category: SubmissionCategory;
  severity: 'warning' | 'info';
  action?: 'smart-fill' | 'compare' | 'fonts';
}

const placeholder = /(?:_{3,}|\[\s*(?:입력|작성|미작성|기입|fill in|name)\s*\]|여기에\s*입력|입력하세요|\b(?:TODO|TBD|click here to enter text)\b)/i;
const signature = /서명|날인|인감|직인|\(\s*인\s*\)|\bsign(?:ature)?\b/i;

function original(doc: OpenDocument): FileSnapshot | undefined {
  const { payload, name, format } = doc;
  const bytes = payload.kind === 'pdf'
    ? payload.data.savedPrintBytes ?? payload.data.sourceBytes
    : payload.kind !== 'text' ? payload.data.originalBytes : undefined;
  return bytes && { name, format, bytes };
}

function makeIssueId(category: SubmissionCategory, label: string, target?: ProofTarget): string {
  const loc = target
    ? [target.page ?? '', target.sheet ?? '', target.cell ?? '', target.slide ?? '', target.sourceId ?? '', target.query ?? ''].join(':')
    : '';
  return `${category}:${loc}:${label.slice(0, 64)}`;
}

async function pdfFields(
  bytes: Uint8Array,
  signal: AbortSignal,
  add: (
    label: string,
    target: ProofTarget | undefined,
    meta: { category: SubmissionCategory; severity: 'warning' | 'info'; action?: 'smart-fill' | 'compare' | 'fonts'; pushToFields?: boolean },
  ) => void,
) {
  const { PDFDocument, PDFName, PDFDict, PDFTextField, PDFCheckBox, PDFSignature, PDFDropdown, PDFOptionList, PDFRadioGroup } = await import('pdf-lib');
  signal.throwIfAborted();
  const pdf = await PDFDocument.load(bytes);
  const pages = new Map<string, number>();
  const signatureAnnotPages = new Set<number>();

  for (const [i, page] of pdf.getPages().entries()) {
    if (i % 30 === 0) await checkpoint(signal);
    pages.set(String(page.ref), i + 1);
    for (const ref of page.node.Annots()?.asArray() ?? []) {
      pages.set(String(ref), i + 1);
      const annot = pdf.context.lookupMaybe(ref, PDFDict);
      const subtype = annot?.lookup(PDFName.of('Subtype'))?.toString();
      if (subtype === '/Ink' || subtype === '/Stamp') {
        signatureAnnotPages.add(i + 1);
      }
    }
  }
  const form = pdf.getForm();
  const fields = form.getFields();
  if (!fields.length) {
    add(
      t('PDF 입력 필드를 찾지 못했습니다. 스캔·평면 양식은 직접 확인하세요.', 'No PDF fields found. Review scanned or flattened forms manually.'),
      undefined,
      { category: 'blank', severity: 'info', pushToFields: true },
    );
  }
  for (const [i, field] of fields.entries()) {
    if (i % 100 === 0) await checkpoint(signal);
    const widget = field.acroField.getWidgets()[0];
    const ref = widget && (widget.P() ?? pdf.context.getObjectRef(widget.dict));
    const page = pages.get(String(ref ?? field.ref));
    const target = page ? { page } : undefined;
    const label = field.getName().slice(0, 100);
    if (field instanceof PDFSignature || signature.test(label)) {
      const hasSigVal = field instanceof PDFSignature && Boolean(field.acroField.dict.lookup(PDFName.of('V')));
      const hasInkOrStamp = page ? signatureAnnotPages.has(page) : false;
      if (hasSigVal) {
        add(
          t('전자서명 포함 확인 · ', 'Digital signature attached · ') + label,
          target,
          { category: 'signature', severity: 'info', pushToFields: false },
        );
      } else {
        add(
          (hasInkOrStamp ? t('서명·도장(주석 포함) 확인 · ', 'Review signature (stamp/ink present) · ') : t('서명란 직접 확인 · ', 'Review signature · ')) + label,
          target,
          { category: 'signature', severity: hasInkOrStamp ? 'info' : 'warning', pushToFields: true },
        );
      }
      continue;
    }
    if (field.isReadOnly()) continue;
    const value = field instanceof PDFTextField ? field.getText() :
      field instanceof PDFCheckBox ? (field.isChecked() ? 'checked' : '') :
      field instanceof PDFDropdown || field instanceof PDFOptionList ? field.getSelected().join(' ') :
      field instanceof PDFRadioGroup ? field.getSelected() : undefined;
    if (!value?.trim() || placeholder.test(value)) {
      add(
        (field.isRequired() ? t('필수 입력 확인 · ', 'Required field · ') : t('빈칸·선택 확인 · ', 'Check empty field or selection · ')) + label,
        target,
        { category: 'blank', severity: 'warning', action: field instanceof PDFTextField ? 'smart-fill' : undefined, pushToFields: true },
      );
    }
  }
}

export type SubmissionReport = {
  fields: Issue[];
  checklist: SubmissionIssue[];
  comparison: ComparisonResult;
};

export async function checkSubmission(
  doc: OpenDocument,
  baseline: FileSnapshot | 'limit' | undefined,
  signal: AbortSignal,
  progress: Progress,
): Promise<SubmissionReport> {
  const fields: Issue[] = [];
  const checklist: SubmissionIssue[] = [];
  const seenIds = new Set<string>();

  const add = (
    label: string,
    target: ProofTarget | undefined,
    meta: { category: SubmissionCategory; severity: 'warning' | 'info'; action?: 'smart-fill' | 'compare' | 'fonts'; pushToFields?: boolean },
  ) => {
    if (meta.pushToFields !== false) {
      if (fields.length < 150) fields.push({ label, target });
      else if (fields.length === 150) fields.push({ label: t('처음 150건만 표시합니다.', 'Showing the first 150 findings.') });
    }
    if (checklist.length < 200) {
      let id = makeIssueId(meta.category, label, target);
      let suffix = 1;
      while (seenIds.has(id)) id = `${makeIssueId(meta.category, label, target)}#${suffix++}`;
      seenIds.add(id);
      checklist.push({
        id,
        label,
        target,
        category: meta.category,
        severity: meta.severity,
        action: meta.action,
      });
    }
  };

  const inspect = (text: string, target: ProofTarget) => {
    if (placeholder.test(text)) {
      add(t('미작성 문구 확인 · ', 'Check placeholder · ') + text.slice(0, 65), target, { category: 'blank', severity: 'warning', action: 'smart-fill' });
    }
    if (signature.test(text)) {
      add(t('서명·날인 확인 · ', 'Review signature or seal · ') + text.slice(0, 65), target, { category: 'signature', severity: 'warning' });
    }
  };

  await checkpoint(signal);
  progress(t('입력란 확인', 'Checking fields'));
  const { payload } = doc;
  if (payload.kind === 'rich') {
    const hasInlineImg = /<img\b/i.test(payload.data.html);
    const candidates = formCandidates(doc);
    if (!candidates.length) {
      add(
        t('자동으로 식별한 입력란이 없습니다. 빈칸과 서명을 직접 확인하세요.', 'No input fields identified. Check blanks and signatures manually.'),
        undefined,
        { category: 'blank', severity: 'info' },
      );
    }
    for (const { value, signature: isSig, sourceId, label, page } of candidates) {
      if (isSig || !value.trim() || placeholder.test(value)) {
        const sigHasVisual = isSig && hasInlineImg;
        add(
          (isSig
            ? (sigHasVisual ? t('서명란 확인(문서 내 이미지 포함) · ', 'Review signature (image in doc) · ') : t('서명란 확인 · ', 'Review signature · '))
            : t('미작성 후보 · ', 'Possibly empty · ')) + label,
          { sourceId, page },
          {
            category: isSig ? 'signature' : 'blank',
            severity: isSig && sigHasVisual ? 'info' : 'warning',
            action: !isSig ? 'smart-fill' : undefined,
          },
        );
      }
    }
    const labels = new Set(candidates.filter((c) => c.signature).map((c) => c.label));
    for (const p of payload.data.native?.paragraphs ?? []) {
      if (!labels.has(p.text.trim())) inspect(p.text, { sourceId: p.id });
    }
  } else if (payload.kind === 'text') {
    for (const match of payload.data.content.matchAll(/[^\r\n]+/g)) {
      inspect(match[0], { query: match[0].slice(0, 60) });
      if (fields.length > 150) break;
    }
  } else if (payload.kind === 'presentation') {
    payload.data.slides.forEach((s, slide) => s.elements.forEach((el) => {
      inspect(el.text ?? '', { slide: slide + 1 });
      el.tableRows?.forEach((row) => row.forEach((text) => inspect(text, { slide: slide + 1 })));
    }));
  } else if (payload.kind === 'spreadsheet') {
    const { colIndexToLetter } = await import('../formats/spreadsheet');
    payload.data.sheets.forEach((s, sheet) => {
      for (const key in s.cells) {
        const [row, col] = key.split(':').map(Number);
        inspect(s.cells[key].raw, { sheet: sheet + 1, cell: colIndexToLetter(col) + (row + 1) });
      }
    });
  } else {
    for (const item of payload.data.original?.items ?? []) {
      const page = payload.data.pages.findIndex((p) => !p.externalPdfBytes && p.sourceIndex === item.page - 1) + 1;
      if (page && item.kind === 'text') inspect(payload.data.replacements?.[item.target] ?? item.value, { page });
    }
  }

  const source = original(doc);
  if (baseline === 'limit' || (source?.bytes.length ?? 0) > MAX_SNAPSHOT_BYTES) {
    return { fields, checklist, comparison: { state: 'limit' } };
  }
  const before = baseline ?? source;
  let after: FileSnapshot;
  try {
    await checkpoint(signal);
    progress(t('저장 예정 파일 생성', 'Preparing save preview'));
    if (!doc.dirty && source && doc.format !== 'xls') after = source;
    else {
      if (source) await checkPackage(source, signal);
      signal.throwIfAborted();
      const { bytes, actualFormat } = await serializeDocumentToBytes(doc, undefined, { allowRebuild: false });
      after = { bytes, format: actualFormat, name: doc.name };
    }
    signal.throwIfAborted();
  } catch (error) {
    signal.throwIfAborted();
    add(
      t('원래 형식으로 저장할 파일을 만들지 못했습니다. 출력과 저장 가능 여부를 확인하세요.', 'Could not prepare a normal save. Review output and save availability.'),
      undefined,
      { category: 'save', severity: 'warning' },
    );
    return { fields, checklist, comparison: { state: error instanceof TooLarge ? 'limit' : 'failed' } };
  }
  if (after.bytes.length > MAX_SNAPSHOT_BYTES) {
    return { fields, checklist, comparison: { state: 'limit' } };
  }
  if (after.format === 'pdf') {
    try {
      await pdfFields(after.bytes, signal, add);
    } catch {
      signal.throwIfAborted();
      add(t('PDF 입력란·서명 미확인', 'PDF fields and signatures unverified'), undefined, { category: 'signature', severity: 'info' });
    }
  }
  const comparison = await compareSaveBytes(before, after, signal, progress, true);
  if (comparison.state === 'compared') {
    for (const issueItem of comparison.issues ?? []) {
      const isOverflow = /잘림|벗어|overflow|clip|넘침|영역|숨김/i.test(issueItem.label);
      add(
        issueItem.label,
        issueItem.target,
        {
          category: isOverflow ? 'overflow' : 'formatting',
          severity: 'warning',
          action: isOverflow ? 'compare' : undefined,
          pushToFields: false,
        },
      );
    }
    if (comparison.structure?.count) {
      for (const ch of comparison.structure.changes.slice(0, 12)) {
        add(
          t('서식·구조 변경 · ', 'Format/structure change · ') + ch.location,
          ch.target,
          { category: 'formatting', severity: 'info', action: 'compare', pushToFields: false },
        );
      }
    }
  }
  return { fields, checklist, comparison };
}
