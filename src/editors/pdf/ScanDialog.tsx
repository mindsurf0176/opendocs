import { useEffect, useRef, useState } from 'react';
import { getDocument } from 'pdfjs-dist';
import { t } from '../../i18n';
import { serializePdf } from '../../formats/pdf';
import { applyScan, scanScale, searchableRuns } from '../../formats/pdfOcr';
import { maxScanCharacters, type ScanLine } from '../../formats/scanLines';
import { alignCopy, detectAlignment, type Alignment } from '../../platform/ocrAlignment';
import { extractVerticalColumnsForOcr, preprocessScanCanvas, type OcrEnhanceMode } from '../../platform/ocrPreprocess';
import { pdfResources } from '../../platform/pdfResources';
import { recognizePage, saveScanCopy } from '../../platform/photoOcr';
import type { PdfModel } from '../../types/document';

interface Props {
  model: PdfModel;
  page: number;
  name?: string;
  nativePath?: string;
  close: () => void;
}

const maxBytes = 12 * 1024 * 1024;
function checkSize(size: number) {
  if (size > maxBytes) throw Error(t('12 MB 이내 PDF를 사용하세요. 필요한 쪽만 추출할 수 있습니다.',
    'Use a PDF up to 12 MB. You can extract the pages you need.'));
}

async function render(
  bytes: Uint8Array,
  page: number,
  signal: AbortSignal,
  readText = false,
  auto = false,
  enhanceMode: OcrEnhanceMode = 'auto',
) {
  checkSize(bytes.length);
  const task = getDocument({ data: bytes.slice(), ...pdfResources(), maxImageSize: 50000000 });
  const cancel = () => { void task.destroy().catch(() => {}); };
  signal.addEventListener('abort', cancel);
  const canvas = document.createElement('canvas');
  try {
    const pdf = await task.promise;
    const source = await pdf.getPage(page + 1);
    const unit = source.getViewport({ scale: 1 });
    const viewport = source.getViewport({ scale: scanScale(unit.width, unit.height) });
    canvas.width = Math.max(1, Math.round(viewport.width));
    canvas.height = Math.max(1, Math.round(viewport.height));
    const ctx = canvas.getContext('2d');
    if (!ctx) throw Error(t('이미지 메모리가 부족합니다.', 'Not enough image memory.'));
    await source.render({ canvasContext: ctx, viewport }).promise;
    const url = canvas.toDataURL('image/png');
    if (!url.startsWith('data:image/png;base64,')) throw Error(t('쪽을 렌더링하지 못했습니다.', 'Cannot render page.'));
    const runs = readText ? await searchableRuns(source) : [];
    let alignment: Alignment | undefined;
    if (auto && !runs.length && !signal.aborted) {
      const probe = new AbortController();
      const stop = () => probe.abort();
      signal.addEventListener('abort', stop);
      const timer = window.setTimeout(stop, 15000);
      try {
        // searchableRuns omits vertical labels. Protect those and links too.
        if (!(await source.getTextContent()).items.length && !(await source.getAnnotations()).length) {
          alignment = await detectAlignment(canvas, probe.signal, enhanceMode === 'vertical');
        }
      } catch { /* Optional detection must not prevent ordinary OCR. */ }
      finally {
        window.clearTimeout(timer);
        signal.removeEventListener('abort', stop);
      }
    }
    const preprocessed = preprocessScanCanvas(canvas, enhanceMode);
    const verticalCrops = enhanceMode === 'vertical' ? extractVerticalColumnsForOcr(canvas) : [];
    return {
      url,
      ocrBase64: preprocessed.pngBase64,
      appliedEnhancements: preprocessed.applied,
      verticalCrops,
      runs,
      alignment,
    };
  } finally {
    canvas.width = canvas.height = 0;
    signal.removeEventListener('abort', cancel);
    if (!signal.aborted) cancel();
  }
}

export function ScanDialog({ model, page, name, nativePath, close }: Props) {
  const [auto, setAuto] = useState(true);
  const [enhanceMode, setEnhanceMode] = useState<OcrEnhanceMode>('auto');
  const [appliedNotes, setAppliedNotes] = useState<string[]>([]);
  const [correction, setCorrection] = useState<Alignment>();
  const [retry, setRetry] = useState(0);
  const [busy, setBusy] = useState(true);
  const [saving, setSaving] = useState(false);
  const [message, setMessage] = useState('');
  const [image, setImage] = useState('');
  const [lines, setLines] = useState<ScanLine[]>([]);
  const [edits, setEdits] = useState<string[]>([]);
  const [selected, setSelected] = useState(0);
  const [preview, setPreview] = useState<{ bytes: Uint8Array; image: string }>();
  const source = useRef<{ bytes: Uint8Array; runs: ScanLine[] } | undefined>(undefined);
  const controller = useRef<AbortController | undefined>(undefined);
  const inputs = useRef<(HTMLInputElement | null)[]>([]);
  const dialog = useRef<HTMLDialogElement>(null);
  useEffect(() => {
    const el = dialog.current!;
    el.showModal();
    const viewport = window.visualViewport;
    const fit = () => {
      const keyboard = viewport && Math.abs(viewport.scale - 1) < 0.01 &&
        window.innerHeight - viewport.height > 80;
      el.toggleAttribute('data-keyboard', !!keyboard);
      if (keyboard) {
        el.style.setProperty('--scan-top', Math.max(0, viewport.offsetTop) + 'px');
        el.style.setProperty('--scan-height', viewport.height + 'px');
      }
    };
    fit();
    viewport?.addEventListener('resize', fit);
    viewport?.addEventListener('scroll', fit);
    return () => {
      viewport?.removeEventListener('resize', fit);
      viewport?.removeEventListener('scroll', fit);
      el.close();
    };
  }, []);

  useEffect(() => {
    const abort = new AbortController();
    controller.current = abort;
    const { signal } = abort;
    let timeout: number | undefined;
    setPreview(undefined);
    setLines([]);
    setEdits([]);
    setSelected(0);
    setImage('');
    setCorrection(undefined);
    setAppliedNotes([]);
    setBusy(true);
    setMessage('');
    async function start() {
      if (model.original?.restricted) throw Error(t('암호화 또는 서명된 PDF는 지원하지 않습니다.', 'Encrypted or signed PDFs are unsupported.'));
      const external = new Set(model.pages.map(p => p.externalPdfBytes));
      let size = model.sourceBytes.length;
      for (const data of external) size += data?.length ?? 0;
      for (const a of model.annotations) size += a.imageDataUrl?.length ?? 0;
      checkSize(size);
      let bytes = await serializePdf(model);
      if (signal.aborted) return;
      const annotated = model.annotations.some(a => a.pageId === model.pages[page]?.id);
      let rendered = await render(bytes, page, signal, true, auto && !annotated, enhanceMode);
      if (signal.aborted) return;
      if (rendered.alignment) {
        try {
          const copy = await alignCopy(bytes, page, rendered.alignment);
          if (copy && !signal.aborted) {
            const corrected = await render(copy, page, signal, true, false, enhanceMode);
            if (signal.aborted) return;
            bytes = copy;
            setCorrection(rendered.alignment);
            rendered = corrected;
          }
        } catch { /* Keep the original bytes and matching viewport together. */ }
      }
      if (signal.aborted) return;
      source.current = { bytes, runs: rendered.runs };
      setImage(rendered.url);
      setAppliedNotes(rendered.appliedEnhancements);
      timeout = window.setTimeout(() => {
        abort.abort();
        setBusy(false);
        setMessage(t('인식 시간이 초과되었습니다. 잠시 후 다시 시도하세요.', 'Recognition timed out. Try again shortly.'));
      }, 90000);

      let results: ScanLine[] = [];
      if (enhanceMode === 'vertical' && rendered.verticalCrops.length) {
        const { localOcrBatch } = await import('../../platform/localOcr');
        const batchResults = await localOcrBatch(
          rendered.verticalCrops.map(c => c.stripBase64),
          signal,
          { psm: 7, dpi: 300 },
        );
        results = rendered.verticalCrops.flatMap((crop, idx) => {
          const text = (batchResults[idx] ?? []).map(l => l.text).join(' ').trim();
          return text ? [{ text, x: crop.x, y: crop.y, w: crop.w, h: crop.h, vertical: true }] : [];
        });
      }
      if (!results.length) {
        results = await recognizePage(rendered.ocrBase64 || rendered.url.split(',')[1], signal, { dpi: 300 });
      }
      if (signal.aborted) return;
      if (!results.length) throw Error(t('인식된 글자가 없습니다. 쪽 방향과 선명도를 확인하세요.', 'No text found. Check orientation and clarity.'));
      setLines(results);
      setEdits(results.map(line => line.text));
    }
    void start().catch(e => {
      if (!signal.aborted) setMessage(e.message || t('인식에 실패했습니다.', 'Scan failed.'));
    }).finally(() => {
      window.clearTimeout(timeout);
      if (!signal.aborted) setBusy(false);
    });
    return () => {
      window.clearTimeout(timeout);
      abort.abort();
    };
  }, [retry, model, page, auto, enhanceMode]);

  async function apply() {
    const signal = controller.current!.signal;
    setBusy(true);
    setMessage('');
    try {
      const original = source.current!;
      const bytes = await applyScan(original.bytes, page, lines, edits, undefined, original.runs);
      if (signal.aborted) return;
      const { url: previewImage } = await render(bytes, page, signal, false, false, 'original');
      if (!signal.aborted) setPreview({ bytes, image: previewImage });
    } catch (e) {
      if (!signal.aborted) setMessage((e as Error).message);
    } finally {
      if (!signal.aborted) setBusy(false);
    }
  }

  async function save() {
    if (!preview) return;
    setSaving(true);
    setMessage('');
    try {
      const stem = (name ?? 'document').replace(/\.pdf$/i, '');
      const saved = await saveScanCopy(`${stem}-ocr.pdf`, preview.bytes, nativePath);
      setMessage(t(`${saved} 사본을 저장했습니다.`, `Saved copy as ${saved}.`));
    } catch (e) {
      setMessage((e as Error).name === 'AbortError' ? t('저장을 취소했습니다.', 'Save cancelled.') : (e as Error).message);
    } finally { setSaving(false); }
  }

  const modeLabels: Array<[OcrEnhanceMode, string]> = [
    ['auto', t('자동 보정', 'Auto enhance')],
    ['shadow', t('그림자·조명', 'Shadow / lighting')],
    ['blur', t('흐릿한 스캔', 'Blurry scan')],
    ['low-res', t('저해상도 확대', 'Low-res upscale')],
    ['vertical', t('세로쓰기', 'Vertical text')],
    ['original', t('보정 없음', 'Original')],
  ];

  return <dialog ref={dialog} aria-labelledby="scan-title" onCancel={e => { e.preventDefault(); if (!saving) close(); }}
    className="scan-dialog m-auto w-[95vw] max-w-4xl rounded-xl border border-[var(--border)] bg-[var(--surface)] text-[var(--text)] backdrop:bg-black/50">
    <div className="flex flex-col max-h-[88dvh] p-4 gap-3 text-xs overflow-auto">
      <div className="flex items-center justify-between gap-2">
        <h2 id="scan-title" className="text-sm font-semibold">{t(`기기 내 글자 인식 · ${page + 1}쪽`, `On-device OCR · Page ${page + 1}`)}</h2>
        <div className="flex items-center gap-2">
          <label className="flex items-center gap-1">
            <span className="text-[var(--text-secondary)]">{t('스캔 보정', 'Enhance')}</span>
            <select
              aria-label={t('스캔 보정 모드', 'Scan enhancement mode')}
              disabled={busy || saving}
              value={enhanceMode}
              onChange={(e) => setEnhanceMode(e.target.value as OcrEnhanceMode)}
              className="h-7 px-2 rounded border border-[var(--border)] bg-[var(--surface-muted)]"
            >
              {modeLabels.map(([val, label]) => <option key={val} value={val}>{label}</option>)}
            </select>
          </label>
          <button className="toolbar-btn" disabled={saving} onClick={close}>{busy ? t('취소', 'Cancel') : t('닫기', 'Close')}</button>
        </div>
      </div>
      <p>{t('교정한 줄은 흰색으로 덮고 검은 글자로 씁니다. 원래 이미지와 숨은 글자는 남아 있어 개인정보 삭제에 쓸 수 없습니다. 바꾸지 않은 줄에는 검색용 글자가 없는 부분만 추가합니다.',
        'Edits cover a line with white and add black text. Original pixels and hidden text remain. Do not use for redaction. Unchanged lines get searchable text only where it is missing.')}</p>
      {(correction || appliedNotes.length > 0) && (
        <p className="text-[var(--text-secondary)]">
          {[
            ...appliedNotes,
            correction ? t(`시계 방향 ${correction.turn}° · 기울기 ${correction.skew}°`, `clockwise ${correction.turn}° · deskew ${correction.skew}°`) : '',
          ].filter(Boolean).join(' · ')}
        </p>
      )}
      {image && <div className="scan-page flex flex-col md:flex-row gap-3 min-h-0 flex-1">
        <div className="overflow-auto flex-1 min-h-32">
          <div className="relative">
            <img src={preview?.image ?? image} alt={t('쪽 미리보기', 'Page preview')} className="w-full block" />
            {!preview && lines.map(({ x, y, w, h }, i) => <button key={i} aria-label={t(`${i + 1}행 교정`, `Edit line ${i + 1}`)}
              className={`absolute border ${selected === i ? 'border-blue-600 bg-blue-400/25' : 'border-blue-400/60'}`}
              style={{ left: x * 100 + '%', top: y * 100 + '%', width: w * 100 + '%', height: h * 100 + '%' }}
              onClick={() => inputs.current[i]?.focus()} />)}
          </div>
        </div>
        {!preview && !!lines.length && <div className="flex-1 overflow-auto space-y-2 min-h-28">
          {lines.map((line, i) => <label key={i} className="flex items-center gap-2">
            <span>{i + 1}</span>
            <input ref={el => { inputs.current[i] = el; }} maxLength={maxScanCharacters} disabled={busy} value={edits[i]} onFocus={() => setSelected(i)}
              className={`min-w-0 flex-1 border rounded p-2 bg-transparent text-base ${edits[i] !== line.text ? 'border-blue-500' : ''}`}
              onChange={e => setEdits(edits.map((v, j) => i === j ? e.target.value : v))} />
          </label>)}
        </div>}
      </div>}
      <div role="status">{busy ? (lines.length ? t('사본 확인 중…', 'Checking copy…') : t('글자 인식 중…', 'Recognizing text…')) : message}</div>
      {!busy && <div className="flex justify-end gap-2">
        {correction && !preview && <button className="toolbar-btn" onClick={() => {
          if (edits.every((value, i) => value === lines[i].text) ||
            window.confirm(t('입력한 교정 내용을 버리고 다시 인식할까요?', 'Discard your edits and retry?'))) setAuto(false);
        }}>
          {t('보정 없이 다시 인식', 'Retry without adjustment')}</button>}
        {preview ? <>
          <button className="toolbar-btn" disabled={saving} onClick={() => { setPreview(undefined); setMessage(''); }}>{t('다시 교정', 'Edit again')}</button>
          <button className="toolbar-btn" disabled={saving} onClick={() => void save()}>{t('PDF 사본 저장', 'Save PDF copy')}</button>
        </> : lines.length ? <button className="toolbar-btn" onClick={() => void apply()}>{t('적용 후 미리보기', 'Apply and preview')}</button>
          : <button className="toolbar-btn" onClick={() => setRetry(retry + 1)}>{t('다시 인식', 'Retry')}</button>}
      </div>}
    </div>
  </dialog>;
}
