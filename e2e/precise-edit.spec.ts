import { test, expect, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import { HwpDocument, initSync } from '@rhwp/core';
import ExcelJS from 'exceljs';
import PptxGenJS from 'pptxgenjs';
import JSZip from 'jszip';
import { ensureNodeDom } from '../src/agent/domEnv';
import { serializeHwpx } from '../src/formats/hwpx';

const editor = (page: Page) => page.getByTestId('precise-editor');

async function open(page: Page, format: string, source: Buffer, mobile = false) {
  if (mobile) await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/');
  await page.evaluate(() => {
    for (const api of ['showOpenFilePicker', 'showSaveFilePicker']) Object.defineProperty(window, api, { value: undefined });
  });
  const [choice] = await Promise.all([page.waitForEvent('filechooser'),
    (mobile ? page.getByTestId('mobile-document-home').getByRole('button', { name: '파일 열기' })
      : page.getByTitle(/파일 열기/).first()).click()]);
  await choice.setFiles({ name: 'Sample.' + format, mimeType: 'application/octet-stream', buffer: source });
  if (mobile) {
    await expect(page.getByTestId('precise-edit')).toBeEnabled();
    await page.screenshot({ path: test.info().outputPath('tools-' + format + '.png') });
  }
  await page.getByTestId('precise-edit').click();
  await expect(editor(page).getByTestId('precise-page')).toBeVisible();
  await page.screenshot({ path: test.info().outputPath('initial-' + format + '.png') });
  return editor(page);
}

async function apply(page: Page, text: string) {
  const modal = editor(page);
  await modal.getByLabel('수정할 내용').fill(text);
  await modal.getByTestId('precise-apply').click();
  await expect(modal.getByTestId('precise-checked').or(modal.getByRole('alert'))).toBeVisible({ timeout: 12000 });
  await expect(modal.getByRole('alert')).toHaveCount(0);
  await expect(modal.getByTestId('precise-checked')).toContainText('범위 밖 차이 0픽셀');
}

async function download(page: Page, format: string) {
  const [file] = await Promise.all([page.waitForEvent('download'),
    editor(page).getByRole('button', { name: '사본 저장' }).click()]);
  expect(file.suggestedFilename()).toMatch(new RegExp('\\.' + format + '$'));
  return readFile((await file.path())!);
}

async function word() {
  const text = () => new Paragraph({ children: [new TextRun('Name '), new TextRun({ text: 'ABC', bold: true })] });
  return Packer.toBuffer(new Document({
    sections: [{ children: [text(), text()] }, { children: [new Paragraph('Keep this page')] }],
  }));
}

test('addressed DOCX changes keep the first duplicate, formatting and other pages, with undo and a native copy', async ({ page }) => {
  const source = await word();
  const modal = await open(page, 'docx', source);
  const second = modal.getByRole('button', { name: /문단 2.*Name ABC/ });
  const pixels = () => modal.getByTestId('precise-page').evaluate((c: HTMLCanvasElement) => c.toDataURL());
  const initial = await pixels();
  await second.click();
  await expect(modal.getByLabel('수정할 내용')).toHaveValue('Name ABC');
  await apply(page, 'Name XYZ');
  await expect(modal).toContainText('전체 2쪽 검사');
  const edited = await pixels();
  expect(edited === initial).toBe(false);
  await modal.getByRole('button', {name:'수정 전 보기'}).click();
  expect(await pixels() === initial).toBe(true);
  await expect(modal.getByRole('button', {name:'사본 저장'})).toBeDisabled();
  await modal.getByRole('button', {name:'수정 후로 돌아가기'}).click();
  expect(await pixels() === edited).toBe(true);
  await modal.getByLabel('수정 취소').click();
  await expect(second).toBeVisible();
  await expect(modal.getByRole('button', { name: '사본 저장' })).toBeDisabled();
  await modal.getByLabel('다시 실행').click();
  await modal.getByRole('button', { name: /문단 2.*Name XYZ/ }).click();
  await apply(page, 'Name DEF');
  const result = await JSZip.loadAsync(await download(page, 'docx'));
  const xml = await result.file('word/document.xml')!.async('text');
  expect(xml).toMatch(/>ABC<.*<w:b\s*\/>.*>DEF</s);
  expect(xml).not.toContain('XYZ');
  const original = await JSZip.loadAsync(source);
  for (const file of Object.keys(original.files)) {
    if (!original.file(file) || file === 'word/document.xml') continue;
    expect(await result.file(file)!.async('nodebuffer')).toEqual(await original.file(file)!.async('nodebuffer'));
  }
  await modal.getByRole('button', { name: '편집본을 새 탭에서 열기' }).click();
  await expect(modal).toHaveCount(0);
  await expect(page.getByTestId('rich-status-bar')).toContainText('원본');
  await page.getByTestId('precise-edit').click();
  await expect(modal.getByRole('button', { name: /문단 2.*Name DEF/ })).toBeVisible();
});

for (const format of ['hwp', 'hwpx']) {
  test('precise ' + format + ' fills the blank address and keeps the native file', async ({page}) => {
    initSync({ module: await readFile(new URL(import.meta.resolve('@rhwp/core/rhwp_bg.wasm'))) });
    await ensureNodeDom();
    const bytes = await serializeHwpx('<table><tr><td colspan="2">신청서</td></tr><tr><td>소속</td><td></td></tr></table>');
    const doc = new HwpDocument(bytes);
    const file = format === 'hwpx' ? bytes : doc.exportHwp();
    doc.free();
    const modal = await open(page, format, Buffer.from(file), true);
    await modal.getByRole('button', {name:/2행 2열.*빈칸/}).click();
    await apply(page, '서울');
    await page.screenshot({ path: test.info().outputPath('checked-' + format + '.png') });
    const saved = await download(page, format);
    expect(saved.subarray(0, 4)).toEqual(Buffer.from(file).subarray(0, 4));
    const check = new HwpDocument(saved);
    try { expect(check.getPageTextLayout(0)).toContain('서울'); } finally { check.free(); }
  });
}

for (const format of ['hwp', 'hwpx'] as const)
test(`A3 ${format.toUpperCase()} applies a 300 dpi field check, preserves the paper and reopens the text`, async ({page}) => {
  initSync({ module: await readFile(new URL(import.meta.resolve('@rhwp/core/rhwp_bg.wasm'))) });
  await ensureNodeDom();
  const original = new HwpDocument(await serializeHwpx('<p>신청서</p><p>서울</p><p>보존</p>'));
  original.setPageDef(0, JSON.stringify({ ...JSON.parse(original.getPageDef(0)), width: 84189, height: 119055 }));
  const file = format === 'hwp' ? original.exportHwp() : original.exportHwpx();
  original.free();
  const modal = await open(page, format, Buffer.from(file));
  await modal.getByRole('button', { name: /문단 2.*서울/ }).click();
  await apply(page, '부산');
  const saved = new HwpDocument(await download(page, format));
  try {
    expect(JSON.parse(saved.getPageDef(0))).toMatchObject({ width: 84189, height: 119055 });
    expect(saved.getPageTextLayout(0)).toContain('부산');
    expect(saved.getPageTextLayout(0)).toContain('보존');
  } finally { saved.free(); }
});

test('landscape A3 HWPX without column metadata keeps its source and visible paper', async ({ page }) => {
  await ensureNodeDom();
  const zip = await JSZip.loadAsync(await serializeHwpx('<p>신청서</p><p>서울</p><p>보존</p>'));
  const part = 'Contents/section0.xml';
  const paper = 'landscape="NARROWLY" width="84189" height="119055"';
  const section = (await zip.file(part)!.async('string'))
    .replace(/<hp:ctrl><hp:colPr[^>]*\/><\/hp:ctrl>/, '')
    .replace('landscape="WIDELY" width="59528" height="84188"', paper);
  expect(section).toContain(paper);
  expect(section).not.toContain('colPr');
  zip.file(part, section);
  const modal = await open(page, 'hwpx', await zip.generateAsync({ type: 'nodebuffer' }));
  const ratio = () => modal.getByTestId('precise-page').evaluate((c: HTMLCanvasElement) => c.width / c.height);
  expect(await ratio()).toBeCloseTo(119055 / 84189, 2);
  await modal.getByRole('button', { name: /문단 2.*서울/ }).click();
  await apply(page, '부산');
  expect(await ratio()).toBeCloseTo(119055 / 84189, 2);
  const saved = await JSZip.loadAsync(await download(page, 'hwpx'));
  expect(await saved.file(part)!.async('string')).toBe(section.replace('서울', '부산'));
});

test('precise spreadsheet keeps the styled value on the correct sheet', async ({page}) => {
  const book = new ExcelJS.Workbook();
  for (const name of ['Budget', 'Keep']) {
    const cell = book.addWorksheet(name).getCell('B3');
    cell.value = 'Amount';
    cell.font = { bold: true };
  }
  const modal = await open(page, 'xlsx', Buffer.from(await book.xlsx.writeBuffer()));
  await modal.getByRole('button',{name:/Budget!B3/}).click();
  await apply(page, 'Total');
  const check = new ExcelJS.Workbook();
  await check.xlsx.load(Uint8Array.from(await download(page, 'xlsx')).buffer);
  expect(check.worksheets[0].getCell('B3').value).toBe('Total');
  expect(check.worksheets[0].getCell('B3').font.bold).toBe(true);
  expect(check.worksheets[1].getCell('B3').value).toBe('Amount');
});

test('precise slides select a shape independently of equal text on another slide', async ({page}) => {
  const deck = new PptxGenJS();
  for (let i = 0; i < 2; i++) deck.addSlide().addText('Name', {x:1, y:1, w:4, h:0.6, fontSize:18});
  const modal = await open(page,'pptx',Buffer.from(await deck.write({outputType:'arraybuffer'}) as ArrayBuffer));
  await modal.getByRole('button', { name:'다음 쪽' }).click();
  await modal.getByRole('button',{name:/2쪽 · 도형.*Name/}).click();
  await apply(page,'New');
  const zip = await JSZip.loadAsync(await download(page,'pptx'));
  expect(await zip.file('ppt/slides/slide1.xml')!.async('text')).toContain('Name');
  expect(await zip.file('ppt/slides/slide2.xml')!.async('text')).toContain('>New<');
});

test('clicking the second printed name selects its source and an unrelated region blocks the whole edit', async ({page}) => {
  const modal = await open(page, 'docx', await word());
  const canvas = modal.getByTestId('precise-page');
  // Locate the two lines by their ink, independently of the app's hit map.
  const lines = await canvas.evaluate((node: HTMLCanvasElement) => {
    const rect = node.getBoundingClientRect();
    const { width, height } = node;
    const pixels = node.getContext('2d')!.getImageData(0, 0, width, height).data;
    const rows: {top:number;bottom:number;left:number;right:number}[] = [];
    for (let y = 0; y < height; y++) {
      let left = width, right = -1;
      for (let x = 0; x < width; x++) {
        if (pixels[(y * width + x) * 4] < 190) { left = Math.min(left, x); right = x; }
      }
      if (right < 0) continue;
      const line = rows[rows.length - 1];
      if (!line || line.bottom + 2 < y) rows.push({top:y,bottom:y,left,right});
      else { line.bottom = y; line.left = Math.min(line.left, left); line.right = Math.max(line.right, right); }
    }
    return rows.map(r => ({
      x: rect.x + r.left * rect.width / width, right: rect.x + r.right * rect.width / width,
      y: rect.y + r.top * rect.height / height, bottom: rect.y + r.bottom * rect.height / height,
    }));
  });
  expect(lines).toHaveLength(2);
  await page.mouse.click(lines[1].x + 4, (lines[1].y + lines[1].bottom) / 2);
  await expect(modal.locator('label')).toContainText('문단 2');
  const draw = async (line: typeof lines[number]) => {
    await modal.getByRole('button',{name:'범위 지정'}).click();
    await page.mouse.move(line.x - 2, line.y - 3);
    await page.mouse.down();
    await page.mouse.move(line.right + 20, line.bottom + 3, {steps:4});
    await page.mouse.up();
  };
  await draw(lines[0]);
  await modal.getByLabel('수정할 내용').fill('Name DEF');
  await modal.getByTestId('precise-apply').click();
  await expect(modal.getByRole('alert')).toContainText('범위 밖');
  await expect(modal.getByRole('button', { name: '사본 저장' })).toBeDisabled();
  await draw(lines[1]);
  await expect(modal.getByLabel('수정할 내용')).toHaveValue('Name DEF');
  await modal.getByTestId('precise-apply').click();
  await expect(modal.getByTestId('precise-checked')).toBeVisible();
  await modal.getByLabel('정밀 편집 닫기').click();
  await modal.getByRole('button', {name:'변경 버리기'}).click();
  await page.getByTestId('precise-edit').click();
  await expect(modal.getByRole('button', { name: /문단 2.*Name ABC/ })).toBeVisible();
});

test('a live edit invalidates the precision draft before saving', async ({page}) => {
  const modal = await open(page, 'docx', await word());
  await modal.getByRole('button', { name: /문단 2.*Name ABC/ }).click();
  await apply(page, 'Name XYZ');
  await page.evaluate(() => {
    const api = (window as Window & { __OPENDOCS_AGENT__: {
      inspect(): { summary: { revision: string; anchors: { target: string }[] } };
      applyOps(ops: unknown[]): unknown;
    } }).__OPENDOCS_AGENT__;
    const { revision, anchors } = api.inspect().summary;
    api.applyOps([{ op: 'replace_range', target: anchors[1].target, revision, start:5,
      end:8, expectedText:'ABC', text:'New' }]);
  });
  await expect(modal).toHaveCount(0);
  await page.getByTestId('precise-edit').click();
  await expect(modal.getByRole('button', { name: /문단 2.*Name New/ })).toBeVisible();
});
