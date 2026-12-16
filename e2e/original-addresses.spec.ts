import { readFile } from 'node:fs/promises';
import { expect, test, type Page } from '@playwright/test';
import fontkit from '@pdf-lib/fontkit';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';

async function openFile(page: Page, name: string, buffer: Buffer) {
  await page.goto('/');
  await page.evaluate(() => {
    for (const api of ['showOpenFilePicker', 'showSaveFilePicker']) {
      Object.defineProperty(window, api, { value: undefined });
    }
  });
  const chooser = page.waitForEvent('filechooser');
  await page.getByTitle(/파일 열기/).first().click();
  await (await chooser).setFiles({ name, mimeType: 'application/octet-stream', buffer });
}

async function saveCopy(page: Page) {
  const download = page.waitForEvent('download');
  await page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click();
  return readFile((await (await download).path())!);
}

for (const format of ['xlsx', 'pptx']) {
  test(`${format} keeps navigation, search, text edits and undo available while blocking structural controls`, async ({ page }, info) => {
    if (format === 'pptx') {
      const deck = new PptxGenJS();
      deck.addSlide().addText('First', { x: 1, y: 1, w: 4, h: 0.6, fontSize: 16 });
      deck.addSlide().addText('Second', { x: 1, y: 1, w: 4, h: 0.6, fontSize: 16 });
      await openFile(page, 'protect.pptx', Buffer.from(await deck.write({ outputType: 'arraybuffer' }) as ArrayBuffer));
    } else {
      const book = new ExcelJS.Workbook();
      book.addWorksheet('First').getCell('A1').value = 'First';
      book.addWorksheet('Second').getCell('A1').value = 'Second';
      await openFile(page, 'protect.xlsx', Buffer.from(await book.xlsx.writeBuffer()));
    }
    await page.getByTestId(`${format}-mode-edit`).click();
    await expect(page.getByText(/원본 고정을 해제하세요/)).toBeVisible();
    const structural = page.getByTitle(format === 'xlsx' ? '선택한 행 위에 빈 행 삽입' : '표 추가');
    await expect(structural).toBeDisabled();
    if (format === 'xlsx') {
      await expect(page.getByTitle('새 시트 추가')).toBeDisabled();
      await page.getByRole('button', { name: 'Second' }).click();
    }
    await page.getByRole('button', { name: format === 'xlsx' ? '찾기' : '슬라이드 검색', exact: true }).click();
    await page.getByPlaceholder('문서 내 검색…').fill('Second');
    await page.getByRole('button', { name: '검색 닫기' }).click();
    await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
    const input = format === 'xlsx' ? page.getByPlaceholder(/값 또는 수식 입력/)
      : page.getByTestId('slide-element').locator('textarea');
    await expect(input).toHaveValue('Second');
    await input.fill('Edited');
    await page.getByTestId('compare-edits').click();
    const comparison = page.getByTestId('layout-comparison');
    await expect(comparison).toContainText('픽셀 차이가 없습니다');
    await comparison.getByRole('button', { name: '전체 쪽 검사' }).click();
    await expect(comparison.getByTestId('compare-progress')).toContainText('전체 2쪽 검사 완료 · 차이 1쪽');
    expect(await comparison.getByLabel('차이가 있는 쪽').locator('option:enabled').allTextContents()).toEqual(['2쪽 · 화면 차이']);
    if (format === 'xlsx') await comparison.getByLabel('차이가 있는 쪽').selectOption('1');
    else await comparison.getByRole('button', { name: '다음 차이 찾기' }).click();
    await expect(comparison).toContainText('2쪽에서');
    await comparison.getByRole('button', { name: '비교 닫기' }).click();
    await expect(input).toHaveValue('Edited');
    await page.getByRole('button', { name: '실행 취소', exact: true }).click();
    await expect(input).toHaveValue('Second');
    if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath(`locked-${format}.png`) });
    await page.getByTestId('layout-lock').click();
    await expect(structural).toBeEnabled();
  });

  test(`${format} fits a slight overrun while preserving neighbouring source styles`, async ({ page }) => {
    if (format === 'pptx') {
      const deck = new PptxGenJS();
      deck.addSlide().addText('Name', { x: 1, y: 1, w: 2, h: 0.42, fontSize: 16 });
      await openFile(page, 'fit.pptx', Buffer.from(await deck.write({ outputType: 'arraybuffer' }) as ArrayBuffer));
      await page.getByTestId('pptx-layout-target').first().dblclick();
      const editor = page.getByTestId('pptx-layout-text-editor');
      await editor.fill('NWWWWWWWWW');
      await editor.press('Escape');
      const zip = await JSZip.loadAsync(await saveCopy(page));
      const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
      expect(xml).toMatch(/sz="1600"[^>]*>[\s\S]*?<a:t>N<\/a:t>/);
      expect(xml).toMatch(/spc="-\d+"[\s\S]*?<a:t>WWWWWWWWW<\/a:t>/);
    } else {
      const book = new ExcelJS.Workbook();
      const sheet = book.addWorksheet('Form');
      sheet.getColumn('A').width = 8.75;
      sheet.getCell('A1').value = 'Name';
      sheet.getCell('B1').value = 'Total';
      for (const ref of ['A1', 'B1']) sheet.getCell(ref).font = { name: 'Carlito', size: 11 };
      await openFile(page, 'fit.xlsx', Buffer.from(await book.xlsx.writeBuffer()));
      // XLSX column units depend on the host's default digit width. Fill the
      // rendered column including its padding, just beyond the usable width.
      const width = await page.getByTestId('xlsx-live-selection').evaluate(el => el.getBoundingClientRect().width);
      const font = fontkit.create(await readFile('src/assets/fonts/Carlito-Regular.ttf'));
      const advance = font.layout('X').advanceWidth * Math.round(11 * 96 / 72) / font.unitsPerEm;
      const label = 'X'.repeat(Math.round(width / advance));
      await page.getByRole('textbox', { name: '셀 값 또는 수식' }).fill(label);
      const reloaded = new ExcelJS.Workbook();
      await reloaded.xlsx.load(await saveCopy(page) as unknown as Parameters<typeof reloaded.xlsx.load>[0]);
      const result = reloaded.getWorksheet('Form')!;
      expect(result.getCell('A1').text).toBe(label);
      expect(result.getCell('B1').text).toBe('Total');
      expect(result.getCell('A1').alignment.shrinkToFit).toBe(true);
      expect(result.getCell('B1').alignment?.shrinkToFit).toBeFalsy();
    }
  });

  test(`${format} checks overflow before download and preserves the edit when unlocked`, async ({ page }, info) => {
    const value = 'WWWW '.repeat(36).trim();
    if (format === 'pptx') {
      const deck = new PptxGenJS();
      deck.addSlide().addText('Name', { x: 1, y: 1, w: 2, h: 0.55, fontSize: 16 });
      await openFile(page, 'check.pptx', Buffer.from(await deck.write({ outputType: 'arraybuffer' }) as ArrayBuffer));
      await page.getByTestId('pptx-layout-target').first().dblclick();
      const editor = page.getByTestId('pptx-layout-text-editor');
      await editor.fill(value);
      await editor.press('Escape');
    } else {
      const book = new ExcelJS.Workbook();
      book.addWorksheet('Form').getCell('A1').value = 'Name';
      await openFile(page, 'check.xlsx', Buffer.from(await book.xlsx.writeBuffer()));
      await page.getByRole('textbox', { name: '셀 값 또는 수식' }).fill(value);
    }
    const lock = page.getByTestId('layout-lock');
    await expect(lock).toHaveAttribute('aria-pressed', 'true');
    let downloads = 0;
    page.on('download', () => downloads++);
    await page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click();
    await expect(page.getByTestId('toast')).toContainText(format === 'xlsx' ? 'Form!A1' : '1번 슬라이드');
    expect(downloads).toBe(0);
    if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath(`overflow-${format}.png`) });
    await lock.click();
    await expect(lock).toHaveAttribute('aria-pressed', 'false');
    const bytes = await saveCopy(page);
    if (format === 'pptx') {
      const zip = await JSZip.loadAsync(bytes);
      expect(await zip.file('ppt/slides/slide1.xml')!.async('string')).toContain(value);
    } else {
      const book = new ExcelJS.Workbook();
      await book.xlsx.load(bytes as unknown as Parameters<typeof book.xlsx.load>[0]);
      expect(book.getWorksheet('Form')!.getCell('A1').text).toBe(value);
    }
    expect(downloads).toBe(1);
  });
}

test('PPTX saves the selected duplicate, retains separate run formatting and does not race notes or undo', async ({ page }, info) => {
  const deck = new PptxGenJS();
  const slide = deck.addSlide();
  for (const y of [1, 2]) {
    slide.addText([{ text: 'Name ' }, { text: 'Jane', options: { bold: true } }, { text: ' (sign)' }],
      { x: 1, y, w: 6, h: 0.75, fontSize: 20 });
  }
  slide.addNotes('Original speaker notes');
  await openFile(page, 'forms.pptx', Buffer.from(await deck.write({ outputType: 'arraybuffer' }) as ArrayBuffer));
  const second = page.getByTestId('pptx-layout-target').nth(1);
  await second.dblclick();
  const editor = page.getByTestId('pptx-layout-text-editor');
  await expect(editor).toHaveValue('Name Jane (sign)');
  await editor.fill('Name Minseo (sign)');
  await editor.press('Escape');
  await page.getByRole('button', { name: '실행 취소', exact: true }).click();
  await second.dblclick();
  await expect(editor).toHaveValue('Name Jane (sign)');
  await editor.press('Escape');
  await page.getByRole('button', { name: '다시 실행', exact: true }).click();
  await page.getByTestId('pptx-notes-toggle').click();
  await page.getByRole('textbox', { name: '발표자 노트' }).fill('Edited speaker notes');
  const archive = await JSZip.loadAsync(await saveCopy(page));
  const xml = await archive.file('ppt/slides/slide1.xml')!.async('string');
  const runs = await page.evaluate((source) => {
    const doc = new DOMParser().parseFromString(source, 'application/xml');
    return Array.from(doc.getElementsByTagNameNS('*', 'r'), (run) => ({
      text: run.textContent, bold: run.getElementsByTagNameNS('*', 'rPr')[0]?.getAttribute('b') === '1',
    }));
  }, xml);
  expect(runs.filter((r) => r.bold).map((r) => r.text)).toEqual(['Jane', 'Minseo']);
  expect(await archive.file('ppt/notesSlides/notesSlide1.xml')!.async('string')).toContain('Edited speaker notes');
  await second.dblclick();
  await expect(editor).toHaveValue('Name Minseo (sign)');
  await editor.fill('Name Mina (sign)');
  const again = await JSZip.loadAsync(await saveCopy(page));
  expect(await again.file('ppt/slides/slide1.xml')!.async('string')).toContain('Mina');
  expect(await again.file('ppt/notesSlides/notesSlide1.xml')!.async('string')).toContain('Edited speaker notes');
  await expect(second).toHaveAccessibleName('텍스트: Name Mina (sign)');
  await expect(page.getByTestId('pptx-layout-canvas')).toHaveAttribute('aria-busy', 'false');
  await expect(page.getByTestId('pptx-layout-view').getByRole('status')).toContainText('텍스트를 눌러');
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('presentation.png') });
});

test('XLSX edits only the addressed copy of a shared rich string across undo and redo', async ({ page }, info) => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Forms');
  sheet.getColumn(1).width = 32;
  for (const cell of ['A1', 'A2']) {
    sheet.getCell(cell).value = { richText: [
      { text: 'Name ' }, { text: 'Jane', font: { bold: true } }, { text: ' (sign)' },
    ] };
  }
  await openFile(page, 'forms.xlsx', Buffer.from(await book.xlsx.writeBuffer()));
  const input = page.getByRole('textbox', { name: '셀 값 또는 수식' });
  await expect(input).toBeEnabled();
  await input.fill('Name Minseo (sign)');
  await page.getByRole('button', { name: '실행 취소', exact: true }).click();
  await expect(input).toHaveValue('Name Jane (sign)');
  await page.getByRole('button', { name: '다시 실행', exact: true }).click();
  await expect(input).toHaveValue('Name Minseo (sign)');
  const reloaded = new ExcelJS.Workbook();
  await reloaded.xlsx.load(await saveCopy(page) as unknown as Parameters<typeof reloaded.xlsx.load>[0]);
  const restored = reloaded.getWorksheet('Forms')!;
  const rich = restored.getCell('A1').value as ExcelJS.CellRichTextValue;
  expect(rich.richText[1]).toMatchObject({ text: 'Minseo', font: { bold: true } });
  expect(restored.getCell('A2').text).toBe('Name Jane (sign)');
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('spreadsheet.png') });
});
