import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { expect, test, type Page } from '@playwright/test';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { PDFDocument } from 'pdf-lib';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import PptxGenJS from 'pptxgenjs';
import tauriConfig from '../src-tauri/tauri.conf.json' with { type: 'json' };

const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006';
const packageRelationships = 'http://schemas.openxmlformats.org/package/2006/relationships';

async function makeWorkbook() {
  const book = new ExcelJS.Workbook();
  const budget = book.addWorksheet('Budget');
  budget.columns = [{ width: 19 }, { width: 20 }, { width: 14 }, { width: 13 }];
  budget.views = [{ state: 'frozen', ySplit: 1 }];
  budget.pageSetup = { ...budget.pageSetup, printArea: 'A1:I20', paperSize: 9, orientation: 'landscape', fitToPage: false };
  budget.pageSetup.printTitlesRow = '1:1';
  budget.addRows([['분기별 예산', '금액', '비율'], ['Q1', 12500, 0.125], ['Q2', 21500, 0.215], ['Q3', 35000, 0.35]]);
  budget.getRow(1).height = 26;
  budget.getCell('A1').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF17548B' } };
  budget.getCell('A1').font = { bold: true, color: { argb: 'FFFFFFFF' } };
  budget.getCell('B2').numFmt = '"₩"#,##0';
  budget.getCell('C2').numFmt = '0.0%';
  budget.getCell('B2').border = { bottom: { style: 'thick', color: { argb: 'FF216D42' } } };
  budget.getRow(16).addPageBreak();
  budget.getCell('J17').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF00FF' } };
  const notes = book.addWorksheet('Notes', { pageSetup: { paperSize: 5, orientation: 'portrait' } });
  notes.getCell('A1').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF7D3F91' } };
  const hidden = book.addWorksheet('Hidden');
  hidden.getCell('A1').value = 'hidden';
  hidden.state = 'hidden';

  // ExcelJS does not author charts. Reuse PptxGenJS's DrawingML chart and attach it as a worksheet drawing.
  const deck = new PptxGenJS();
  deck.addSlide().addChart(deck.ChartType.bar, [{ name: 'Budget', labels: ['Q1', 'Q2', 'Q3'], values: [12500, 21500, 35000] }], {
    x: 1, y: 1, w: 4, h: 3, barDir: 'col', showLegend: false, chartColors: ['D94868'],
  });
  const chartSource = await JSZip.loadAsync(await deck.write({ outputType: 'nodebuffer' }) as Uint8Array);
  const chartPath = Object.keys(chartSource.files).find((path) => /^ppt\/charts\/chart\d+\.xml$/.test(path))!;
  const chart = (await chartSource.file(chartPath)!.async('string'))
    .replace(/<c:externalData\b[\s\S]*?<\/c:externalData>/, '')
    .replace(/Sheet1!/g, 'Budget!');
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const sheetPath = 'xl/worksheets/sheet1.xml';
  zip.file(sheetPath, (await zip.file(sheetPath)!.async('string')).replace('</worksheet>', '<drawing r:id="rIdDrawing"/></worksheet>'));
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', `<Relationships xmlns="${packageRelationships}"><Relationship Id="rIdDrawing" Type="${relationships}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`);
  zip.file('xl/drawings/_rels/drawing1.xml.rels', `<Relationships xmlns="${packageRelationships}"><Relationship Id="rIdChart" Type="${relationships}/chart" Target="../charts/chart1.xml"/></Relationships>`);
  zip.file('xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="${drawing}/spreadsheetDrawing" xmlns:a="${drawing}/main" xmlns:c="${drawing}/chart" xmlns:r="${relationships}">
    <xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Budget chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
    <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${drawing}/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic>
    </xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`);
  zip.file('xl/charts/chart1.xml', chart);
  zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml')!.async('string')).replace('</Types>',
    '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' +
    '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'));
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function openWorkbook(page: Page, bytes: Buffer) {
  await page.route('**/', async (route) => {
    const response = await route.fetch();
    await route.fulfill({ response, headers: { ...response.headers(), 'content-security-policy': tauriConfig.app.security.csp } });
  });
  await page.goto('/');
  await page.evaluate(() => {
    for (const api of ['showOpenFilePicker', 'showSaveFilePicker']) Object.defineProperty(window, api, { value: undefined });
  });
  const chooser = page.waitForEvent('filechooser');
  await page.getByTitle(/파일 열기/).first().click();
  await (await chooser).setFiles({ name: 'layout-test.xlsx', mimeType, buffer: bytes });
  await expect(page.getByTestId('xlsx-mode-layout')).toBeVisible();
}

async function colors(page: Page) {
  return page.getByTestId('xlsx-layout-sheet').locator('canvas').first().evaluate((node) => {
    const canvas = node as HTMLCanvasElement;
    const data = canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height).data;
    const counts = { fill: 0, border: 0, chart: 0, notes: 0 };
    for (let i = 0; i < data.length; i += 4) {
      const [r, g, b] = [data[i], data[i + 1], data[i + 2]];
      if (r === 23 && g === 84 && b === 139) counts.fill++;
      if (r === 33 && g === 109 && b === 66) counts.border++;
      if (r === 217 && g === 72 && b === 104) counts.chart++;
      if (r === 125 && g === 63 && b === 145) counts.notes++;
    }
    return counts;
  });
}

test('XLSX original view renders workbook styling, chart and sheets while preserving the save path', async ({ page }, info) => {
  const errors: string[] = [];
  const external: string[] = [];
  const wasm: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  page.on('request', (request) => {
    const url = request.url();
    if (!/^https?:/.test(url)) return;
    if (new URL(url).hostname !== '127.0.0.1') external.push(url);
    if (url.includes('xlsx_parser_bg')) wasm.push(url);
  });
  const bytes = await makeWorkbook();
  if (process.env.OPENDOCS_QA_CAPTURES) {
    await mkdir(info.outputDir, { recursive: true });
    await writeFile(info.outputPath('layout-test.xlsx'), bytes);
  }
  await openWorkbook(page, bytes);
  const original = page.getByTestId('xlsx-mode-layout');
  const edit = page.getByTestId('xlsx-mode-edit');
  const preview = page.getByTestId('xlsx-layout-view');
  const sheet = page.getByTestId('xlsx-layout-sheet');
  await expect(edit).toHaveAttribute('aria-pressed', 'true');
  expect(wasm).toHaveLength(0);
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('xlsx-edit.png') });
  await original.click();
  await expect(sheet.locator('canvas').first()).toBeVisible();
  expect(wasm).toHaveLength(1);
  await expect.poll(async () => (await colors(page)).chart).toBeGreaterThan(100);
  const first = await colors(page);
  expect(first.fill).toBeGreaterThan(100);
  expect(first.border).toBeGreaterThan(20);
  expect(first.chart).toBeGreaterThan(100);
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('xlsx-original.png') });
  await expect(sheet.getByText('Hidden', { exact: true })).toBeHidden();
  await sheet.getByText('Notes', { exact: true }).click();
  await expect.poll(async () => (await colors(page)).notes).toBeGreaterThan(100);
  await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
  const [unchanged] = await Promise.all([
    page.waitForEvent('download'),
    page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click(),
  ]);
  expect(await readFile((await unchanged.path())!)).toEqual(bytes);

  await page.setViewportSize({ width: 390, height: 844 });
  await sheet.getByText('Budget', { exact: true }).click();
  await expect.poll(async () => (await colors(page)).fill).toBeGreaterThan(100);
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(390);
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('xlsx-mobile.png') });
  await page.setViewportSize({ width: 1280, height: 800 });
  await edit.click();
  await page.locator('td[data-row="1"][data-col="1"]').click();
  await page.getByPlaceholder(/값 또는 수식 입력/).fill('18000');
  await original.click();
  await expect(preview).toContainText('저장하지 않은 편집은 표시되지 않습니다.');
  await page.keyboard.press('ControlOrMeta+z');
  await edit.click();
  await expect(page.getByPlaceholder(/값 또는 수식 입력/)).toHaveValue('18000');
  const [edited] = await Promise.all([
    page.waitForEvent('download'),
    page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click(),
  ]);
  const saved = await JSZip.loadAsync(await readFile((await edited.path())!));
  const before = await JSZip.loadAsync(bytes);
  const parts = Object.keys(before.files).filter((path) => !before.files[path].dir && path !== 'xl/worksheets/sheet1.xml');
  for (const part of parts) expect(await saved.file(part)!.async('base64'), part).toBe(await before.file(part)!.async('base64'));
  expect(await saved.file('xl/worksheets/sheet1.xml')!.async('string')).toMatch(/<c\b[^>]*r="B2"[^>]*>\s*<v>18000<\/v>/);
  await original.click();
  await expect(preview).toContainText('읽기 전용');
  await expect.poll(async () => (await colors(page)).chart).toBeGreaterThan(100);
  expect(external).toEqual([]);
  expect(errors).toEqual([]);
});

test('XLSX original print respects print areas, manual breaks, repeating rows and sheet paper sizes', async ({ page, context }, info) => {
  await openWorkbook(page, await makeWorkbook());
  const showPrint = () => page.getByTestId('print-modal-btn').click();
  const modal = page.getByTestId('print-modal');
  const close = () => modal.getByRole('button', { name: '인쇄 창 닫기' }).click();
  const frame = modal.frameLocator('iframe');
  const images = frame.locator('.xlsx-print-page img');
  const confirm = page.getByTestId('print-confirm-btn');
  const source = modal.getByLabel('인쇄 기준');
  await showPrint();
  await expect(source).toHaveValue('original');
  await expect(modal.getByLabel('용지 크기')).toHaveCount(0);
  await expect(modal.getByLabel('셀 눈금선 인쇄')).toHaveCount(0);
  await expect(images).toHaveCount(2);
  await expect(confirm).toBeEnabled();
  const matches = await images.evaluateAll((nodes) => {
    const canvas = document.createElement('canvas');
    const ctx = canvas.getContext('2d')!;
    return nodes.map((node) => {
      const image = node as HTMLImageElement;
      canvas.width = image.naturalWidth;
      canvas.height = image.naturalHeight;
      ctx.drawImage(image, 0, 0);
      const { data } = ctx.getImageData(0, 0, canvas.width, canvas.height);
      const counts = { fill: 0, chart: 0, border: 0, outside: 0 };
      for (let i = 0; i < data.length; i += 4) {
        const r = data[i], g = data[i + 1], b = data[i + 2];
        if (r === 23 && g === 84 && b === 139) counts.fill++;
        if (r === 217 && g === 72 && b === 104) counts.chart++;
        if (r === 33 && g === 109 && b === 66) counts.border++;
        if (r === 255 && g === 0 && b === 255) counts.outside++;
      }
      return counts;
    });
  });
  expect(matches[0].fill).toBeGreaterThan(100);
  expect(matches[0].chart).toBeGreaterThan(100);
  expect(matches[0].border).toBeGreaterThan(20);
  expect(matches[1].fill).toBeGreaterThan(100);
  expect(matches[1].chart).toBe(0);
  expect(matches.map((v) => v.outside)).toEqual([0, 0]);

  await modal.getByRole('button', { name: '보이는 시트 전체' }).click();
  await expect(images).toHaveCount(3);
  await expect(images.last()).toHaveAttribute('alt', /^Notes/);
  await expect(confirm).toBeEnabled();
  await frame.locator('body').evaluate(() => { window.print = () => { document.body.dataset.printRequested = 'true'; }; });
  await confirm.click();
  await expect(frame.locator('body')).toHaveAttribute('data-print-requested', 'true');
  const html = await modal.locator('iframe').getAttribute('srcdoc');
  const printPage = await context.newPage();
  try {
    await printPage.setContent(html!, { waitUntil: 'load' });
    const pdfBytes = await printPage.pdf({ preferCSSPageSize: true, printBackground: true });
    const pdf = await PDFDocument.load(pdfBytes);
    expect(pdf.getPages().map((p) => [Math.round(p.getWidth()), Math.round(p.getHeight())])).toEqual([[842, 595], [842, 595], [612, 1008]]);
    if (process.env.OPENDOCS_QA_CAPTURES) {
      await mkdir(info.outputDir, { recursive: true });
      await writeFile(info.outputPath('xlsx-original-print.pdf'), pdfBytes);
    }
  } finally {
    await printPage.close();
  }
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('xlsx-print-preview.png') });
  await close();

  await page.getByTestId('xlsx-mode-layout').click();
  await page.getByTestId('xlsx-layout-sheet').getByText('Notes', { exact: true }).click();
  await expect.poll(async () => (await colors(page)).notes).toBeGreaterThan(100);
  await showPrint();
  await expect(source).toHaveValue('original');
  await expect(images).toHaveCount(1);
  await expect(images.first()).toHaveAttribute('alt', /^Notes/);
  await close();
  await page.getByTestId('xlsx-mode-edit').click();
  await page.locator('td[data-row="0"][data-col="0"]').click();
  await page.getByPlaceholder(/값 또는 수식 입력/).fill('Not saved');
  await showPrint();
  await expect(source).toHaveValue('editor');
  await expect(frame.locator('.sheet-section')).toContainText('Not saved');
  await source.selectOption('original');
  await expect(modal).toContainText('저장하지 않은 편집은 포함되지 않습니다.');
  await expect(images).toHaveCount(1);
});

test('XLSX original print fits wide and tall areas onto one page without dropping cells', async ({ page }) => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Fit', { pageSetup: {
    paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1,
  } });
  sheet.pageSetup.printArea = 'C4:T100';
  sheet.getCell('B4').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF00FF' } };
  sheet.getCell('C4').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF17548B' } };
  sheet.getCell('T100').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF216D42' } };
  await openWorkbook(page, Buffer.from(await book.xlsx.writeBuffer()));
  await page.getByTestId('print-modal-btn').click();
  const image = page.getByTestId('print-modal').frameLocator('iframe').locator('.xlsx-print-page img');
  await expect(image).toHaveCount(1);
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
  const colors = await image.evaluate((node) => {
    const img = node as HTMLImageElement;
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    const ctx = canvas.getContext('2d')!;
    ctx.drawImage(img, 0, 0);
    const { data } = ctx.getImageData(0, 0, canvas.width, canvas.height);
    const counts = { start: 0, end: 0, outside: 0 };
    for (let i = 0; i < data.length; i += 4) {
      const r = data[i], g = data[i + 1], b = data[i + 2];
      if (r === 23 && g === 84 && b === 139) counts.start++;
      if (r === 33 && g === 109 && b === 66) counts.end++;
      if (r === 255 && g === 0 && b === 255) counts.outside++;
    }
    return counts;
  });
  expect(colors.start).toBeGreaterThan(20);
  expect(colors.end).toBeGreaterThan(20);
  expect(colors.outside).toBe(0);
});

test('XLSX original PDF includes saved first, even and odd headers and only printed cell text', async ({ page }) => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Accounts');
  sheet.columns = [{ width: 25 }, { width: 20 }, { width: 15 }, { width: 20 }];
  sheet.pageSetup = { ...sheet.pageSetup, printArea: 'A1:D30', printTitlesRow: '1:1', firstPageNumber: 7, fitToPage: false };
  sheet.headerFooter = {
    differentFirst: true, differentOddEven: true,
    firstHeader: '&L&KBA0D20 첫 장 && &A&C &F&R Page &P of &N',
    firstFooter: '&L First footer',
    evenHeader: '&L&K078032 Even &P',
    evenFooter: '&R Even footer',
    oddHeader: '&L&K8D138B Odd &P',
    oddFooter: '&C Odd footer',
  };
  sheet.getCell('A1').value = '반복 제목';
  sheet.getCell('A2').value = { formula: '1/8', result: 0.125 };
  sheet.getCell('A2').numFmt = '0.0%';
  sheet.getCell('B2').value = 'VISIBLE FIRST';
  sheet.getCell('A3').value = 'HIDDEN ROW';
  sheet.getRow(3).hidden = true;
  sheet.getCell('C2').value = 'HIDDEN COLUMN';
  sheet.getColumn('C').hidden = true;
  sheet.getCell('E2').value = 'OUTSIDE RANGE';
  sheet.getCell('A11').value = 'VISIBLE SECOND';
  sheet.getCell('A21').value = 'VISIBLE THIRD';
  sheet.getRow(10).addPageBreak();
  sheet.getRow(20).addPageBreak();
  const hidden = book.addWorksheet('Hidden');
  hidden.getCell('A1').value = 'HIDDEN SHEET';
  hidden.state = 'hidden';
  await openWorkbook(page, Buffer.from(await book.xlsx.writeBuffer()));
  await page.getByTestId('print-modal-btn').click();
  const modal = page.getByTestId('print-modal');
  await modal.getByRole('button', { name: '보이는 시트 전체' }).click();
  const images = modal.frameLocator('iframe').locator('.xlsx-print-page img');
  await expect(images).toHaveCount(3);
  const ink = await images.evaluateAll((nodes) => nodes.map((node, index) => {
    const img = node as HTMLImageElement;
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth;
    canvas.height = Math.round(img.naturalHeight * 0.065);
    const ctx = canvas.getContext('2d')!;
    ctx.drawImage(img, 0, 0);
    const { data } = ctx.getImageData(0, 0, canvas.width, canvas.height);
    const [r, g, b] = [[186, 13, 32], [7, 128, 50], [141, 19, 139]][index];
    let matches = 0;
    for (let p = 0; p < data.length; p += 4) if (data[p] === r && data[p + 1] === g && data[p + 2] === b) matches++;
    return matches;
  }));
  for (const coloredPixels of ink) expect(coloredPixels).toBeGreaterThan(20);

  const [download] = await Promise.all([
    page.waitForEvent('download'),
    modal.getByTestId('print-save-pdf-btn').click(),
  ]);
  const pdf = await getDocument({ data: Uint8Array.from(await readFile((await download.path())!)), isEvalSupported: false }).promise;
  try {
    expect(pdf.numPages).toBe(3);
    const text = await Promise.all([1, 2, 3].map(async (n) => {
      const content = await (await pdf.getPage(n)).getTextContent();
      return content.items.flatMap((item) => 'str' in item ? item.str : []).join(' ').replace(/\s+/g, ' ');
    }));
    expect(text[0]).toContain('첫 장 & Accounts');
    expect(text[0]).toContain('layout-test.xlsx');
    expect(text[0]).toContain('Page 7 of 3');
    expect(text[0]).toContain('First footer');
    expect(text[0]).toContain('12.5%');
    expect(text[0]).toContain('VISIBLE FIRST');
    expect(text[1]).toContain('Even 8');
    expect(text[1]).toContain('Even footer');
    expect(text[1]).toContain('VISIBLE SECOND');
    expect(text[2]).toContain('Odd 9');
    expect(text[2]).toContain('Odd footer');
    expect(text[2]).toContain('VISIBLE THIRD');
    for (const pageText of text) {
      expect(pageText).toContain('반복 제목');
      expect(pageText).not.toMatch(/HIDDEN|OUTSIDE RANGE/);
    }
  } finally {
    await pdf.destroy();
  }
});

test('XLSX view and print fall back to cell editing if WASM fails', async ({ page }) => {
  await page.route('**/xlsx_parser_bg-*.wasm', (route) => route.abort());
  await openWorkbook(page, await makeWorkbook());
  await page.getByTestId('xlsx-mode-layout').click();
  await expect(page.getByText('원본 양식을 표시할 수 없습니다.')).toBeVisible({ timeout: 20_000 });
  await page.getByRole('button', { name: '편집으로 돌아가기' }).click();
  await expect(page.getByPlaceholder(/값 또는 수식 입력/)).toBeVisible();
  await page.getByTestId('print-modal-btn').click();
  const modal = page.getByTestId('print-modal');
  await expect(modal).toContainText('원본 양식을 준비하지 못해 편집 내용으로 표시합니다.');
  await expect(modal.frameLocator('iframe').locator('.sheet-section')).toContainText('Budget');
  await expect(page.getByTestId('print-confirm-btn')).toBeDisabled();
  await modal.getByRole('checkbox', { name: '편집 내용을 인쇄합니다' }).check();
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
});
