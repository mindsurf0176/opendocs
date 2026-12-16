import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { expect, test, type Page } from '@playwright/test';
import { Document, Footer, Header, Packer, PageBreak, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } from 'docx';
import JSZip from 'jszip';
import { PDFDocument } from 'pdf-lib';
import tauriConfig from '../src-tauri/tauri.conf.json' with { type: 'json' };

async function makeDocx() {
  const document = new Document({
    sections: [{
      properties: { page: { size: { width: 10000, height: 14000 }, margin: { top: 1200, bottom: 1200, left: 1300, right: 1300 } } },
      headers: { default: new Header({ children: [new Paragraph({ children: [new TextRun({ text: 'DOCUMENT HEADER', color: '1456B4', bold: true, size: 26 })] })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ children: [new TextRun({ text: 'DOCUMENT FOOTER', color: 'A52639', bold: true, size: 26 })] })] }) },
      children: [
        new Paragraph({ children: [new TextRun({ text: 'Quarterly report · 분기 보고서', size: 40, bold: true })] }),
        new Paragraph('First page with a shaded table.'),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [new TableRow({ children: [new TableCell({
            shading: { fill: 'DCECFB' },
            children: [new Paragraph('Approved budget'), new Paragraph('Quarterly total')],
          })] })],
        }),
        new Paragraph({ children: [new PageBreak(), new TextRun({ text: 'Second page · 두 번째 쪽', size: 38, color: '14784D' })] }),
      ],
    }],
  });
  return Packer.toBuffer(document);
}

async function openDocx(page: Page, bytes: Buffer) {
  await page.route('**/', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      headers: { ...response.headers(), 'content-security-policy': tauriConfig.app.security.csp },
    });
  });
  await page.goto('/');
  await page.evaluate(() => {
    for (const api of ['showOpenFilePicker', 'showSaveFilePicker']) {
      Object.defineProperty(window, api, { value: undefined });
    }
  });
  const chooserPending = page.waitForEvent('filechooser');
  await page.getByTitle(/파일 열기/).first().click();
  await (await chooserPending).setFiles({
    name: 'layout-test.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: bytes,
  });
  await expect(page.getByTestId('docx-layout-view')).toBeVisible();
}

test('DOCX original view renders page breaks, headers, footers and table shading without changing the file', async ({ page }, info) => {
  const wasmRequests: string[] = [];
  const externalRequests: string[] = [];
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  page.on('request', (request) => {
    const url = request.url();
    if (!/^https?:/.test(url)) return;
    if (new URL(url).hostname !== '127.0.0.1') externalRequests.push(url);
    if (url.includes('docx_parser_bg')) wasmRequests.push(url);
  });
  const docx = await makeDocx();
  if (process.env.OPENDOCS_QA_CAPTURES) {
    await mkdir(info.outputDir, { recursive: true });
    await writeFile(info.outputPath('layout-test.docx'), docx);
  }
  await openDocx(page, docx);
  const layout = page.getByTestId('docx-mode-layout');
  const canvas = page.getByTestId('docx-layout-canvas');
  const editor = page.locator('.rich-editor-content .ProseMirror');
  await expect(canvas).toBeVisible();
  await expect(editor).toBeHidden();
  await expect(page.getByTestId('docx-layout-view')).toContainText('1 / 2');
  expect(wasmRequests).toHaveLength(1);
  const measurePage = () => canvas.evaluate((node) => {
    const c = node as HTMLCanvasElement;
    const data = c.getContext('2d')!.getImageData(0, 0, c.width, c.height).data;
    const pixels = { header: 0, footer: 0, shaded: 0, second: 0 };
    for (let n = 0; n < data.length; n += 4) {
      const y = Math.floor(n / (4 * c.width)) / c.height;
      const [r, g, b] = [data[n], data[n + 1], data[n + 2]];
      if (y < 0.15 && r === 20 && g === 86 && b === 180) pixels.header++;
      if (y > 0.85 && r === 165 && g === 38 && b === 57) pixels.footer++;
      if (r === 220 && g === 236 && b === 251) pixels.shaded++;
      if (r === 20 && g === 120 && b === 77) pixels.second++;
    }
    return { ...pixels, ratio: c.width / c.height };
  });
  const first = await measurePage();
  expect(first.ratio).toBeCloseTo(10 / 14, 2);
  expect(first.header).toBeGreaterThan(20);
  expect(first.footer).toBeGreaterThan(20);
  expect(first.shaded).toBeGreaterThan(100);
  expect(first.second).toBe(0);
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('docx-original.png') });
  await page.getByRole('button', { name: '다음 쪽' }).click();
  await expect(canvas).toHaveAccessibleName('원본 2쪽');
  await expect(canvas).toBeVisible();
  const second = await measurePage();
  expect(second.header).toBeGreaterThan(20);
  expect(second.footer).toBeGreaterThan(20);
  expect(second.second).toBeGreaterThan(20);
  expect(second.shaded).toBe(0);
  const downloadPending = page.waitForEvent('download');
  await page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click();
  const download = await downloadPending;
  expect(await readFile((await download.path())!)).toEqual(docx);
  await page.setViewportSize({ width: 390, height: 844 });
  await page.getByRole('button', { name: '이전 쪽' }).click();
  await expect(canvas).toBeVisible();
  expect((await canvas.boundingBox())!.width).toBeLessThanOrEqual(390);
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('docx-mobile.png') });
  const paraHit = page.getByTestId('docx-layout-view').locator('[role="textbox"][aria-label*="문단"]').first();
  await expect(paraHit).toBeVisible({ timeout: 10_000 });
  await paraHit.click();
  await expect(page.getByTestId('layout-live-editor')).toBeVisible();
  await page.keyboard.press('End');
  await page.keyboard.type(' Edited');
  await expect(page.getByTestId('docx-layout-view')).toContainText('편집 양식 · 직접 편집');
  await page.getByRole('button', { name: '찾기', exact: true }).click();
  await expect(editor).toBeVisible();
  await expect(editor).toContainText('Edited');
  await expect(page.getByRole('textbox', { name: '문서 머리글' })).toBeDisabled();
  await page.getByTestId('layout-lock').click();
  await page.getByRole('textbox', { name: '문서 머리글' }).fill('UPDATED HEADER');
  await page.setViewportSize({ width: 1280, height: 800 });
  const [editedDownload] = await Promise.all([
    page.waitForEvent('download', { timeout: 8000 }),
    page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click(),
  ]);
  const editedBytes = await readFile((await editedDownload.path())!);
  expect(editedBytes).not.toEqual(docx);
  const editedZip = await JSZip.loadAsync(editedBytes);
  const editedHeaderXml = await editedZip.file(/word\/header\d*\.xml/)[0]?.async('string');
  const editedDocXml = await editedZip.file('word/document.xml')?.async('string');
  expect(editedHeaderXml).toContain('UPDATED HEADER');
  expect(editedHeaderXml).toContain('1456B4');
  expect(editedDocXml).toContain('Edited');
  expect(editedDocXml).toContain('DCECFB');
  await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
  await layout.click();
  await expect(canvas).toBeVisible();
  await expect(page.getByTestId('docx-layout-view')).toContainText('원본 양식 · 직접 편집');
  const preservedMetrics = await measurePage();
  expect(preservedMetrics.header).toBeGreaterThan(20);
  expect(preservedMetrics.shaded).toBeGreaterThan(20);
  expect(errors).toEqual([]);
  expect(externalRequests).toEqual([]);
});

test('DOCX original print preserves both source pages and their paper size in PDF', async ({ page, context }, info) => {
  await openDocx(page, await makeDocx());
  await page.getByTestId('print-modal-btn').click();
  const modal = page.getByTestId('print-modal');
  const frame = modal.frameLocator('iframe[title="인쇄 미리보기"]');
  await expect(modal.getByLabel('인쇄 기준')).toHaveValue('original');
  await expect(modal.getByLabel('용지 크기')).toHaveCount(0);
  const images = frame.locator('.docx-print-page img');
  await expect(images).toHaveCount(2);
  const confirm = page.getByTestId('print-confirm-btn');
  await expect(confirm).toBeEnabled();
  const colors = await images.evaluateAll((nodes) => nodes.map((node) => {
    const image = node as HTMLImageElement;
    const canvas = document.createElement('canvas');
    canvas.width = image.naturalWidth;
    canvas.height = image.naturalHeight;
    const ctx = canvas.getContext('2d')!;
    ctx.drawImage(image, 0, 0);
    const pixels = ctx.getImageData(0, 0, canvas.width, canvas.height).data;
    const counts = { header: 0, footer: 0, table: 0, secondPage: 0 };
    for (let i = 0; i < pixels.length; i += 4) {
      const y = Math.floor(i / 4 / canvas.width) / canvas.height;
      const [r, g, b] = [pixels[i], pixels[i + 1], pixels[i + 2]];
      if (y < 0.15 && r === 20 && g === 86 && b === 180) counts.header++;
      if (y > 0.85 && r === 165 && g === 38 && b === 57) counts.footer++;
      if (r === 220 && g === 236 && b === 251) counts.table++;
      if (r === 20 && g === 120 && b === 77) counts.secondPage++;
    }
    return counts;
  }));
  for (const color of colors) {
    expect(color.header).toBeGreaterThan(20);
    expect(color.footer).toBeGreaterThan(20);
  }
  expect(colors[0].table).toBeGreaterThan(100);
  expect(colors[0].secondPage).toBe(0);
  expect(colors[1].table).toBe(0);
  expect(colors[1].secondPage).toBeGreaterThan(20);

  // Capture exactly the document passed to the system dialog without opening it in CI.
  await frame.locator('body').evaluate(() => {
    window.print = () => { document.body.dataset.printRequested = 'true'; };
  });
  await confirm.click();
  await expect(frame.locator('body')).toHaveAttribute('data-print-requested', 'true');
  const html = await modal.locator('iframe').getAttribute('srcdoc');
  const printPage = await context.newPage();
  try {
    await printPage.setContent(html!, { waitUntil: 'load' });
    const bytes = await printPage.pdf({ preferCSSPageSize: true, printBackground: true });
    const pdf = await PDFDocument.load(bytes);
    expect(pdf.getPageCount()).toBe(2);
    for (const pdfPage of pdf.getPages()) {
      expect(Math.abs(pdfPage.getWidth() - 500)).toBeLessThan(1.5);
      expect(Math.abs(pdfPage.getHeight() - 700)).toBeLessThan(1.5);
    }
    if (process.env.OPENDOCS_QA_CAPTURES) {
      await mkdir(info.outputDir, { recursive: true });
      await writeFile(info.outputPath('docx-original-print.pdf'), bytes);
    }
  } finally {
    await printPage.close();
  }
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('docx-print-preview.png') });
  await page.setViewportSize({ width: 390, height: 844 });
  await expect(confirm).toBeInViewport();
  await modal.getByRole('button', { name: '인쇄 창 닫기' }).click();

  const paraHit = page.getByTestId('docx-layout-view').locator('[role="textbox"][aria-label*="문단"]').first();
  await expect(paraHit).toBeVisible({ timeout: 10_000 });
  await paraHit.click();
  await expect(page.getByTestId('layout-live-editor')).toBeVisible();
  await page.keyboard.press('End');
  await page.keyboard.type(' UnprintedChange');
  await expect(page.locator('.rich-editor-content .ProseMirror')).toContainText('UnprintedChange');
  await page.getByTestId('mobile-bottom-bar').getByRole('button', { name: /인쇄/ }).click();
  await expect(modal.getByLabel('인쇄 기준')).toHaveValue('layout');
  await modal.getByLabel('인쇄 기준').selectOption('editor');
  await expect(frame.locator('main')).toContainText('UnprintedChange');
  await modal.getByLabel('인쇄 기준').selectOption('original');
  await expect(modal).toContainText('저장하지 않은 편집은 포함되지 않습니다.');
  await expect(images).toHaveCount(2);
});

test('DOCX print selects the visible page and saves only its searchable text', async ({ page }) => {
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const docx = await Packer.toBuffer(new Document({ sections: [
    { children: [new Paragraph('First page only')] },
    { children: [new Paragraph('Second page 한글 검색')] },
    { children: [new Paragraph('Third page only')] },
  ] }));
  await openDocx(page, docx);
  await page.getByTestId('print-modal-btn').click();
  const modal = page.getByTestId('print-modal');
  const frame = modal.frameLocator('iframe');
  const range = modal.getByLabel('인쇄 범위');
  await expect(frame.locator('.docx-print-page')).toHaveCount(3);
  await frame.locator('[data-page-number="2"]').evaluate((el) => el.scrollIntoView({ block: 'center' }));
  await modal.getByRole('button', { name: '현재 페이지' }).click();
  await expect(range).toHaveValue('2');
  await expect(frame.locator('.docx-print-page')).toHaveCount(1);
  await expect(frame.locator('.docx-print-page')).toHaveAttribute('data-page-number', '2');
  const [download] = await Promise.all([page.waitForEvent('download'), modal.getByTestId('print-save-pdf-btn').click()]);
  const pdf = await getDocument({ data: Uint8Array.from(await readFile((await download.path())!)), isEvalSupported: false }).promise;
  try {
    expect(pdf.numPages).toBe(1);
    const { items } = await (await pdf.getPage(1)).getTextContent();
    expect(items.flatMap((item) => 'str' in item ? item.str : []).join(' ').replace(/\s+/g, ' ')).toContain('Second page 한글 검색');
  } finally { await pdf.destroy(); }
  await range.fill('3,1–2,2');
  await expect(frame.locator('.docx-print-page')).toHaveCount(3);
  expect(await frame.locator('.docx-print-page').evaluateAll((nodes) => nodes.map((node) => node.getAttribute('data-page-number')))).toEqual(['1', '2', '3']);
});

test('DOCX original print uses the authored paper size and orientation for each section', async ({ page, context }) => {
  const docx = await Packer.toBuffer(new Document({ sections: [
    { properties: { page: { size: { width: 10000, height: 14000 } } }, children: [new Paragraph('Portrait')] },
    { properties: { page: { size: { width: 10000, height: 14000, orientation: 'landscape' } } }, children: [new Paragraph('Landscape')] },
  ] }));
  await openDocx(page, docx);
  await page.getByTestId('print-modal-btn').click();
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
  const html = await page.getByTestId('print-modal').locator('iframe').getAttribute('srcdoc');
  const printPage = await context.newPage();
  try {
    await printPage.setContent(html!, { waitUntil: 'load' });
    const pdf = await PDFDocument.load(await printPage.pdf({ preferCSSPageSize: true }));
    expect(pdf.getPageCount()).toBe(2);
    const dimensions = pdf.getPages().map((p) => [Math.round(p.getWidth()), Math.round(p.getHeight())]);
    expect(dimensions).toEqual([[500, 700], [700, 500]]);
  } finally {
    await printPage.close();
  }
});

test('DOCX original view handles unavailable WASM without blocking editing', async ({ page }) => {
  await page.route('**/docx_parser_bg-*.wasm', (route) => route.abort());
  await openDocx(page, await makeDocx());
  await expect(page.getByText('원본 양식을 표시할 수 없습니다.')).toBeVisible({ timeout: 20_000 });
  await page.getByRole('button', { name: '편집으로 돌아가기' }).click();
  await expect(page.locator('.rich-editor-content .ProseMirror')).toBeVisible();
  await page.getByTestId('print-modal-btn').click();
  const modal = page.getByTestId('print-modal');
  await expect(modal).toContainText('원본 양식을 준비하지 못해 편집 내용으로 표시합니다.');
  await expect(modal.frameLocator('iframe').locator('main')).toContainText('Quarterly report');
  await expect(page.getByTestId('print-confirm-btn')).toBeDisabled();
  await modal.getByLabel('편집 내용을 인쇄합니다').check();
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
});
