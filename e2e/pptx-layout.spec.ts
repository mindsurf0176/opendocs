import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { expect, test, type Page } from '@playwright/test';
import { PDFDocument } from 'pdf-lib';
import PptxGenJS from 'pptxgenjs';
import tauriConfig from '../src-tauri/tauri.conf.json' with { type: 'json' };

async function makeDeck() {
  const deck = new PptxGenJS();
  deck.layout = 'LAYOUT_WIDE';
  deck.defineSlideMaster({
    title: 'QA',
    objects: [{ rect: { x: 0, y: 0, w: 13.33, h: 0.45, fill: { color: '1268A8' } } }],
  });
  const first = deck.addSlide({ masterName: 'QA' });
  first.addText('Quarterly overview · 분기별 현황', {
    x: 1, y: 1, w: 11, h: 0.6, fontFace: 'Arial', fontSize: 30, bold: true,
  });
  first.addChart(deck.ChartType.bar, [{ name: 'Actual', labels: ['Q1', 'Q2', 'Q3'], values: [3, 5, 7] }], {
    x: 1, y: 2, w: 10, h: 4.5, barDir: 'col', chartColors: ['E14666'], showLegend: false,
  });
  first.addNotes('Discuss the quarterly trend.');
  deck.addSlide().background = { color: '256A47' };
  return Buffer.from(await deck.write({ outputType: 'nodebuffer' }) as Uint8Array);
}

async function openDeck(page: Page, bytes: Buffer) {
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
    name: 'layout-test.pptx', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', buffer: bytes,
  });
  await expect(page.getByTestId('pptx-layout-view')).toBeVisible();
}

test('PPTX original view draws masters and charts locally without changing the file', async ({ page }, info) => {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  const network: string[] = [];
  page.on('request', (request) => {
    const address = request.url();
    if (/^https?:/.test(address) && new URL(address).hostname !== '127.0.0.1') network.push(address);
  });
  const deck = await makeDeck();
  if (process.env.OPENDOCS_QA_CAPTURES) {
    await mkdir(info.outputDir, { recursive: true });
    await writeFile(info.outputPath('layout-test.pptx'), deck);
  }
  await openDeck(page, deck);
  const layout = page.getByTestId('pptx-mode-layout');
  const edit = page.getByTestId('pptx-mode-edit');
  const canvas = page.getByTestId('pptx-layout-canvas');
  await expect(canvas).toBeVisible();
  const colors = await canvas.evaluate((element) => {
    const c = element as HTMLCanvasElement;
    const ctx = c.getContext('2d')!;
    const pixels = ctx.getImageData(0, 0, c.width, c.height).data;
    let chart = 0;
    for (let i = 0; i < pixels.length; i += 4) {
      if (pixels[i] === 225 && pixels[i + 1] === 70 && pixels[i + 2] === 102) chart++;
    }
    return { header: [...ctx.getImageData(Math.floor(c.width / 2), 8, 1, 1).data], chart };
  });
  expect(colors.header).toEqual([18, 104, 168, 255]);
  expect(colors.chart).toBeGreaterThan(100);
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('pptx-original.png') });
  await page.getByRole('button', { name: '다음 슬라이드' }).click();
  await expect(canvas).toHaveAccessibleName('원본 슬라이드 2');
  await expect(canvas).toBeVisible();
  await expect.poll(async () => await canvas.evaluate((element) =>
    [...(element as HTMLCanvasElement).getContext('2d')!.getImageData(10, 10, 1, 1).data],
  )).toEqual([37, 106, 71, 255]);
  await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
  const downloadPending = page.waitForEvent('download');
  await page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click();
  const download = await downloadPending;
  expect(await readFile((await download.path())!)).toEqual(deck);
  await page.setViewportSize({ width: 390, height: 844 });
  await page.getByRole('button', { name: '이전 슬라이드' }).click();
  await expect(canvas).toBeVisible();
  expect((await canvas.boundingBox())!.width).toBeLessThanOrEqual(390);
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('pptx-mobile.png') });
  await page.getByTestId('layout-lock').click();
  await edit.click();
  await page.getByTitle('표 추가').click();
  await expect(page.getByTestId('slide-element').last().locator('tr')).toHaveCount(3);
  await layout.click();
  await expect(page.getByTestId('pptx-layout-view')).toContainText('텍스트를 눌러 선택하고 한 번 더 누르면 원본 위에서 편집합니다.');
  await page.keyboard.press('ControlOrMeta+z');
  await page.getByRole('button', { name: '발표', exact: true }).click();
  await expect(page.getByRole('button', { name: '발표 종료' })).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(page.getByRole('button', { name: '발표 종료' })).toBeHidden();
  await edit.click();
  await expect(page.getByTestId('slide-element')).toHaveCount(1);
  expect(errors).toEqual([]);
  expect(network).toEqual([]);
});

test('PPTX original print keeps slide masters, charts and the authored PDF page size', async ({ page, context }, info) => {
  await openDeck(page, await makeDeck());
  await page.getByTestId('print-modal-btn').click();
  const modal = page.getByTestId('print-modal');
  const source = modal.getByLabel('인쇄 기준');
  const frame = modal.frameLocator('iframe[title="인쇄 미리보기"]');
  const images = frame.locator('.pptx-print-page img');
  const confirm = page.getByTestId('print-confirm-btn');
  const notes = modal.getByRole('checkbox', { name: '발표자 노트 함께 인쇄' });
  await expect(source).toHaveValue('original');
  await expect(notes).toHaveCount(0);
  await expect(modal.getByLabel('용지 크기')).toHaveCount(0);
  await expect(images).toHaveCount(2);
  await expect(confirm).toBeEnabled();

  const colors = await images.evaluateAll((nodes) => {
    const canvas = document.createElement('canvas');
    const ctx = canvas.getContext('2d')!;
    return nodes.map((node) => {
      const image = node as HTMLImageElement;
      canvas.width = image.naturalWidth;
      canvas.height = image.naturalHeight;
      ctx.drawImage(image, 0, 0);
      const pixels = ctx.getImageData(0, 0, canvas.width, canvas.height).data;
      let chart = 0;
      for (let i = 0; i < pixels.length; i += 4) {
        if (pixels[i] === 225 && pixels[i + 1] === 70 && pixels[i + 2] === 102) chart++;
      }
      return { top: [...ctx.getImageData(Math.floor(canvas.width / 2), 8, 1, 1).data], chart };
    });
  });
  expect(colors[0].top).toEqual([18, 104, 168, 255]);
  expect(colors[0].chart).toBeGreaterThan(100);
  expect(colors[1].top).toEqual([37, 106, 71, 255]);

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
      expect(Math.abs(pdfPage.getWidth() - 960)).toBeLessThan(1.5);
      expect(Math.abs(pdfPage.getHeight() - 540)).toBeLessThan(1.5);
    }
    if (process.env.OPENDOCS_QA_CAPTURES) {
      await mkdir(info.outputDir, { recursive: true });
      await writeFile(info.outputPath('pptx-original-print.pdf'), bytes);
    }
  } finally {
    await printPage.close();
  }
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('pptx-print-preview.png') });
  const [download] = await Promise.all([page.waitForEvent('download'), modal.getByTestId('print-save-pdf-btn').click()]);
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const searchable = await getDocument({ data: Uint8Array.from(await readFile((await download.path())!)), isEvalSupported: false }).promise;
  try {
    const { items } = await (await searchable.getPage(1)).getTextContent();
    expect(items.flatMap((item) => 'str' in item ? item.str : []).join(' ')).toContain('Quarterly overview · 분기별 현황');
  } finally { await searchable.destroy(); }

  await source.selectOption('editor');
  await expect(frame.locator('.slide')).toHaveCount(2);
  await expect(frame.locator('.slide-notes')).toHaveCount(0);
  await notes.check();
  await expect(frame.locator('.slide-notes')).toContainText('Discuss the quarterly trend.');
  await modal.getByRole('button', { name: '인쇄 창 닫기' }).click();
  await page.getByTestId('layout-lock').click();
  await page.getByTestId('pptx-mode-edit').click();
  await page.getByTitle('표 추가').click();
  await page.getByTestId('print-modal-btn').click();
  await expect(source).toHaveValue('editor');
  await expect(frame.locator('.slide table')).toHaveCount(1);
  await source.selectOption('original');
  await expect(modal).toContainText('저장하지 않은 편집은 포함되지 않습니다.');
  await expect(images).toHaveCount(2);
});

test('PPTX view and print fall back to the editor if the WASM asset fails', async ({ page }) => {
  await page.route('**/pptx_parser_bg-*.wasm', (route) => route.abort());
  await openDeck(page, await makeDeck());
  await expect(page.getByText('원본 슬라이드를 표시하지 못했습니다.')).toBeVisible({ timeout: 20_000 });
  await page.getByRole('button', { name: '슬라이드 편집으로 이동' }).click();
  await expect(page.getByTestId('slide-element')).toHaveCount(1);
  await page.getByTestId('print-modal-btn').click();
  const modal = page.getByTestId('print-modal');
  await expect(modal).toContainText('원본 양식을 준비하지 못해 편집 내용으로 표시합니다.');
  await expect(modal.frameLocator('iframe').locator('.slide')).toHaveCount(2);
  await expect(modal.getByRole('checkbox', { name: '발표자 노트 함께 인쇄' })).toBeVisible();
  await expect(page.getByTestId('print-confirm-btn')).toBeDisabled();
  await modal.getByLabel('편집 내용을 인쇄합니다').check();
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
});
