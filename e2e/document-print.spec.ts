import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { HwpDocument, initSync } from '@rhwp/core';
import { expect, test, type BrowserContext, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { PDFDocument, degrees, rgb } from 'pdf-lib';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import tauriConfig from '../src-tauri/tauri.conf.json' with { type: 'json' };

async function prepared(page: Page) {
  await page.route('**/', async (route) => {
    const response = await route.fetch();
    await route.fulfill({ response, headers: { ...response.headers(), 'content-security-policy': tauriConfig.app.security.csp } });
  });
  await page.goto('/');
  await page.evaluate(() => {
    for (const api of ['showOpenFilePicker', 'showSaveFilePicker']) Object.defineProperty(window, api, { value: undefined });
  });
}

async function openFile(page: Page, name: string, buffer: Buffer) {
  const chooser = page.waitForEvent('filechooser');
  await page.getByTitle(/파일 열기/).first().click();
  await (await chooser).setFiles({ name, mimeType: 'application/octet-stream', buffer });
  await expect(page.getByTestId('print-modal-btn')).toBeVisible();
}

async function openPrint(page: Page) {
  await page.getByTestId('print-modal-btn').click();
  const modal = page.getByTestId('print-modal');
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
  return { modal, frame: modal.frameLocator('iframe') };
}

async function browserPdf(page: Page, context: BrowserContext) {
  const html = await page.getByTestId('print-modal').locator('iframe').getAttribute('srcdoc');
  const printPage = await context.newPage();
  try {
    await printPage.setContent(html!, { waitUntil: 'load' });
    return await printPage.pdf({ preferCSSPageSize: true, printBackground: true });
  } finally {
    await printPage.close();
  }
}

async function downloadPrintPdf(page: Page) {
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByTestId('print-save-pdf-btn').click()]);
  return Uint8Array.from(await readFile((await download.path())!));
}

async function pdfText(bytes: Uint8Array) {
  const pdf = await getDocument({ data: Uint8Array.from(bytes), isEvalSupported: false }).promise;
  try {
    const pages: string[] = [];
    for (let index = 1; index <= pdf.numPages; index++) {
      const { items } = await (await pdf.getPage(index)).getTextContent();
      pages.push(items.flatMap((item) => 'str' in item ? item.str : []).join(' ').replace(/\s+/g, ' '));
    }
    return pages;
  } finally {
    await pdf.destroy();
  }
}

async function pdfSizes(bytes: Uint8Array) {
  return (await PDFDocument.load(bytes)).getPages().map((p) => [Math.round(p.getWidth()), Math.round(p.getHeight())]);
}

async function makeOds() {
  const ns = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
    xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"`;
  const mime = 'application/vnd.oasis.opendocument.spreadsheet';
  const zip = new JSZip();
  zip.file('mimetype', mime);
  zip.file('content.xml', `<office:document-content ${ns}><office:automatic-styles>
    <style:style style:name="Tab" style:family="table" style:master-page-name="Master"/>
    <style:style style:name="Marker" style:family="table-cell"><style:table-cell-properties fo:background-color="#17548b"/><style:text-properties fo:color="#ffffff"/></style:style>
    <style:style style:name="Outside" style:family="table-cell"><style:table-cell-properties fo:background-color="#ff00ff"/></style:style>
    </office:automatic-styles><office:body><office:spreadsheet>
    <table:table table:name="Budget Plan" table:style-name="Tab" table:print-ranges="$'Budget Plan'.$A$1:.$B$3">
      <table:table-row>
        <table:table-cell table:style-name="Marker" office:value-type="string"><text:p>ODS budget</text:p></table:table-cell>
        <table:table-cell office:value-type="float" office:value="123"><text:p>123</text:p></table:table-cell>
        <table:table-cell table:style-name="Outside" office:value-type="string"><text:p>Outside</text:p></table:table-cell>
      </table:table-row><table:table-row table:number-rows-repeated="2"><table:table-cell table:number-columns-repeated="3"/></table:table-row>
    </table:table><table:table table:name="Excluded" table:print="false"><table:table-row><table:table-cell office:value-type="string"><text:p>Excluded</text:p></table:table-cell></table:table-row></table:table>
    </office:spreadsheet></office:body></office:document-content>`);
  zip.file('styles.xml', `<office:document-styles ${ns}><office:automatic-styles>
    <style:page-layout style:name="Layout"><style:page-layout-properties fo:page-width="10in" fo:page-height="7in" fo:margin="0.5in" style:print-orientation="landscape"/></style:page-layout>
    </office:automatic-styles><office:master-styles><style:master-page style:name="Master" style:page-layout-name="Layout"/></office:master-styles></office:document-styles>`);
  zip.file('META-INF/manifest.xml', `<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
    <manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

test('ODS prints saved cell styling, print ranges and custom page sizes', async ({ page, context }, info) => {
  await prepared(page);
  await openFile(page, 'budget.ods', await makeOds());
  const { modal, frame } = await openPrint(page);
  await expect(modal.getByLabel('인쇄 기준')).toHaveValue('original');
  await modal.getByRole('button', { name: '보이는 시트 전체' }).click();
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
  const images = frame.locator('.ods-print-page img');
  await expect(images).toHaveCount(1);
  const colors = await images.first().evaluate((element) => {
    const img = element as HTMLImageElement;
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    const ctx = canvas.getContext('2d')!;
    ctx.drawImage(img, 0, 0);
    const { data } = ctx.getImageData(0, 0, canvas.width, canvas.height);
    let fill = 0, outside = 0;
    for (let i = 0; i < data.length; i += 4) {
      if (data[i] === 23 && data[i + 1] === 84 && data[i + 2] === 139) fill++;
      if (data[i] === 255 && data[i + 1] === 0 && data[i + 2] === 255) outside++;
    }
    return { fill, outside };
  });
  expect(colors.fill).toBeGreaterThan(100);
  expect(colors.outside).toBe(0);
  const bytes = await browserPdf(page, context);
  expect(await pdfSizes(bytes)).toEqual([[720, 504]]);
  await frame.locator('body').evaluate(() => { window.print = () => { document.body.dataset.printRequested = 'true'; }; });
  await page.getByTestId('print-confirm-btn').click();
  await expect(frame.locator('body')).toHaveAttribute('data-print-requested', 'true');
  if (process.env.OPENDOCS_QA_CAPTURES) {
    await mkdir(info.outputDir, { recursive: true });
    await writeFile(info.outputPath('ods-print.pdf'), bytes);
    await page.screenshot({ path: info.outputPath('ods-print.png') });
    await writeFile(info.outputPath('budget.ods'), await makeOds());
  }
});

for (const format of ['hwp', 'hwpx'] as const) {
  test(`${format.toUpperCase()} prints the saved page geometry and Hangul text`, async ({ page, context }, info) => {
    const wasm = await readFile(new URL(import.meta.resolve('@rhwp/core/rhwp_bg.wasm')));
    initSync({ module: wasm });
    const doc = HwpDocument.createEmpty();
    let bytes: Uint8Array;
    let expected: [number, number];
    try {
      const sample = '한글 원본 인쇄 확인';
      doc.insertText(0, 0, 0, sample);
      doc.findOrCreateFontId('OpenDocs Unavailable QA Font');
      doc.applyCharFormat(0, 0, 0, sample.length, JSON.stringify({ fontName: 'OpenDocs Unavailable QA Font', fontSize: 1200 }));
      const { width, height } = JSON.parse(doc.getPageInfo(0));
      expected = [Math.round(width * 0.75), Math.round(height * 0.75)];
      bytes = format === 'hwp' ? doc.exportHwp() : doc.exportHwpx();
    } finally {
      doc.free();
    }
    await prepared(page);
    await openFile(page, `hangul.${format}`, Buffer.from(bytes));
    const fonts = page.getByTestId('hangul-font-notice');
    await fonts.locator('summary').click();
    await expect(fonts).toContainText('OpenDocs Unavailable QA Font');
    const { modal, frame } = await openPrint(page);
    await expect(modal.getByLabel('인쇄 기준')).toHaveValue('original');
    const svg = frame.locator('.hangul-print-page svg');
    await expect(svg).toBeVisible();
    expect((await svg.textContent())?.replace(/\s/g, '')).toContain('한글원본인쇄확인');
    const pdf = await browserPdf(page, context);
    expect(await pdfSizes(pdf)).toEqual([expected]);
    const searchable = await downloadPrintPdf(page);
    expect(await pdfSizes(searchable)).toEqual([expected]);
    expect(await pdfText(searchable)).toEqual(['한글 원본 인쇄 확인']);
    await modal.getByRole('button', { name: '인쇄 창 닫기' }).click();
    const paraHit = page.getByTestId('hangul-layout-page').first().locator('[role="textbox"][aria-label*="문단"]').first();
    await expect(paraHit).toBeVisible({ timeout: 10_000 });
    await paraHit.click();
    const liveEditor = page.getByTestId('layout-live-editor');
    await expect(liveEditor).toBeVisible();
    await page.keyboard.press('End');
    await page.keyboard.type(' Added');
    const edited = await openPrint(page);
    const source = edited.modal.getByLabel('인쇄 기준');
    await expect(source).toHaveValue('layout');
    await expect.poll(async () => (await edited.frame.locator('.hangul-print-page svg').textContent())?.replace(/\s/g, '')).toContain('Added');
    await source.selectOption('original');
    await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
    await expect(edited.modal).toContainText('저장하지 않은 편집은 포함되지 않습니다.');
    expect((await edited.frame.locator('.hangul-print-page svg').textContent())?.replace(/\s/g, '')).not.toContain('Added');
    if (process.env.OPENDOCS_QA_CAPTURES) {
      await mkdir(info.outputDir, { recursive: true });
      await writeFile(info.outputPath(`${format}-print.pdf`), pdf);
      await page.screenshot({ path: info.outputPath(`${format}-print.png`) });
    }
  });
}

test('PDF prints original crop and rotation, with separate editor paper settings', async ({ page, context }, info) => {
  const original = await PDFDocument.create();
  const first = original.addPage([500, 700]);
  first.setCropBox(10, 20, 420, 620);
  first.drawRectangle({ x: 30, y: 70, width: 250, height: 300, color: rgb(0.09, 0.33, 0.55) });
  const second = original.addPage([400, 620]);
  second.setRotation(degrees(90));
  second.drawText('Rotated PDF page');
  const savedBytes = await original.save();
  await prepared(page);
  await openFile(page, 'mixed.pdf', Buffer.from(savedBytes));
  const { modal, frame } = await openPrint(page);
  const source = modal.getByLabel('인쇄 기준');
  await expect(source).toHaveValue('original');
  await expect(frame.locator('.pdf-print-page')).toHaveCount(2);
  const bytes = await browserPdf(page, context);
  expect(await pdfSizes(bytes)).toEqual([[420, 620], [620, 400]]);
  expect(Buffer.from(await downloadPrintPdf(page))).toEqual(Buffer.from(savedBytes));
  const range = modal.getByLabel('인쇄 범위');
  await range.fill('3');
  await expect(modal.getByRole('alert')).toContainText('1~2쪽');
  await expect(modal.getByTestId('print-confirm-btn')).toBeDisabled();
  await range.fill('2');
  await expect(frame.locator('.pdf-print-page')).toHaveAttribute('data-page-number', '2');
  const selected = await downloadPrintPdf(page);
  expect(await pdfText(selected)).toEqual(['Rotated PDF page']);
  const selectedPage = (await PDFDocument.load(selected)).getPage(0);
  expect(selectedPage.getRotation().angle).toBe(90);
  await range.fill('');
  await expect(frame.locator('.pdf-print-page')).toHaveCount(2);
  await source.selectOption('editor');
  await modal.getByLabel('용지 크기').selectOption('Letter');
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
  expect(await pdfSizes(await browserPdf(page, context))).toEqual([[612, 792], [612, 792]]);
  expect((await pdfText(await downloadPrintPdf(page)))[1]).toContain('Rotated PDF page');
  if (process.env.OPENDOCS_QA_CAPTURES) {
    await mkdir(info.outputDir, { recursive: true });
    await writeFile(info.outputPath('pdf-print.pdf'), bytes);
  }
  await modal.getByRole('button', { name: '인쇄 창 닫기' }).click();
  await expect(page.getByTitle('90° 회전')).toBeDisabled();
  await page.getByTestId('layout-lock').click();
  await page.getByTitle('90° 회전').click();
  const downloadPromise = page.waitForEvent('download');
  await page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click();
  await downloadPromise;
  await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
  const saved = await openPrint(page);
  await expect(saved.modal.getByLabel('인쇄 기준')).toHaveValue('original');
  expect(await pdfSizes(await browserPdf(page, context))).toEqual([[620, 420], [620, 400]]);
});

for (const [ext, content, text, element] of [
  ['csv', 'Series,Amount\nAlpha,123\nOmega,456\n', 'Omega', '.sheet-section table'],
  ['tsv', 'Series\tAmount\nAlpha\t123\nOmega\t456\n', '456', '.sheet-section table'],
  ['md', '# Print heading\n\n- Alpha\n- Omega', 'Print heading', 'main h1'],
  ['txt', 'Alpha\nOmega <literal>', 'Omega <literal>', 'pre'],
  ['json', '{"value":"Omega"}', 'Omega', 'pre'],
  ['yaml', 'value: Omega', 'Omega', 'pre'],
  ['ts', 'const value = "Omega";', 'Omega', 'pre'],
] as const) {
  test(`${ext.toUpperCase()} prints the current content without a fictional source paper size`, async ({ page }) => {
    await prepared(page);
    await openFile(page, `content.${ext}`, Buffer.from(content));
    const { modal, frame } = await openPrint(page);
    await expect(modal.getByLabel('인쇄 기준')).toHaveCount(0);
    await expect(modal.getByLabel('용지 크기')).toBeVisible();
    await expect(frame.locator(element)).toContainText(text);
  });
}
