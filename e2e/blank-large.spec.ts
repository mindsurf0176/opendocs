import { expect, test } from '@playwright/test';
import { randomBytes } from 'node:crypto';
import { crc32, deflateSync } from 'node:zlib';
import { readFile } from 'node:fs/promises';
import { Document, ImageRun, Packer, Paragraph, Table, TableCell, TableLayoutType, TableRow, WidthType } from 'docx';
import JSZip from 'jszip';

test.use({ hasTouch: true });

test.beforeEach(async ({ page }) => {
  await page.addInitScript(() => {
    for (const name of ['showOpenFilePicker', 'showSaveFilePicker'])
      Object.defineProperty(window, name, { value: undefined });
  });
  page.on('pageerror', error => console.error('Browser error:', error.message));
  page.on('console', message => { if (message.type() === 'error') console.error('Browser console:', message.text()); });
});
test.afterEach(async ({ page }, info) => {
  await page.screenshot({ path: info.outputPath('screen.png') });
});

// Keep the image tiny on the page but use an actual decodable photo-sized RGB
// payload. The save validator must also render the last page with the image.
async function largeForm() {
  const chunk = (tag: string, data: Buffer) => {
    const result = Buffer.alloc(data.length + 12);
    result.writeUInt32BE(data.length, 0);
    result.write(tag, 4);
    data.copy(result, 8);
    result.writeUInt32BE(crc32(result.subarray(4, -4)), result.length - 4);
    return result;
  };
  const side = 1728, stride = 1 + side * 3;
  const header = Buffer.alloc(13);
  header.writeUInt32BE(side, 0); header.writeUInt32BE(side, 4);
  header[8] = 8; header[9] = 2;
  const rgb = randomBytes(side * stride);
  for (let i = 0; i < rgb.length; i += stride) rgb[i] = 0;
  const image = Buffer.concat([Buffer.from('89504e470d0a1a0a', 'hex'), chunk('IHDR', header),
    chunk('IDAT', deflateSync(rgb, { level: 0 })), chunk('IEND', Buffer.alloc(0))]);
  const cell = (text: string, extra = {}) => new TableCell({
    width: { size: 2000, type: WidthType.DXA }, children: [new Paragraph(text)], ...extra,
  });
  const rows = [
    new TableRow({ children: [cell('', { columnSpan: 2, rowSpan: 2 }), cell('인접 A'), cell('인접 B')] }),
    new TableRow({ children: [cell('아래 A'), cell('아래 B')] }),
    ...Array.from({ length: 280 }, () => new TableRow({ children: Array.from({ length: 4 }, () => cell('')) })),
  ];
  const doc = new Document({ sections: [{ children: [
    new Paragraph('일반 본문'),
    new Table({ layout: TableLayoutType.FIXED, columnWidths: [2000, 2000, 2000, 2000], rows }),
    new Paragraph({ children: [new ImageRun({ type: 'png', data: image, transformation: { width: 1, height: 1 } })] }),
  ] }] });
  const zip = await JSZip.loadAsync(await Packer.toBuffer(doc));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' });
}

test('large image DOCX measures over 1024 blanks and edits a merged cell without selecting its neighbour', async ({ page }) => {
  test.setTimeout(90_000);
  const buffer = await largeForm();
  expect(buffer.byteLength).toBeGreaterThan(8 * 1024 * 1024);
  await page.goto('/');
  const open = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: /파일 열기/ }).first().click();
  await (await open).setFiles({ name: 'large-merged.docx', mimeType: 'application/octet-stream', buffer });
  const blank = page.getByRole('textbox', { name: '문단 2 편집', exact: true });
  await expect(blank).toBeVisible({ timeout: 45_000 });
  await expect(page.getByTestId('docx-blank-status')).toHaveCount(0);
  const canvas = page.getByTestId('docx-layout-canvas');
  const painted = await canvas.evaluate(el => (el as HTMLCanvasElement).toDataURL());
  const [download] = await Promise.all([
    page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+Shift+s'),
  ]);
  expect((await readFile(await download.path())).equals(buffer)).toBe(true);
  expect(await canvas.evaluate(el => (el as HTMLCanvasElement).toDataURL())).toBe(painted);

  // Tap well inside the lower half of the vertical merge, away from its first
  // line. The adjacent continuation row must not steal this source address.
  const box = (await blank.boundingBox())!;
  const below = (await page.getByRole('textbox', { name: '문단 5 편집', exact: true }).boundingBox())!;
  const surface = (await canvas.boundingBox())!;
  await page.touchscreen.tap(box.x + surface.width * .12, below.y + below.height / 2);
  const input = page.getByTestId('layout-live-editor');
  await expect(input).toBeFocused();
  await expect(input).toHaveText('');
  await page.keyboard.insertText('병합 입력');
  await expect(page.locator('.ProseMirror p').nth(1)).toHaveText('병합 입력');
  await expect(page.locator('.ProseMirror :is(td, th)').filter({ hasText: /^인접 A$/ })).toHaveCount(1);
  await expect(page.locator('.ProseMirror :is(td, th)').filter({ hasText: /^아래 A$/ })).toHaveCount(1);
  const [edited] = await Promise.all([
    page.waitForEvent('download', { timeout: 30000 }), page.keyboard.press('ControlOrMeta+Shift+s'),
  ]);
  const saved = await readFile(await edited.path());
  const originalZip = await JSZip.loadAsync(buffer), savedZip = await JSZip.loadAsync(saved);
  const media = Object.keys(originalZip.files).find(path => /^word\/media\/.+\.png$/i.test(path))!;
  expect((await savedZip.file(media)!.async('nodebuffer')).equals(await originalZip.file(media)!.async('nodebuffer'))).toBe(true);
  await page.goto('/');
  const reopen = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: /파일 열기/ }).first().click();
  await (await reopen).setFiles({ name: 'saved-merged.docx', mimeType: 'application/octet-stream', buffer: saved });
  await expect(page.locator('.ProseMirror p').nth(1)).toHaveText('병합 입력', { timeout: 15000 });
  await expect(page.locator('.ProseMirror :is(td, th)').filter({ hasText: /^아래 A$/ })).toHaveCount(1);
});

test('a measurement limit exposes form guidance while ordinary text and zoom remain available', async ({ page }) => {
  test.setTimeout(90_000);
  const zip = await JSZip.loadAsync(await largeForm());
  // Valid XML beyond the optional measurement budget; the ordinary document
  // renderer and source-backed form picker remain usable.
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace('</w:body>', `<!--${'x'.repeat(4 * 1024 * 1024)}--></w:body>`));
  await page.goto('/');
  const open = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: /파일 열기/ }).first().click();
  await (await open).setFiles({ name: 'limited-form.docx', mimeType: 'application/octet-stream', buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.getByTestId('docx-blank-status')).toContainText('안전하게 확인하지 못했습니다', { timeout: 45_000 });
  await expect(page.getByTestId('docx-blank-status')).toContainText('양식 작성');
  await page.getByRole('button', { name: '확대', exact: true }).click();
  const text = page.getByRole('textbox', { name: '문단 1 편집', exact: true });
  await text.click();
  await expect(page.getByTestId('layout-live-editor')).toHaveText('일반 본문');
  await page.keyboard.press('End');
  await page.keyboard.insertText(' 확인');
  await expect(page.getByTestId('layout-live-editor')).toHaveText('일반 본문 확인');
  await expect(page.locator('.ProseMirror p').first()).toHaveText('일반 본문 확인');
});
