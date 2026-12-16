import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { Document, Packer, Paragraph, Table, TableCell, TableLayoutType, TableRow, WidthType } from 'docx';
import { HwpDocument, initSync } from '@rhwp/core';
import JSZip from 'jszip';
import { ensureNodeDom } from '../src/agent/domEnv';
import { serializeHwpx } from '../src/formats/hwpx';

async function fixture(format: string, leadingParagraphs = 0) {
  if (format === 'docx') return Packer.toBuffer(new Document({
    // Use one bundled font for Hangul and spaces on both sides of the IME commit.
    styles: { default: { document: { run: { font: 'Nanum Myeongjo' } } } },
    sections: [{ children: [
      new Paragraph('첫 문장'), new Paragraph('둘째 문장'),
      new Table({ layout: TableLayoutType.FIXED, columnWidths: [4000, 4000], rows: [
        new TableRow({ children: ['소속', '이름'].map(text => new TableCell({
          width: { size: 4000, type: WidthType.DXA }, children: [new Paragraph(text)],
        })) }),
      ] }), new Paragraph('마지막 문장'),
    ] }],
  }));
  await ensureNodeDom();
  const bytes = await serializeHwpx('<p>위 문장</p>'.repeat(leadingParagraphs) + '<p>첫 문장</p><p>둘째 문장</p><table><tr><td>소속</td><td>이름</td></tr></table><p>마지막 문장</p>');
  if (format === 'hwpx') return Buffer.from(bytes);
  initSync({ module: await readFile(new URL(import.meta.resolve('@rhwp/core/rhwp_bg.wasm'))) });
  const doc = new HwpDocument(bytes);
  try { return Buffer.from(doc.exportHwp()); } finally { doc.free(); }
}
async function open(page: Page, format: string, leadingParagraphs = 0) {
  const buffer = await fixture(format, leadingParagraphs);
  await page.goto('/');
  await page.evaluate(() => {
    for (const key of ['showOpenFilePicker', 'showSaveFilePicker'])
      Object.defineProperty(window, key, { value: undefined });
  });
  const pending = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: /파일 열기/ }).first().click();
  await (await pending).setFiles({ name: `mobile.${format}`, mimeType: 'application/octet-stream', buffer });
  await expect(page.locator('[data-layout-input-target]').first()).toBeVisible({ timeout: 15_000 });
}
async function caretOffset(page: Page) {
  return page.getByTestId('layout-live-editor').evaluate(element => {
    const selection = getSelection()!;
    if (!selection.focusNode || !element.contains(selection.focusNode)) return -1;
    const range = document.createRange(); range.selectNodeContents(element);
    range.setEnd(selection.focusNode, selection.focusOffset);
    return range.toString().length;
  });
}

test.describe('original input on touch screens', () => {
  test.use({ hasTouch: true, isMobile: true, viewport: { width: 390, height: 844 }, deviceScaleFactor: 2 });
  test.beforeEach(async ({ page }) => {
    page.on('pageerror', error => console.error('Mobile input browser error:', error.message));
  });
  for (const format of ['docx', 'hwpx', 'hwp']) {
    test(`${format} navigates fields and commits Hangul composition on Done`, async ({ page }, info) => {
      await open(page, format);
      const targets = page.locator('[data-layout-input-target]');
      await targets.first().tap();
      const input = page.getByTestId('layout-live-editor');
      await expect(input).toBeFocused();
      await expect(page.getByRole('toolbar', { name: '원본 입력 도구' })).toBeVisible();
      await page.getByRole('button', { name: '다음 칸', exact: true }).tap();
      await expect(input).toHaveText('둘째 문장');
      await expect(input).toBeFocused();
      await page.getByRole('button', { name: '이전 칸', exact: true }).tap();
      await expect(input).toHaveText('첫 문장');
      await input.evaluate(element => {
        element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
        element.textContent = '한글';
        getSelection()!.setBaseAndExtent(element.firstChild!, 2, element.firstChild!, 2);
        element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', isComposing: true }));
      });
      await expect(page.getByLabel('커서 주변 확대')).toContainText('한글');
      await page.screenshot({ path: info.outputPath('input-tools.png') });
      await page.getByRole('button', { name: '완료', exact: true }).tap();
      await expect(page.locator('.ProseMirror p').first()).toHaveText('한글');
      await expect(page.locator('.ProseMirror p').nth(1)).toHaveText('둘째 문장');
      await expect(page.getByRole('toolbar', { name: '원본 입력 도구' })).toHaveCount(0);
      const [file] = await Promise.all([
        page.waitForEvent('download'),
        page.getByTitle('다른 이름으로 저장', { exact: true }).click(),
        expect(page.getByTestId('toast')).toContainText('저장 완료', { timeout: 10000 }),
      ]);
      const saved = await readFile((await file.path())!);
      if (format === 'hwp') {
        const doc = new HwpDocument(saved);
        try { expect(doc.getTextFileText()).toContain('한글'); } finally { doc.free(); }
      } else {
        const zip = await JSZip.loadAsync(saved);
        const xml = await zip.file(format === 'docx' ? 'word/document.xml' : 'Contents/section0.xml')!.async('string');
        expect(xml).toContain('한글'); expect(xml).toContain('둘째 문장');
      }
    });
    test(`${format} accepts taps at both page edges and in lower rows`, async ({ page }) => {
      await open(page, format);
      const canvas = page.locator('[data-testid="docx-layout-canvas"],[data-testid="hangul-layout-page"]').first();
      const box = (await canvas.boundingBox())!;
      const targets = page.locator('[data-layout-input-target]');
      const first = (await targets.first().boundingBox())!;
      await page.touchscreen.tap(box.x + box.width * 0.06, first.y + first.height / 2);
      await expect(page.getByTestId('layout-live-editor')).toHaveText('첫 문장');
      await expect.poll(() => caretOffset(page)).toBe(0);
      // The right page edge is outside the narrow painted text focus proxy.
      await page.getByRole('button', { name: '완료', exact: true }).tap();
      await page.touchscreen.tap(box.x + box.width * 0.90, first.y + first.height / 2);
      await expect.poll(() => caretOffset(page)).toBe(4);
      await page.getByRole('button', { name: '완료', exact: true }).tap();
      const last = (await targets.last().boundingBox())!;
      await page.touchscreen.tap(box.x + box.width * 0.90, last.y + last.height / 2);
      await expect(page.getByTestId('layout-live-editor')).toHaveText('마지막 문장');
      await expect.poll(() => caretOffset(page)).toBe(6);
    });
  }
  test('keeps the lower half of a fitted original page editable at both edges', async ({ page }) => {
    await open(page, 'hwpx', 29);
    const canvas = (await page.getByTestId('hangul-layout-page').first().boundingBox())!;
    const target = (await page.locator('[data-layout-input-target]').nth(29).boundingBox())!;
    const y = target.y + target.height / 2;
    expect(y).toBeGreaterThan(canvas.y + canvas.height / 2);
    await page.touchscreen.tap(canvas.x + canvas.width * 0.9, y);
    await expect(page.getByTestId('layout-live-editor')).toHaveText('첫 문장');
    await expect.poll(() => caretOffset(page)).toBe(4);
    await page.touchscreen.tap(canvas.x + canvas.width * 0.06, y);
    await expect.poll(() => caretOffset(page)).toBe(0);
  });
  test('keeps document zoom and reveals the caret above a reduced keyboard viewport', async ({ page }, info) => {
    await open(page, 'hwpx');
    await page.getByRole('button', { name: '확대', exact: true }).click();
    const canvas = page.getByTestId('hangul-layout-page').first();
    const zoomWidth = (await canvas.boundingBox())!.width;
    await page.locator('[data-layout-input-target]').last().tap();
    await expect(page.getByTestId('layout-live-editor')).toBeFocused();
    await page.getByRole('button', { name: '확대 도움', exact: true }).tap();
    await expect(page.getByRole('button', { name: '확대 도움', exact: true })).toHaveAttribute('aria-pressed', 'false');
    await page.getByRole('button', { name: '확대 도움', exact: true }).tap();
    expect((await canvas.boundingBox())!.width).toBe(zoomWidth);
    await page.evaluate(() => {
      // A browser automation context cannot open the iOS system keyboard.
      // Exercise its visualViewport resize contract on the real app instead.
      Object.defineProperty(visualViewport!, 'height', { configurable: true, value: 350 });
      visualViewport!.dispatchEvent(new Event('resize'));
    });
    const tools = page.getByTestId('original-input-tools');
    await expect.poll(async () => (await tools.boundingBox())!.y).toBe(250);
    await expect.poll(() => page.getByTestId('layout-live-editor').evaluate(element => {
      const selection = getSelection()!;
      if (!element.contains(selection.focusNode)) return Infinity;
      return selection.getRangeAt(0).getBoundingClientRect().bottom;
    })).toBeLessThanOrEqual(242);
    expect((await canvas.boundingBox())!.width).toBe(zoomWidth);
    await page.screenshot({ path: info.outputPath('keyboard-viewport.png') });
  });
});
