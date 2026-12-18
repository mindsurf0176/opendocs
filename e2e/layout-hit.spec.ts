import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { HwpDocument, initSync } from '@rhwp/core';
import { AlignmentType, Document, Header, Packer, Paragraph, Table, TableCell, TableLayoutType, TableRow, WidthType } from 'docx';
import JSZip from 'jszip';
import { ensureNodeDom } from '../src/agent/domEnv';
import { serializeHwpx } from '../src/formats/hwpx';

async function sample(format: string, lines = 0) {
  if (format === 'docx') {
    const table = new Table({
      layout: TableLayoutType.FIXED, columnWidths: [4000, 4000],
      rows: [['소속', '이름'], ['개발', '']].map(values => new TableRow({
        height: { value: 800, rule: 'atLeast' },
        children: values.map(text => new TableCell({
          width: { size: 4000, type: WidthType.DXA }, children: [new Paragraph(text)],
        })),
      })),
    });
    return Packer.toBuffer(new Document({ sections: [{
      headers: { default: new Header({ children: [new Paragraph('Heading')] }) },
      children: [new Paragraph('첫 문장'), new Paragraph({ text: '둘째 문장', alignment: AlignmentType.CENTER }),
        table, new Paragraph(''), new Paragraph('마지막')],
    }] }));
  }
  await ensureNodeDom();
  const bytes = await serializeHwpx('<p>위 문장</p>'.repeat(lines) + '<p>첫 문장</p><p>둘째 문장</p><table><tr><td>소속</td><td>이름</td></tr><tr><td>개발</td><td></td></tr></table><p>마지막</p>');
  if (format === 'hwpx') return Buffer.from(bytes);
  initSync({ module: await readFile(new URL(import.meta.resolve('@rhwp/core/rhwp_bg.wasm'))) });
  const doc = new HwpDocument(bytes);
  try { return Buffer.from(doc.exportHwp()); } finally { doc.free(); }
}

async function open(page: Page, format: string, lines = 0) {
  const buffer = await sample(format, lines);
  await page.goto('/');
  await page.evaluate(() => {
    for (const name of ['showOpenFilePicker', 'showSaveFilePicker'])
      Object.defineProperty(window, name, { value: undefined });
  });
  const pending = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: /파일 열기/ }).first().click();
  await (await pending).setFiles({ name: 'form.' + format, mimeType: 'application/octet-stream', buffer });
  await expect(page.locator('[data-source-id]').first()).toBeVisible({ timeout: 10_000 });
  return buffer;
}

// Exercise real page coordinates. Clicking the centre of the invisible focus
// proxy would not catch a browser redirecting a touch to another line.
async function point(page: Page, row: number, horizontal: number, below = 0) {
  const surface = await page.locator('[data-testid="docx-layout-canvas"],[data-testid="hangul-layout-page"]').first().boundingBox();
  const line = await page.locator('[data-source-id]').nth(row).boundingBox();
  return [surface!.x + surface!.width * horizontal, line!.y + line!.height * .5 + below] as const;
}

async function expectCaret(page: Page, text: string, offset: number) {
  const input = page.getByTestId('layout-live-editor');
  await expect(input).toBeFocused();
  await expect(input).toHaveText(text);
  await expect.poll(() => input.evaluate(element => {
    const selection = getSelection()!;
    if (!selection.isCollapsed || !selection.focusNode || !element.contains(selection.focusNode)) return -1;
    const range = document.createRange();
    range.selectNodeContents(element);
    range.setEnd(selection.focusNode, selection.focusOffset);
    return range.toString().length;
  })).toBe(offset);
}

test.describe('touch in the original layout', () => {
  test.use({ hasTouch: true, isMobile: true, viewport: { width: 390, height: 844 }, deviceScaleFactor: 2 });
  test('HWPX keeps the lower half of a scaled page interactive and shows text in an empty cell', async ({ page }) => {
    await open(page, 'hwpx', 29);
    const sheet = await page.getByTestId('hangul-layout-page').first().boundingBox();
    const [x, y] = await point(page, 29, .87);
    expect(y).toBeGreaterThan(sheet!.y + sheet!.height / 2);
    await page.touchscreen.tap(x, y);
    await expectCaret(page, '첫 문장', 4);
    await page.touchscreen.tap(...await point(page, 33, .77));
    await expectCaret(page, '', 0);
    const input = page.getByTestId('layout-live-editor');
    expect(await input.evaluate(el => parseFloat(getComputedStyle(el).fontSize))).toBeGreaterThan(0);
    await page.keyboard.insertText('연구');
    await expect(input).toHaveText('연구');
    await expect(page.locator('.ProseMirror td').last()).toHaveText('연구');
  });
  for (const format of ['docx', 'hwpx', 'hwp']) {
    test(`${format} selects the tapped line and cell away from the painted letters`, async ({ page }) => {
      await open(page, format);
      await page.touchscreen.tap(...await point(page, 0, .87));
      await expectCaret(page, '첫 문장', 4);
      await page.touchscreen.tap(...await point(page, 1, .08));
      await expectCaret(page, '둘째 문장', 0);
      await page.touchscreen.tap(...await point(page, 2, .43, format === 'docx' ? 13 : 3));
      await expectCaret(page, '소속', 2);
      await page.touchscreen.tap(...await point(page, 2, .76));
      await expectCaret(page, '이름', 2);
      await page.touchscreen.tap(...await point(page, 0, .05));
      await expectCaret(page, '첫 문장', 0);
      await page.keyboard.insertText('가');
      await expect(page.locator('.ProseMirror p').first()).toHaveText('가첫 문장');
      await expect(page.locator('.ProseMirror p').nth(1)).toHaveText('둘째 문장');
    });
  }
});

for (const format of ['docx', 'hwpx', 'hwp']) {
  test(`${format} keeps the active line in place during toolbar zoom`, async ({ page }) => {
    await page.setViewportSize({ width: 390, height: 844 });
    await open(page, format);
    await page.mouse.click(...await point(page, 1, .06));
    await expectCaret(page, '둘째 문장', 0);
    const caretY = () => page.evaluate(() => getSelection()!.getRangeAt(0).getBoundingClientRect().top);
    const before = await caretY();
    const canvas = page.locator('[data-testid="docx-layout-canvas"],[data-testid="hangul-layout-page"]').first();
    const width = (await canvas.boundingBox())!.width;
    for (let i = 0; i < 2; i++) await page.getByRole('button', { name: '확대', exact: true }).click();
    await expect.poll(async () => (await canvas.boundingBox())!.width).toBeGreaterThan(width * 1.4);
    await expectCaret(page, '둘째 문장', 0);
    await expect.poll(async () => Math.abs(await caretY() - before)).toBeLessThan(6);
  });

  test(`${format} uses the resized page after zoom, horizontal scrolling and fit`, async ({ page }) => {
    await page.setViewportSize({ width: 390, height: 844 });
    await open(page, format);
    const canvas = page.locator('[data-testid="docx-layout-canvas"],[data-testid="hangul-layout-page"]').first();
    const fit = (await canvas.boundingBox())!.width;
    for (let i = 0; i < 2; i++) await page.getByRole('button', { name: '확대', exact: true }).click();
    await expect.poll(async () => (await canvas.boundingBox())!.width).toBeGreaterThan(fit * 1.4);
    expect(await page.locator('[data-layout-scroller]').evaluate(el => el.scrollTop)).toBeLessThanOrEqual(1);
    await expect(page.locator('[data-source-id]').first()).toBeInViewport();
    await canvas.evaluate(node => {
      for (let el = node.parentElement; el; el = el.parentElement) {
        if (getComputedStyle(el).overflowX === 'auto') { el.scrollLeft = el.scrollWidth; break; }
      }
    });
    expect((await canvas.boundingBox())!.x).toBeLessThan(0);
    await page.mouse.click(...await point(page, 0, .83));
    await expectCaret(page, '첫 문장', 4);
    const cursorX = await page.evaluate(() => getSelection()!.getRangeAt(0).getBoundingClientRect().left);
    expect(cursorX).toBeGreaterThanOrEqual(0);
    expect(cursorX).toBeLessThan(390);
    await page.getByRole('button', { name: '화면에 맞추기' }).click();
    await expect.poll(async () => (await canvas.boundingBox())!.width).toBe(fit);
    await page.mouse.click(...await point(page, 1, .06));
    await expectCaret(page, '둘째 문장', 0);
  });
}

for (const format of ['docx', 'hwpx']) {
  test(`${format} skips non-fields in form mode and navigates attached table cells with Tab`, async ({ page }) => {
    await open(page, format);
    await page.getByTestId('form-mode').click();
    await expect(page.locator('[data-source-id]')).toHaveCount(4);
    // The form toolbar changes the page origin. The line above the table
    // is still painted but is not an editable field.
    await page.mouse.click(...await point(page, 0, .8, -26));
    await expect(page.getByTestId('layout-live-editor')).toHaveCount(0);
    await page.mouse.click(...await point(page, 0, .4));
    await expectCaret(page, '소속', 2);
    await page.keyboard.press('Tab');
    await expectCaret(page, '이름', 2);
    await page.keyboard.press('Tab');
    await expectCaret(page, '개발', 2);
    await page.keyboard.press('Shift+Tab');
    await expectCaret(page, '이름', 2);
    await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
  });
}

test('DOCX finishes composition on the first source before switching lines', async ({ page }) => {
  await open(page, 'docx');
  await page.mouse.click(...await point(page, 0, .75));
  await expectCaret(page, '첫 문장', 4);
  const input = page.getByTestId('layout-live-editor');
  await input.evaluate(el => {
    el.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
    el.append('한');
    el.dispatchEvent(new InputEvent('input', { bubbles: true, isComposing: true, data: '한' }));
  });
  await page.mouse.click(...await point(page, 1, .07));
  await input.evaluate(el => el.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '한' })));
  await expect(page.locator('.ProseMirror p').first()).toHaveText('첫 문장한');
  await expectCaret(page, '둘째 문장', 0);
  await page.keyboard.insertText('다');
  await expect(page.locator('.ProseMirror p').nth(1)).toHaveText('다둘째 문장');
  await expect(page.locator('.ProseMirror p').first()).toHaveText('첫 문장한');
});

test('DOCX allows direct entry in an empty cell without saving a measurement marker', async ({ page }) => {
  const original = await open(page, 'docx');
  await expect(page.locator('[data-source-id]')).toHaveCount(8);
  const save = async () => {
    const pending = page.waitForEvent('download');
    await page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click();
    return readFile(await (await pending).path());
  };
  expect((await save()).equals(original)).toBe(true);
  await page.getByTestId('form-mode').click();
  await expect(page.locator('[data-source-id]')).toHaveCount(4);
  await page.mouse.click(...await point(page, 2, .73, 14));
  await expectCaret(page, '', 0);
  await page.keyboard.insertText('영업');
  await expect(page.getByLabel('칸 내용', { exact: true })).toHaveValue('영업');
  await expect(page.getByTestId('rich-status-bar')).toContainText('배치 검사 통과');
  const archive = await JSZip.loadAsync(await save());
  const xml = await archive.file('word/document.xml')!.async('string');
  expect(xml).not.toContain('\u200b');
  expect(xml).toContain('영업');
  expect(xml.match(/<w:tc>.*?<\/w:tc>/g)?.map(cell => cell.match(/<w:t[^>]*>([^<]*)<\/w:t>/)?.[1]))
    .toEqual(['소속', '이름', '개발', '영업']);
});

test('DOCX header and distant white space never redirect input, and a real empty paragraph accepts text', async ({ page }) => {
  await open(page, 'docx');
  const canvas = page.getByTestId('docx-layout-canvas');
  const b = (await canvas.boundingBox())!;
  await page.mouse.click(b.x + .14 * b.width, b.y + .07 * b.width);
  await page.mouse.click(b.x + .72 * b.width, b.y + .55 * b.width);
  await expect(page.getByTestId('layout-live-editor')).toHaveCount(0);
  await expect(page.locator('[data-source-id]')).toHaveCount(8);
  const blank = await page.getByRole('textbox', { name: '문단 7 편집', exact: true }).boundingBox();
  await page.mouse.click(b.x + b.width * .71, blank!.y + blank!.height / 2);
  await expectCaret(page, '', 0);
  await page.keyboard.insertText('본문');
  await expect(page.locator('.ProseMirror p').nth(6)).toHaveText('본문');
});
