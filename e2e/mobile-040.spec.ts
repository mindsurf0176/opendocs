import { expect, test, type Page } from '@playwright/test';

test.use({ hasTouch: true, isMobile: true, viewport: { width: 320, height: 650 } });

async function sample(page: Page, format: string) {
  await page.goto('/');
  await page.waitForFunction(() => !!Reflect.get(window, '__OPENDOCS_AGENT__'));
  await page.evaluate(kind => Reflect.get(window, '__OPENDOCS_AGENT__').openSample(kind), format);
}

test('PDF keeps the active match visible and the quick tools usable after rotation', async ({ page }) => {
  await sample(page, 'pdf');
  const tools = page.getByTestId('mobile-bottom-bar');
  await tools.getByRole('button', { name: '검색' }).tap();
  await page.getByPlaceholder('문서 내 검색…').fill('Generated');
  const results = page.getByRole('navigation', { name: '검색 결과' });
  await expect(results).toContainText('1쪽 · 1건');
  await expect(results.locator('mark')).toHaveText('Generated');
  for (const [width, height] of [[320, 650], [667, 375], [820, 910]]) {
    await page.setViewportSize({ width, height });
    await expect(tools).toBeInViewport({ ratio: 0.99 });
    await expect(page.locator('[data-active-hit]').first()).toBeInViewport({ ratio: 0.9 });
    expect(await tools.evaluate(el => el.scrollWidth <= el.clientWidth)).toBe(true);
    expect(await page.evaluate(() => document.body.scrollWidth)).toBeLessThanOrEqual(width);
  }
});

test('recovered HWPX starts on the edited paragraph without reverting the draft', async ({ page }) => {
  await sample(page, 'hwpx');
  const heading = page.locator('[data-source-id]').first();
  await heading.tap();
  const editor = page.getByTestId('layout-live-editor');
  await expect(editor).toHaveText('업무 협조 요청서');
  await editor.fill('업무 협조 확인서');
  await page.getByTestId('original-input-tools').getByRole('button', { name: '완료' }).tap();
  await expect(page.getByRole('img', { name: '기기에 임시 저장됨' })).toBeVisible();
  await page.reload();
  await page.getByTestId('mobile-document-home').getByRole('button', { name: /hwpx 복구/ }).tap();
  await heading.tap();
  await expect(editor).toHaveText('업무 협조 확인서');
});

test('a failed locked preview removes stale targets but keeps text for correction', async ({ page }) => {
  await sample(page, 'docx');
  const lock = page.getByTestId('layout-lock');
  await expect(lock).toHaveAttribute('aria-pressed', 'false');
  await lock.tap();
  await page.locator('[data-source-id]').first().tap();
  const text = '긴 제목 '.repeat(90).trim();
  await page.getByTestId('layout-live-editor').fill(text);
  const retry = page.getByRole('button', { name: '양식 다시 불러오기' });
  await expect(retry).toBeVisible({ timeout: 15000 });
  await expect(page.getByTestId('layout-edit-surface')).toHaveCount(0);
  await page.getByRole('button', { name: '본문 보기' }).tap();
  await expect(page.locator('.ProseMirror')).toContainText(text);
});
