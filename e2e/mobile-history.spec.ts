import { expect, test } from '@playwright/test';

test.use({ hasTouch: true, isMobile: true, viewport: { width: 320, height: 568 } });

test('recent drafts and history stay usable on small portrait and landscape screens', async ({ page }) => {
  await page.goto('/');
  const home = page.getByTestId('mobile-document-home');
  await expect(home).toBeVisible();
  const name = '연간프로젝트계획서'.repeat(6) + '.docx';
  await page.evaluate(name => new Promise<void>((resolve, reject) => {
    const request = indexedDB.open('opendocs_workspace_v1', 2);
    request.onerror = () => reject(request.error);
    request.onsuccess = () => {
      const db = request.result;
      const tx = db.transaction('catalog', 'readwrite');
      const row = { id: 'example', name, format: 'docx', updatedAt: Date.now(), fileSize: 4000, draft: true };
      tx.objectStore('catalog').put({ ...row, version: 6,
        versions: Array.from({ length: 5 }, (_, i) => ({ ...row, version: 5 - i })) });
      tx.oncomplete = () => { db.close(); resolve(); };
      tx.onabort = () => reject(tx.error);
    };
  }), name);
  await page.reload();
  await home.getByRole('combobox').selectOption('en');
  const entry = home.getByRole('button', { name: /Recover/ });
  await expect(entry).toBeVisible();
  expect(await home.getByRole('combobox').evaluate(el => el.offsetHeight)).toBeGreaterThanOrEqual(48);
  expect(await entry.getByText(name).evaluate(el => el.clientWidth)).toBeGreaterThan(100);
  await home.getByRole('button', { name: /previous versions/ }).tap();
  const dialog = page.getByRole('dialog');
  const close = dialog.getByRole('button', { name: 'Close', exact: true });
  await expect(close).toBeVisible();
  await page.setViewportSize({ width: 667, height: 375 });
  await dialog.getByRole('button', { name: 'Compare with latest' }).last().scrollIntoViewIfNeeded();
  await expect(close).toBeInViewport({ ratio: 0.99 });
  expect(await close.evaluate(el => Math.min(el.clientWidth, el.clientHeight))).toBeGreaterThanOrEqual(44);
  expect(await dialog.evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
  await close.tap();
  await expect(home).toBeVisible();
  await expect(page.getByRole('button', { name: 'Open local file' })).not.toBeVisible();
  await home.getByRole('button', { name: /remove from recents/ }).tap();
  await dialog.getByRole('button', { name: 'Cancel' }).tap();
  await expect(entry).toBeVisible();
  await page.setViewportSize({ width: 390, height: 844 });
  await home.getByRole('button', { name: 'Recent document settings' }).tap();
  expect(await dialog.getByRole('combobox').evaluate(el => el.offsetHeight)).toBeGreaterThanOrEqual(48);
  await close.tap();
});
