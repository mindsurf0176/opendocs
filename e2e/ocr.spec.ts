import { expect, test } from '@playwright/test';

test('offline OCR repeats after cancellation and keeps controls above the keyboard', async ({ page }) => {
  test.setTimeout(75000);
  const remote: string[] = [];
  // Playwright's route interception can break WebKit's blob worker loading.
  // Observe requests without changing how the browser resolves local URLs.
  page.on('request', request => {
    const url = new URL(request.url());
    if (/^https?:$/.test(url.protocol) && !['127.0.0.1','localhost'].includes(url.hostname)) {
      remote.push(url.hostname);
    }
  });
  // Only the Tauri shell is simulated. Recognition runs the shipped WASM and
  // language files against the actual generated PDF.
  await page.addInitScript(() => {
    Object.assign(window, {
      __OPENDOCS_OS__: 'macos',
      __TAURI_INTERNALS__: {
        transformCallback: () => 1,
        invoke: async (command: string) => {
          if (command === 'take_pending_open_files') return [];
          if (command === 'apple_scan') throw Error('Unexpected native recognition on Mac');
          return 1;
        },
      },
    });
  });
  await page.goto('/');
  await page.getByRole('button', { name: /PDF 문서|PDF document/ }).first().click();
  const scan = page.getByTestId('pdf-ocr');
  const dialog = page.locator('dialog[open]').filter({ has: page.locator('#scan-title') });
  const close = dialog.getByRole('button', { name: /^(닫기|취소|Close|Cancel)$/ });
  await scan.click();
  await close.click();
  const first = dialog.locator('input').first();
  for (let i = 0; i < 2; i++) {
    await scan.click();
    await expect(first).toHaveValue('OpenDocs Sample PDF', { timeout: 25000 });
    if (!i) await close.click();
  }
  await page.setViewportSize({width:402,height:874});
  await first.fill('한글 OpenDocs Sample PDF');
  await page.evaluate(() => {
    const view = window.visualViewport!;
    Object.defineProperties(view, {height:{value:430, configurable:true},offsetTop:{value:85,configurable:true}});
    view.dispatchEvent(new Event('resize'));
    view.dispatchEvent(new Event('scroll'));
  });
  await expect(dialog).toHaveAttribute('data-keyboard', '');
  for (const control of [close, first, dialog.getByRole('button',{name:/적용 후 미리보기|Apply and preview/})]) {
    const rect = await control.boundingBox();
    expect(rect!.y).toBeGreaterThanOrEqual(85);
    expect(rect!.y + rect!.height).toBeLessThanOrEqual(515);
  }
  await expect(first).toHaveValue('한글 OpenDocs Sample PDF');
  await close.click();
  await expect(dialog).toHaveCount(0);
  expect(remote).toEqual([]);
});
