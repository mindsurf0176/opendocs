import { expect, test } from '@playwright/test';

test('mobile home keeps one file entry and cancellation leaves it usable', async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 660 });
  await page.goto('/');
  const home = page.getByTestId('mobile-document-home');
  const open = home.getByRole('button', { name: '파일 열기' });
  await expect(open).toBeVisible();
  await expect(page.getByRole('button', { name: '로컬 파일 열기', exact: true })).not.toBeVisible();
  await expect(home.getByText('파일을 열면 여기에 표시됩니다.')).toBeVisible();
  await page.evaluate(() => Object.defineProperty(window, 'showOpenFilePicker', { value: undefined }));
  const chooser = page.waitForEvent('filechooser');
  await open.click();
  await (await chooser).element().dispatchEvent('cancel');
  await expect(open).toBeEnabled();
  await expect(page.getByRole('alert')).toHaveCount(0);
});

test('mobile selection retains good files and explains a read failure without discarding them', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/');
  await page.evaluate(() => {
    Object.defineProperty(window, 'showOpenFilePicker', { value: undefined });
    const read = File.prototype.arrayBuffer;
    File.prototype.arrayBuffer = function () {
      return this.name === 'unavailable.txt' ? Promise.reject(new Error('File not available')) : read.call(this);
    };
  });
  const home = page.getByTestId('mobile-document-home');
  const chooser = page.waitForEvent('filechooser');
  await home.getByRole('button', { name: '파일 열기' }).click();
  await (await chooser).setFiles([
    { name: 'unavailable.txt', mimeType: 'text/plain', buffer: Buffer.from('Not read') },
    { name: '한글 파일 #1.txt', mimeType: 'text/plain', buffer: Buffer.from('모바일 파일 열기 검증') },
  ]);
  await expect(page.getByRole('main')).toContainText('모바일 파일 열기 검증');
  await expect(page.getByTestId('print-modal-btn')).not.toBeVisible();
  await expect(page.getByTestId('mobile-bottom-bar').getByRole('button', { name: '인쇄/PDF' })).toBeVisible();
  const error = page.getByRole('alert');
  await expect(error).toContainText('unavailable.txt');
  await expect(error).toContainText('기기에 다운로드');
  await error.getByRole('button', { name: '파일 열기 오류 닫기' }).click();
  await page.getByRole('button', { name: '홈 화면' }).click();
  const recent = home.getByRole('region', { name: '최근 문서' });
  await expect(recent.getByText('한글 파일 #1.txt', { exact: true })).toBeVisible();
  await expect(recent.getByText('unavailable.txt', { exact: true })).toHaveCount(0);
});

test('iOS bridge imports a file URL with its original name and exports a filled copy', async ({ browser }) => {
  const context = await browser.newContext({
    viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true,
    userAgent: 'Mozilla/5.0 (iPhone; CPU iPhone OS 26_1 like Mac OS X) AppleWebKit/605.1.15 Mobile/15E148',
  });
  try {
    const page = await context.newPage();
    await page.addInitScript(() => {
      const mock = { calls: [] as [string, unknown][] };
      const url = 'file:///private/mobile/Inbox/%ED%95%9C%EA%B8%80%20%231.txt';
      Object.defineProperty(window, '__nativeFileTest', { value: mock });
      Object.defineProperty(window, '__TAURI_INTERNALS__', { value: {
        transformCallback: () => 1,
        invoke: async (cmd: string, payload: unknown) => {
          mock.calls.push([cmd, payload]);
          if (cmd === 'plugin:dialog|open') return [url];
          if (cmd === 'read_local_file') return new TextEncoder().encode('한글 iOS 파일').buffer;
          if (cmd === 'export_ios_file') return '한글 #1.txt';
          if (cmd === 'take_pending_open_files') return [];
          return 1;
        },
      } });
    });
    await page.goto('/');
    await page.getByTestId('mobile-document-home').getByRole('button', { name: '파일 열기' }).click();
    await expect(page.getByRole('main')).toContainText('한글 iOS 파일');
    await expect(page.locator('header')).toContainText('한글 #1.txt');
    await page.getByTitle('저장 (Cmd/Ctrl+S)', { exact: true }).click();
    await expect.poll(() => page.evaluate(() => Reflect.get(window, '__nativeFileTest').calls)).toEqual(expect.arrayContaining([
      ['plugin:dialog|open', { options: { multiple: true, directory: false, pickerMode: 'document', fileAccessMode: 'copy' } }],
      ['read_local_file', { path: 'file:///private/mobile/Inbox/%ED%95%9C%EA%B8%80%20%231.txt' }],
      ['export_ios_file', { name: '한글 #1.txt', bytes: [...Buffer.from('한글 iOS 파일')] }],
    ]));
  } finally { await context.close(); }
});
