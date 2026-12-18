import { expect, test } from '@playwright/test';
import { createHash } from 'node:crypto';

test('iPhone distinguishes an exported copy from a confirmed, fingerprinted original', async ({ browser }) => {
  const context = await browser.newContext({ locale: 'ko-KR', viewport: { width: 390, height: 844 }, hasTouch: true,
    userAgent: 'Mozilla/5.0 (iPhone; CPU iPhone OS 26_1 like Mac OS X) AppleWebKit/605.1.15 Mobile/15E148' });
  try {
    const page = await context.newPage();
    await page.addInitScript(() => {
      const state = { result: 'cancel', writes: [] as unknown[], copies: [] as string[] };
      Object.assign(window, { __iosSave: state, __TAURI_INTERNALS__: {
        transformCallback: () => 1,
        invoke: async (cmd: string, payload: unknown, options?: { headers: Record<string, string> }) => {
          if (cmd === 'plugin:dialog|open') return ['file:///private/mobile/Inbox/%EA%B8%B0%EB%A1%9D.txt'];
          if (cmd === 'read_local_file') return new TextEncoder().encode('처음').buffer;
          if (cmd === 'export_ios_file') {
            state.copies.push((payload as { name: string }).name);
            return state.copies.at(-1);
          }
          if (cmd === 'update_ios_original') {
            state.writes.push([new TextDecoder().decode(payload as Uint8Array), options?.headers]);
            if (state.result === 'conflict') throw '원본 내용이 달라졌습니다.';
            return state.result === 'saved';
          }
          if (cmd === 'take_pending_open_files') return [];
          return 1;
        },
      } });
    });
    await page.goto('/');
    await page.getByTestId('mobile-document-home').getByRole('button', { name: '파일 열기' }).click();
    await expect(page.locator('.cm-content')).toContainText('처음');
    const replace = async (find: string, value: string) => {
      await page.evaluate(([find, replace]) => Reflect.get(window, '__OPENDOCS_AGENT__')
        .applyOps([{ op: 'replace_text', find, replace }]), [find, value]);
      await expect(page.getByTitle('저장되지 않은 변경사항').first()).toBeAttached();
    };
    await replace('처음', '편집');
    const save = page.getByTitle('저장 (Cmd/Ctrl+S)', { exact: true });
    const dialog = page.getByRole('dialog', { name: '어디에 저장할까요?' });
    await save.click();
    await dialog.getByRole('button', { name: '사본 저장' }).click();
    await expect.poll(() => page.evaluate(() => Reflect.get(window, '__iosSave').copies)).toEqual(['기록-edited.txt']);
    await expect(page.getByTitle('저장되지 않은 변경사항').first()).toBeAttached();
    for (const result of ['cancel', 'conflict', 'saved']) {
      await page.evaluate(r => { Reflect.get(window, '__iosSave').result = r; }, result);
      await save.click();
      await dialog.getByRole('button', { name: '원본 선택 후 저장' }).click();
      await expect(save).toBeEnabled();
      if (result === 'conflict') await expect(page.getByText('원본 내용이 달라졌습니다.')).toBeVisible();
      if (result !== 'saved') await expect(page.getByTitle('저장되지 않은 변경사항').first()).toBeAttached();
    }
    await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
    await replace('편집', '최종');
    await save.click();
    await dialog.getByRole('button', { name: '원본 선택 후 저장' }).click();
    await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
    const headers = (s: string) => ({ 'x-opendocs-name': encodeURIComponent('기록.txt'),
      'x-opendocs-sha256': createHash('sha256').update(s).digest('hex') });
    const first = ['편집', headers('처음')];
    expect(await page.evaluate(() => Reflect.get(window, '__iosSave').writes))
      .toEqual([first, first, first, ['최종', headers('편집')]]);
  } finally { await context.close(); }
});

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
    locale: 'ko-KR', viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true,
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
