// Run against a local preview of VITE_OPENDOCS_EDITION=mobile-store.
// The fake native bridge never calls StoreKit, Play Billing or a file provider.
import { chromium, webkit, expect } from '@playwright/test';

const origin = new URL(process.argv[2] || 'http://127.0.0.1:4174/');
if (origin.hostname !== '127.0.0.1') throw Error('Use a local preview');
for (const ios of [true, false]) {
  const browser = await (ios ? webkit : chromium).launch({
    executablePath: ios ? process.env.PLAYWRIGHT_WEBKIT_EXECUTABLE_PATH : process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH,
  });
  try {
    const page = await browser.newPage({
      isMobile: true, hasTouch: true, viewport: { width: 390, height: 844 },
      userAgent: ios ? 'Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X) AppleWebKit/605.1.15 Mobile/15E148' :
        'Mozilla/5.0 (Linux; Android 15) AppleWebKit/537.36 Chrome/135.0.0.0 Mobile Safari/537.36',
    });
    page.setDefaultTimeout(8000);
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    await page.addInitScript(isIos => {
      window.storeEvents = [];
      const billing = command => {
        window.storeEvents.push(command);
        if (command === 'check') return { unlocked: false };
        if (command === 'product') return { available: true };
        if (command === 'restore') return { unlocked: true };
        throw Error('Unexpected payment call ' + command);
      };
      if (!isIos) {
        const reply = command => id => window.__OPENDOCS_ANDROID_BILLING_RESOLVE__(id, JSON.stringify(billing(command)));
        window.OpenDocsAndroidBilling = {
          checkEntitlement: reply('check'), getProductInfo: reply('product'),
          restorePurchases: reply('restore'), purchasePro: reply('purchase'),
        };
      }
      Object.defineProperty(window, '__TAURI_INTERNALS__', { value: {
        transformCallback: () => 1,
        invoke: async (cmd, payload) => {
          if (cmd.startsWith('mobile_billing_')) return billing(cmd.slice('mobile_billing_'.length));
          if (cmd === 'take_pending_open_files') return [];
          if (cmd === 'export_ios_file' || cmd === 'plugin:dialog|save') {
            window.storeEvents.push('export');
            return null;
          }
          if (cmd === 'write_local_file') throw Error('Unexpected write ' + payload?.path);
          return 1;
        },
      } });
    }, ios);
    await page.goto(origin.href);
    const events = () => page.evaluate(() => window.storeEvents);
    const pro = page.getByTestId('mobile-pro-modal');
    const close = () => pro.getByRole('button', { name: '닫기' }).tap();
    const expectBlocked = async () => {
      await expect(pro).toBeVisible();
      expect(await events()).not.toContain('export');
    };
    const home = page.getByTestId('mobile-document-home');
    await home.getByText('샘플 문서 열기').tap();
    await home.getByRole('button', { name: 'Word 문서' }).tap();
    await page.getByTitle('HWPX로 내보내기').tap();
    await expectBlocked();
    await close();
    await page.getByRole('button', { name: '문서 목록 열기' }).tap();
    await page.getByTestId('convert-menu-btn').filter({ visible: true }).last().tap();
    await page.getByRole('menuitem').first().tap();
    await expectBlocked();
    await close();
    const sample = kind => page.evaluate(k => window.__OPENDOCS_AGENT__.openSample(k), kind);
    await sample('xlsx');
    await page.getByRole('button', { name: 'CSV', exact: true }).first().tap();
    await expectBlocked();
    await close();
    await sample('pdf');
    await page.getByTestId('pdf-signature-btn').tap();
    await expectBlocked();
    await close();
    await page.getByTestId('pdf-extract-btn').tap();
    await expectBlocked();
    await pro.getByRole('button', { name: '구매 복원' }).tap();
    await expect(pro.getByRole('button', { name: 'Pro 활성화됨' })).toBeVisible();
    await close();
    await page.getByTestId('pdf-extract-btn').tap();
    const extract = page.getByRole('dialog', { name: '페이지 추출' });
    await expect(extract).toBeVisible();
    await extract.getByRole('button', { name: '취소' }).tap();
    await sample('docx');
    await page.getByTitle('HWPX로 내보내기').tap();
    await expect.poll(events).toContain('export');
    expect(await events()).not.toContain('purchase');
    expect(errors).toEqual([]);
    console.log(ios ? 'iOS/WebKit' : 'Android/Chromium', 'five free routes, simulated restore, PDF extraction and conversion passed');
  } finally { await browser.close(); }
}
