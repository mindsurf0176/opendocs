// Run against a local preview of VITE_OPENDOCS_EDITION=mobile-store.
// The fake native bridge never calls StoreKit, Play Billing or a file provider.
import { chromium, webkit, expect } from '@playwright/test';

const origin = new URL(process.argv[2] || 'http://127.0.0.1:4174/');
if (origin.hostname !== '127.0.0.1') throw Error('Use a local preview');
for (const device of ['iPad', 'iPad-native', 'iPhone', 'Android']) {
  const ios = device !== 'Android';
  const tablet = device.startsWith('iPad');
  const landscape = device === 'iPad-native';
  const browser = await (ios ? webkit : chromium).launch({
    executablePath: ios ? process.env.PLAYWRIGHT_WEBKIT_EXECUTABLE_PATH : process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH,
  });
  try {
    const page = await browser.newPage({
      isMobile: true, hasTouch: true, locale: 'ko-KR',
      viewport: landscape ? { width: 1180, height: 820 } : tablet ? { width: 820, height: 1180 } : { width: 390, height: 844 },
      userAgent: tablet ? 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15) AppleWebKit/605.1.15 Version/18.0 Safari/605.1.15' :
        ios ? 'Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X) AppleWebKit/605.1.15 Mobile/15E148' :
        'Mozilla/5.0 (Linux; Android 15) AppleWebKit/537.36 Chrome/135.0.0.0 Mobile Safari/537.36',
    });
    page.setDefaultTimeout(8000);
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    await page.addInitScript(({ isIos, model }) => {
      if (model === 'iPad-native') {
        Object.defineProperty(window, '__OPENDOCS_OS__', { value: 'ios' });
        Object.defineProperty(navigator, 'maxTouchPoints', { value: 0 });
      } else if (model === 'iPad') {
        Object.defineProperty(navigator, 'maxTouchPoints', { value: 5 });
      }
      window.storeEvents = [];
      const billing = command => {
        window.storeEvents.push(command);
        if (command === 'check') return { unlocked: false };
        if (command === 'product') {
          if (model === 'iPad' && window.storeEvents.filter(x => x === command).length === 1) return { available: false };
          return { available: true, displayPrice: '$5.99' };
        }
        if (command === 'purchase') return { unlocked: false, cancelled: true };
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
          if (cmd.startsWith('mobile_billing_')) {
            if (payload?.productId !== 'app.opendocs.editor.pro.lifetime') throw Error('Unexpected product');
            return billing(cmd.slice('mobile_billing_'.length));
          }
          if (cmd === 'take_pending_open_files') return [];
          if (cmd === 'export_ios_file' || cmd === 'plugin:dialog|save') {
            window.storeEvents.push('export');
            return null;
          }
          if (cmd === 'write_local_file') throw Error('Unexpected write ' + payload?.path);
          return 1;
        },
      } });
    }, { isIos: ios, model: device });
    await page.goto(origin.href);
    const events = () => page.evaluate(() => window.storeEvents);
    const pro = page.getByTestId('mobile-pro-modal');
    const close = () => pro.getByRole('button', { name: '닫기' }).tap();
    const expectBlocked = async () => {
      await expect(pro).toBeVisible();
      expect(await events()).not.toContain('export');
    };
    const homeEntry = page.getByTestId('mobile-pro-home-btn').filter({ visible: true });
    const menuEntry = page.getByTestId('mobile-pro-open-btn');
    const purchase = pro.getByRole('button', { name: 'Pro 잠금 해제 ($5.99)' });
    const sample = kind => page.evaluate(k => window.__OPENDOCS_AGENT__.openSample(k), kind);
    await expect(homeEntry).toBeInViewport();
    await homeEntry.tap();
    if (device === 'iPad') {
      await expect(pro.getByRole('button', { name: 'Pro 잠금 해제' })).toBeDisabled();
      await pro.getByRole('button', { name: '가격 다시 확인' }).tap();
    }
    await expect(purchase).toBeEnabled();
    await expect(pro.getByRole('button', { name: '구매 복원' })).toBeInViewport();
    await close();
    if (tablet) await sample('xlsx');
    if (!(await menuEntry.isVisible())) await page.getByRole('button', { name: '문서 목록 열기' }).tap();
    await expect(menuEntry).toBeInViewport();
    await menuEntry.tap();
    await expect(purchase).toBeInViewport();
    if (tablet) {
      await purchase.tap();
      await expect.poll(events).toContain('purchase');
      await expect(purchase).toBeEnabled();
      await pro.getByRole('button', { name: '구매 복원' }).tap();
      await expect(pro.getByRole('button', { name: 'Pro 활성화됨' })).toBeDisabled();
      expect((await events()).filter(x => x === 'purchase')).toHaveLength(1);
      expect(errors).toEqual([]);
      console.log(device, 'WebKit: Home and spreadsheet menu, simulated StoreKit price, cancellation and restore passed');
      continue;
    }
    await close();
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
    // The original extraction request resumes once after a verified restore.
    await expect(pro).toBeHidden();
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
