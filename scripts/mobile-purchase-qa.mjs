// Use a local mobile-store preview. No StoreKit, device files or real payments.
import { webkit, expect } from '@playwright/test';

const origin = new URL(process.argv[2] || 'http://127.0.0.1:4174/');
if (origin.hostname !== '127.0.0.1') throw Error('Use a local preview');
const browser = await webkit.launch({ executablePath: process.env.PLAYWRIGHT_WEBKIT_EXECUTABLE_PATH });
try {
  for (const scenario of ['restore', 'purchase', 'pending', 'inflight', 'conversion', 'signature', 'english']) {
    const page = await browser.newPage({
      isMobile: true, hasTouch: true, viewport: { width: 820, height: 1180 },
      locale: scenario === 'english' ? 'en-US' : 'ko-KR',
      userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15) AppleWebKit/605.1.15 Safari/605.1.15',
    });
    const errors = [];
    page.setDefaultTimeout(10000);
    page.on('pageerror', error => errors.push(error.message));
    await page.addInitScript(mode => {
      const callbacks = [];
      window.events = [];
      window.paid = false;
      window.__OPENDOCS_OS__ = 'ios';
      window.__TAURI_INTERNALS__ = {
        transformCallback: fn => callbacks.push(fn) - 1,
        invoke: async (cmd, args) => {
          if (cmd === 'plugin:event|listen' && args.event === 'opendocs://store-changed') {
            window.storeUpdate = callbacks[args.handler];
          }
          if (cmd === 'take_pending_open_files') return [];
          if (cmd === 'export_ios_file') { window.events.push('export'); return null; }
          if (cmd === 'write_local_file') throw Error('Unexpected file write');
          if (!cmd.startsWith('mobile_billing_')) return 1;
          const action = cmd.slice('mobile_billing_'.length);
          window.events.push(action);
          if (action === 'product') return { available: true, displayPrice: '$5.99' };
          if (action === 'check') {
            if (['restore', 'purchase'].includes(mode) && !window.oldCheck)
              return new Promise(resolve => { window.oldCheck = () => resolve({ unlocked: false }); });
            return { unlocked: window.paid };
          }
          if (mode === 'pending') return { unlocked: false, pending: true };
          if (mode === 'inflight')
            return new Promise(resolve => { window.cancel = () => resolve({ unlocked: false, cancelled: true }); });
          window.paid = true;
          return { unlocked: true };
        },
      };
    }, scenario);
    await page.goto(origin.href);
    const home = page.getByTestId('mobile-pro-home-btn').filter({ visible: true });
    const modal = page.getByTestId('mobile-pro-modal');
    const buy = modal.getByRole('button', { name: 'Pro 잠금 해제 ($5.99)' });
    const calls = name => page.evaluate(n => window.events.filter(x => x === n).length, name);
    const cache = () => page.evaluate(() => localStorage.getItem('opendocs:mobile-pro-unlocked'));
    await expect(home).toBeVisible();
    if (scenario === 'english') {
      await expect(home).toContainText('Unlock');
      await home.tap();
      await expect(modal.getByRole('button', { name: 'Unlock Pro ($5.99)' })).toBeEnabled();
      await expect(modal.getByRole('button', { name: 'Restore purchases' })).toBeVisible();
      await modal.getByRole('button', { name: 'Close' }).tap();
      await page.getByRole('combobox', { name: 'Language' }).first().selectOption('ko');
      await page.reload();
      await expect(home).toContainText('잠금 해제');
    } else {
      if (scenario === 'conversion' || scenario === 'signature') {
        await page.evaluate(kind => window.__OPENDOCS_AGENT__.openSample(kind), scenario === 'conversion' ? 'docx' : 'pdf');
        if (scenario === 'conversion') await page.getByTitle('HWPX로 내보내기').tap();
        else await page.getByTestId('pdf-signature-btn').tap();
      } else await home.tap();
      await expect(buy).toBeEnabled();
      if (scenario === 'restore') await modal.getByRole('button', { name: '구매 복원' }).tap();
      else await buy.tap();
      if (scenario === 'inflight') {
        await modal.getByRole('button', { name: '닫기' }).tap();
        await home.tap();
        await expect(modal.getByRole('button', { name: '결제 확인 중…' })).toBeDisabled();
        await expect(modal.getByRole('button', { name: '구매 복원' })).toBeDisabled();
        await page.evaluate(() => window.cancel());
        await expect(buy).toBeEnabled();
      } else if (scenario === 'pending') {
        await expect(modal.getByText(/결제 승인 대기/)).toBeVisible();
        await expect(buy).toHaveCount(0);
        await page.reload();
        await home.tap();
        await expect(modal.getByText(/결제 승인 대기/)).toBeVisible();
        await page.waitForFunction(() => !!window.storeUpdate);
        await page.evaluate(() => { window.paid = true; window.storeUpdate({}); });
        await expect(home).toContainText('활성화됨');
        await page.evaluate(() => { window.paid = false; window.storeUpdate({}); });
        await expect(home).toContainText('잠금 해제');
        expect(await cache()).toBeNull();
      } else if (scenario === 'conversion') {
        await expect.poll(() => calls('export'), { timeout: 15000 }).toBe(1);
      } else if (scenario === 'signature') {
        await expect(modal).toBeHidden();
        await expect(page.getByRole('dialog', { name: /서명/ })).toBeVisible();
      } else {
        await expect(home).toContainText('활성화됨');
        await page.evaluate(async () => {
          window.oldCheck();
          await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
        });
        await expect(home).toContainText('활성화됨');
        expect(await cache()).toBe('true');
      }
      expect(await calls('purchase')).toBeLessThanOrEqual(1);
    }
    expect(errors).toEqual([]);
    console.log('PASS', scenario);
    await page.close();
  }
} finally {
  await browser.close();
}
