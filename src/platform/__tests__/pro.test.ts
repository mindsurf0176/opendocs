import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { isIosTauriRuntime } from '../runtime';
import {
  detectAppPlatform,
  fetchMobileProProduct,
  isProFeatureAllowed,
  purchaseMobilePro,
  registerMobileBillingAdapter,
  resolveEntitlementState,
  restoreMobilePro,
  setMobileProUnlockedLocal,
  syncMobileProEntitlement,
} from '../pro';
import {
  createTauriMobileBillingAdapter,
  initMobileBillingBridge,
  OPENDOCS_PRO_PRODUCT_ID,
} from '../mobileBillingBridge';

describe('Open Core mobile Pro entitlement state machine', () => {
  beforeEach(() => {
    setMobileProUnlockedLocal(false);
    registerMobileBillingAdapter(null);
  });

  afterEach(() => {
    vi.unstubAllGlobals();
    setMobileProUnlockedLocal(false);
    registerMobileBillingAdapter(null);
  });

  it('detects platform conservatively from runtime and userAgent', () => {
    expect(detectAppPlatform({ tauri: false, userAgent: 'Mozilla/5.0 iPhone' })).toBe('web');
    expect(detectAppPlatform({ tauri: true, userAgent: 'Mozilla/5.0 Macintosh' })).toBe('desktop');
    expect(detectAppPlatform({ tauri: true, userAgent: 'Mozilla/5.0 iPhone OS 18_0' })).toBe('ios');
    expect(detectAppPlatform({ tauri: true, userAgent: 'Mozilla/5.0 Linux; Android 15' })).toBe(
      'android',
    );
  });

  it('uses the native iOS target even when desktop mode reports no touch capabilities', () => {
    vi.stubGlobal('__TAURI_INTERNALS__', {});
    vi.stubGlobal('__OPENDOCS_OS__', 'ios');
    vi.stubGlobal('navigator', { userAgent: 'Mozilla/5.0 (Macintosh)', maxTouchPoints: 0 });
    expect(isIosTauriRuntime()).toBe(true);
    expect(initMobileBillingBridge({ editionFlag: 'mobile-store' })).toBe(true);
    expect(resolveEntitlementState({ editionFlag: 'mobile-store' })).toMatchObject({
      platform: 'ios', edition: 'mobile-free', provider: 'storekit2', isUnlocked: false,
    });
    expect(resolveEntitlementState({ editionFlag: 'open-source' }).edition).toBe('open-source');
  });

  it('identifies a multi-touch iPad fallback without switching a Mac or a browser to StoreKit', () => {
    const ipad = { tauri: true, userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15)', maxTouchPoints: 5 };
    expect(detectAppPlatform(ipad)).toBe('ios');
    expect(detectAppPlatform({ ...ipad, maxTouchPoints: 1 })).toBe('desktop');
    expect(detectAppPlatform({ ...ipad, nativeOS: 'macos' })).toBe('desktop');
    expect(detectAppPlatform({ ...ipad, nativeOS: 'android' })).toBe('android');
    expect(detectAppPlatform({ ...ipad, tauri: false, nativeOS: 'ios' })).toBe('web');
  });

  it('keeps open-source desktop and web builds permanently unlocked with ads disabled', () => {
    const desktopState = resolveEntitlementState({
      editionFlag: 'open-source',
      platform: 'desktop',
    });
    expect(desktopState).toEqual({
      platform: 'desktop',
      edition: 'open-source',
      isUnlocked: true,
      adsEnabled: false,
      provider: 'open-source',
    });
    expect(isProFeatureAllowed(desktopState, 'cross_format_convert')).toBe(true);

    // Even if editionFlag=mobile-store leaks into a desktop build, desktop stays unlocked.
    const desktopLeakGuard = resolveEntitlementState({
      editionFlag: 'mobile-store',
      platform: 'desktop',
      localUnlocked: false,
    });
    expect(desktopLeakGuard.edition).toBe('open-source');
    expect(desktopLeakGuard.isUnlocked).toBe(true);
    expect(desktopLeakGuard.adsEnabled).toBe(false);
  });

  it('gates mobile-store free vs. Pro state cleanly and handles purchase/restore', async () => {
    const iosFree = resolveEntitlementState({
      editionFlag: 'mobile-store',
      platform: 'ios',
      localUnlocked: false,
    });
    expect(iosFree).toEqual({
      platform: 'ios',
      edition: 'mobile-free',
      isUnlocked: false,
      adsEnabled: false,
      provider: 'storekit2',
    });
    expect(isProFeatureAllowed(iosFree, 'pdf_signature_and_extract')).toBe(false);

    registerMobileBillingAdapter({
      getProductInfo: async () => ({ available: true, displayPrice: '₩8,900', title: 'OpenDocs Pro' }),
      checkEntitlement: async () => false,
      purchasePro: async () => ({ unlocked: true, message: '구매 완료' }),
      restorePurchases: async () => ({ unlocked: false, message: '내역 없음' }),
    });

    const product = await fetchMobileProProduct({ editionFlag: 'mobile-store', platform: 'ios' });
    expect(product).toEqual({ available: true, displayPrice: '₩8,900', title: 'OpenDocs Pro' });

    const bought = await purchaseMobilePro({ editionFlag: 'mobile-store', platform: 'ios' });
    expect(bought.state.edition).toBe('mobile-pro');
    expect(bought.state.isUnlocked).toBe(true);
    expect(bought.state.adsEnabled).toBe(false);
    expect(isProFeatureAllowed(bought.state, 'lossless_batch_tools')).toBe(true);

    const restored = await restoreMobilePro({ editionFlag: 'mobile-store', platform: 'android' });
    expect(restored.state.platform).toBe('android');
    expect(restored.state.provider).toBe('google-play-billing');
    expect(restored.state.edition).toBe('mobile-free');
    expect(restored.state.adsEnabled).toBe(false);
  });

  it('keeps mobile billing bridge inert on open-source desktop and falls back safely off-device', async () => {
    expect(OPENDOCS_PRO_PRODUCT_ID).toBe('app.opendocs.editor.pro.lifetime');
    expect(
      initMobileBillingBridge({ editionFlag: 'open-source', platform: 'desktop' }),
    ).toBe(false);
    const desktopState = resolveEntitlementState({
      editionFlag: 'open-source',
      platform: 'desktop',
    });
    expect(desktopState.isUnlocked).toBe(true);

    const adapter = createTauriMobileBillingAdapter();
    await expect(adapter.checkEntitlement()).resolves.toBe(false);
    const purchaseRes = await adapter.purchasePro();
    expect(purchaseRes.unlocked).toBe(false);
    expect(purchaseRes.message).toContain('StoreKit 2');

    const restoreRes = await adapter.restorePurchases();
    expect(restoreRes.unlocked).toBe(false);

    expect(
      initMobileBillingBridge({ editionFlag: 'mobile-store', platform: 'ios' }),
    ).toBe(true);
    const synced = await purchaseMobilePro({ editionFlag: 'mobile-store', platform: 'ios' });
    expect(synced.state.isUnlocked).toBe(false);
    expect(synced.state.adsEnabled).toBe(false);
  });

  it('keeps a confirmed purchase when the bridge has no answer but accepts a confirmed negative', async () => {
    const options = { editionFlag: 'mobile-store', platform: 'android' as const };
    const cache = new Map<string, string>();
    vi.stubGlobal('localStorage', {
      getItem: (k: string) => cache.get(k) ?? null,
      setItem: (k: string, v: string) => cache.set(k, v),
      removeItem: (k: string) => cache.delete(k),
    });
    setMobileProUnlockedLocal(true);
    registerMobileBillingAdapter(createTauriMobileBillingAdapter());
    let payload = '{}';
    const reply = (id: string) => window.__OPENDOCS_ANDROID_BILLING_RESOLVE__?.(id, payload);
    window.OpenDocsAndroidBilling = { getProductInfo: reply, checkEntitlement: reply,
      purchasePro: reply, restorePurchases: reply };
    try {
      expect((await syncMobileProEntitlement(options)).isUnlocked).toBe(true);
      expect(await restoreMobilePro(options)).toMatchObject({ state: { isUnlocked: true }, failed: true });
      payload = '{"unlocked":false}';
      expect((await syncMobileProEntitlement(options)).isUnlocked).toBe(false);
    } finally { delete window.OpenDocsAndroidBilling; vi.unstubAllGlobals(); }
  });

  it('routes Android mobile-store billing calls through OpenDocsAndroidBilling when available', async () => {
    const g = globalThis as unknown as { window?: Record<string, unknown> };
    const hadWindow = 'window' in globalThis;
    const win: Record<string, unknown> = g.window ?? {};
    if (!hadWindow) {
      g.window = win;
    }

    win.OpenDocsAndroidBilling = {
      getProductInfo(callbackId: string, productId: string) {
        const resolve = win.__OPENDOCS_ANDROID_BILLING_RESOLVE__ as
          | ((id: string, json: string) => void)
          | undefined;
        resolve?.(
          callbackId,
          JSON.stringify({
            available: true,
            displayPrice: '$5.99',
            title: `${productId} Pro`,
          }),
        );
      },
      checkEntitlement(callbackId: string) {
        const resolve = win.__OPENDOCS_ANDROID_BILLING_RESOLVE__ as
          | ((id: string, json: string) => void)
          | undefined;
        resolve?.(callbackId, JSON.stringify({ unlocked: true }));
      },
      purchasePro(callbackId: string) {
        const resolve = win.__OPENDOCS_ANDROID_BILLING_RESOLVE__ as
          | ((id: string, json: string) => void)
          | undefined;
        resolve?.(callbackId, JSON.stringify({ unlocked: true }));
      },
      restorePurchases(callbackId: string) {
        const resolve = win.__OPENDOCS_ANDROID_BILLING_RESOLVE__ as
          | ((id: string, json: string) => void)
          | undefined;
        resolve?.(callbackId, JSON.stringify({ unlocked: false, message: '내역 없음' }));
      },
    };

    try {
      const adapter = createTauriMobileBillingAdapter();
      await expect(adapter.getProductInfo?.()).resolves.toEqual({
        available: true,
        displayPrice: '$5.99',
        title: `${OPENDOCS_PRO_PRODUCT_ID} Pro`,
      });
      await expect(adapter.checkEntitlement()).resolves.toBe(true);
      await expect(adapter.purchasePro()).resolves.toEqual({
        unlocked: true,
        cancelled: undefined,
        message: undefined,
      });
      await expect(adapter.restorePurchases()).resolves.toEqual({
        unlocked: false,
        message: '내역 없음',
      });
    } finally {
      delete win.OpenDocsAndroidBilling;
      delete win.__OPENDOCS_ANDROID_BILLING_RESOLVE__;
      if (!hadWindow) {
        delete g.window;
      }
    }
  });
});
