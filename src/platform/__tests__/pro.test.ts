import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import {
  detectAppPlatform,
  isProFeatureAllowed,
  purchaseMobilePro,
  registerMobileBillingAdapter,
  resolveEntitlementState,
  restoreMobilePro,
  setMobileProUnlockedLocal,
} from '../pro';

describe('Open Core mobile Pro entitlement state machine', () => {
  beforeEach(() => {
    setMobileProUnlockedLocal(false);
    registerMobileBillingAdapter(null);
  });

  afterEach(() => {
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
      checkEntitlement: async () => false,
      purchasePro: async () => ({ unlocked: true, message: '구매 완료' }),
      restorePurchases: async () => ({ unlocked: false, message: '내역 없음' }),
    });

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
});
