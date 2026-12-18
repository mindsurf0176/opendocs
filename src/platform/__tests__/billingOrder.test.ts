import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  billingSnapshot, dismissDeclinedRequest, purchaseMobilePro, registerMobileBillingAdapter,
  resolveEntitlementState, restoreMobilePro, setMobileProUnlockedLocal, syncMobileProEntitlement,
  type MobileBillingAdapter,
} from '../pro';

const opts = { editionFlag: 'mobile-store', platform: 'ios' as const };
function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>(accept => { resolve = accept; });
  return { promise, resolve };
}
function setup(overrides: Partial<MobileBillingAdapter>) {
  const cache = new Map<string, string>();
  vi.stubGlobal('localStorage', {
    getItem: (k: string) => cache.get(k) ?? null,
    setItem: (k: string, v: string) => cache.set(k, v),
    removeItem: (k: string) => cache.delete(k),
  });
  registerMobileBillingAdapter({
    checkEntitlement: async () => false,
    purchasePro: async () => ({ unlocked: true }),
    restorePurchases: async () => ({ unlocked: true }),
    ...overrides,
  });
}

afterEach(() => {
  registerMobileBillingAdapter(null);
  vi.unstubAllGlobals();
});

describe('mobile purchase ordering and cache', () => {
  it.each([purchaseMobilePro, restoreMobilePro])('discards a stale check after %s', async action => {
    const old = deferred<boolean>();
    setup({ checkEntitlement: () => old.promise });
    const launch = syncMobileProEntitlement(opts);
    expect((await action(opts)).state.isUnlocked).toBe(true);
    old.resolve(false);
    expect((await launch).isUnlocked).toBe(true);
    expect(resolveEntitlementState(opts).isUnlocked).toBe(true);
    expect(billingSnapshot().state?.isUnlocked).toBe(true);
  });
  it('blocks competing requests even if the original UI was dismissed', async () => {
    const request = deferred<{ unlocked: boolean; cancelled: boolean }>();
    const purchase = vi.fn(() => request.promise);
    const restore = vi.fn(async () => ({ unlocked: false }));
    setup({ purchasePro: purchase, restorePurchases: restore });
    const first = purchaseMobilePro(opts);
    await purchaseMobilePro(opts);
    await restoreMobilePro(opts);
    expect(purchase).toHaveBeenCalledTimes(1);
    expect(restore).not.toHaveBeenCalled();
    expect(billingSnapshot().busy).toBe('purchase');
    request.resolve({ unlocked: false, cancelled: true });
    expect((await first).cancelled).toBe(true);
    expect(billingSnapshot().busy).toBeNull();
  });
  it('keeps pending distinct from cancellation until verified approval arrives', async () => {
    const purchase = vi.fn(async () => ({ unlocked: false, pending: true }));
    let paid = false;
    setup({ purchasePro: purchase, checkEntitlement: async () => paid });
    await purchaseMobilePro(opts);
    await syncMobileProEntitlement(opts);
    await purchaseMobilePro(opts);
    expect(purchase).toHaveBeenCalledTimes(1);
    expect(billingSnapshot().pending).toBe(true);
    paid = true;
    expect((await syncMobileProEntitlement(opts, true)).isUnlocked).toBe(true);
    expect(billingSnapshot().pending).toBe(false);
    paid = false;
    expect((await syncMobileProEntitlement(opts, true)).isUnlocked).toBe(false);
    expect(resolveEntitlementState(opts).isUnlocked).toBe(false);
  });
  it('allows clearing a declined request without launching a purchase', async () => {
    const purchase = vi.fn(async () => ({ unlocked: false, pending: true }));
    setup({ purchasePro: purchase });
    await purchaseMobilePro(opts);
    dismissDeclinedRequest();
    expect(billingSnapshot().pending).toBe(false);
    expect(purchase).toHaveBeenCalledTimes(1);
  });
  it('retains verified access on offline misses and failed verification', async () => {
    setup({ restorePurchases: async () => { throw Error('offline'); } });
    setMobileProUnlockedLocal(true);
    vi.stubGlobal('navigator', { onLine: false });
    expect((await syncMobileProEntitlement(opts)).isUnlocked).toBe(true);
    expect((await restoreMobilePro(opts)).failed).toBe(true);
    expect(resolveEntitlementState(opts).isUnlocked).toBe(true);
    vi.stubGlobal('navigator', { onLine: true });
    expect((await syncMobileProEntitlement(opts)).isUnlocked).toBe(false);
  });
  it('rechecks a store update that arrived during checkout', async () => {
    const transaction = deferred<{ unlocked: boolean }>();
    const check = vi.fn(async () => false);
    setup({ purchasePro: () => transaction.promise, checkEntitlement: check });
    const first = purchaseMobilePro(opts);
    await syncMobileProEntitlement(opts, true);
    expect(check).not.toHaveBeenCalled();
    transaction.resolve({ unlocked: true });
    await first;
    await vi.waitFor(() => expect(billingSnapshot().state?.isUnlocked).toBe(false));
    expect(check).toHaveBeenCalledTimes(1);
  });
});
