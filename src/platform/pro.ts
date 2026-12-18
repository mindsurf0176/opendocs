import { detectAppPlatform, type AppPlatform } from './runtime';
export { detectAppPlatform, type AppPlatform };

export type ProFeatureId =
  | 'cross_format_convert'
  | 'pdf_signature_and_extract'
  | 'lossless_batch_tools';

export interface ProEntitlementState {
  platform: AppPlatform;
  edition: 'open-source' | 'mobile-free' | 'mobile-pro';
  isUnlocked: boolean;
  adsEnabled: false;
  provider: 'open-source' | 'storekit2' | 'google-play-billing';
}

export interface ProProductInfo {
  available: boolean;
  displayPrice?: string;
  title?: string;
  message?: string;
}

export interface MobileBillingAdapter {
  getProductInfo?: () => Promise<ProProductInfo>;
  checkEntitlement(): Promise<boolean>;
  purchasePro(): Promise<{ unlocked: boolean; pending?: boolean; cancelled?: boolean; message?: string }>;
  restorePurchases(): Promise<{ unlocked: boolean; message?: string }>;
}

const MOBILE_PRO_STORAGE_KEY = 'opendocs:mobile-pro-unlocked';
let billingAdapter: MobileBillingAdapter | null = null;

function readLocalProUnlocked(): boolean {
  try {
    if (typeof localStorage === 'undefined') return false;
    return localStorage.getItem(MOBILE_PRO_STORAGE_KEY) === 'true';
  } catch {
    return false;
  }
}

export function setMobileProUnlockedLocal(unlocked: boolean): void {
  try {
    if (typeof localStorage === 'undefined') return;
    if (unlocked) {
      localStorage.setItem(MOBILE_PRO_STORAGE_KEY, 'true');
    } else {
      localStorage.removeItem(MOBILE_PRO_STORAGE_KEY);
    }
  } catch {
    // Ignore storage access failures
  }
}

export function resolveEntitlementState(options?: {
  editionFlag?: string;
  platform?: AppPlatform;
  localUnlocked?: boolean;
}): ProEntitlementState {
  const editionFlag =
    options?.editionFlag ??
    (typeof import.meta !== 'undefined' ? import.meta.env?.VITE_OPENDOCS_EDITION : undefined);
  const platform = options?.platform ?? detectAppPlatform();

  // Desktop, web, CLI, and non-store open-source builds are always permanently unlocked with zero ads.
  if (editionFlag !== 'mobile-store' || (platform !== 'ios' && platform !== 'android')) {
    return {
      platform,
      edition: 'open-source',
      isUnlocked: true,
      adsEnabled: false,
      provider: 'open-source',
    };
  }

  const unlocked = options?.localUnlocked ?? readLocalProUnlocked();
  return {
    platform,
    edition: unlocked ? 'mobile-pro' : 'mobile-free',
    isUnlocked: unlocked,
    adsEnabled: false,
    provider: platform === 'ios' ? 'storekit2' : 'google-play-billing',
  };
}

export function isProFeatureAllowed(
  state: ProEntitlementState,
  _feature?: ProFeatureId,
): boolean {
  return state.edition === 'open-source' || state.isUnlocked;
}

export function registerMobileBillingAdapter(adapter: MobileBillingAdapter | null): void {
  revision++;
  billingAdapter = adapter;
  refreshRequested = false;
  updateBilling({ busy: null, pending: readPending(), state: undefined });
}

export async function fetchMobileProProduct(options?: {
  editionFlag?: string;
  platform?: AppPlatform;
}): Promise<ProProductInfo> {
  const current = resolveEntitlementState(options);
  if (current.edition === 'open-source' || !billingAdapter?.getProductInfo) {
    return { available: false };
  }
  try {
    return await billingAdapter.getProductInfo();
  } catch {
    return { available: false };
  }
}

type StoreOptions = { editionFlag?: string; platform?: AppPlatform };
type Action = 'purchase' | 'restore';
interface BillingSnapshot {
  state?: ProEntitlementState;
  busy: Action | null;
  pending: boolean;
}
export interface BillingResult {
  state: ProEntitlementState;
  cancelled?: boolean;
  pending?: boolean;
  message?: string;
  failed?: boolean;
}

const pendingKey = 'opendocs:mobile-pro-awaiting-approval';
function readPending(): boolean {
  try { return localStorage.getItem(pendingKey) === 'true'; } catch { return false; }
}
const listeners = new Set<() => void>();
let snapshot: BillingSnapshot = { busy: null, pending: readPending() };
let revision = 0;
let refreshRequested = false;

export const billingSnapshot = () => snapshot;
export function subscribeBilling(listener: () => void) {
  listeners.add(listener);
  return () => { listeners.delete(listener); };
}

function updateBilling(change: Partial<BillingSnapshot>) {
  snapshot = { ...snapshot, ...change };
  if (change.pending !== undefined) {
    try {
      if (change.pending) localStorage.setItem(pendingKey, 'true');
      else localStorage.removeItem(pendingKey);
    } catch { /* The in-memory lock still covers closing and reopening the sheet. */ }
  }
  for (const notify of listeners) notify();
}

function currentState(options?: StoreOptions) {
  const fallback = resolveEntitlementState(options);
  if (fallback.edition === 'open-source') return fallback;
  return snapshot.state?.platform === fallback.platform ? snapshot.state : fallback;
}

function commit(unlocked: boolean, options?: StoreOptions) {
  setMobileProUnlockedLocal(unlocked);
  const state = resolveEntitlementState({ ...options, localUnlocked: unlocked });
  updateBilling({ state, ...(unlocked ? { pending: false } : {}) });
  return state;
}

// A check started before a purchase/restore may finish much later. Only the
// latest observation may publish state or write the persistent offline cache.
export async function syncMobileProEntitlement(options?: StoreOptions, storeEvent = false): Promise<ProEntitlementState> {
  const current = currentState(options);
  if (current.edition === 'open-source' || !billingAdapter) return current;
  if (snapshot.busy) {
    if (storeEvent) refreshRequested = true;
    return current;
  }
  const ticket = ++revision;
  try {
    const unlocked = await billingAdapter.checkEntitlement();
    if (ticket !== revision || typeof unlocked !== 'boolean') return currentState(options);
    if (!unlocked && globalThis.navigator?.onLine === false && !storeEvent) return currentState(options);
    return commit(unlocked, options);
  } catch {
    return currentState(options);
  }
}

async function performAction(action: Action, options?: StoreOptions): Promise<BillingResult> {
  const current = currentState(options);
  if (current.edition === 'open-source') return { state: current };
  if (!billingAdapter) return { state: current, failed: true };
  if (snapshot.busy || (action === 'purchase' && (snapshot.pending || current.isUnlocked))) {
    return { state: current, pending: snapshot.pending, cancelled: true };
  }
  const ticket = ++revision;
  updateBilling({ busy: action });
  try {
    const result: { unlocked: boolean; message?: string; cancelled?: boolean; pending?: boolean } =
      action === 'purchase' ? await billingAdapter.purchasePro() : await billingAdapter.restorePurchases();
    if (ticket !== revision) return { state: currentState(options), cancelled: true };
    if (result.pending) {
      updateBilling({ pending: true });
      return { ...result, state: current };
    }
    if (result.cancelled) return { state: current, cancelled: true };
    if (typeof result.unlocked !== 'boolean' ||
        (!result.unlocked && (action === 'purchase' || globalThis.navigator?.onLine === false))) {
      return { state: current, failed: true, message: result.message };
    }
    return { state: commit(result.unlocked, options), message: result.message };
  } catch {
    return { state: currentState(options), failed: true };
  } finally {
    if (ticket === revision) {
      updateBilling({ busy: null });
      if (refreshRequested) {
        refreshRequested = false;
        void syncMobileProEntitlement(options, true);
      }
    }
  }
}

export function purchaseMobilePro(options?: StoreOptions) {
  return performAction('purchase', options);
}

export function restoreMobilePro(options?: StoreOptions) {
  return performAction('restore', options);
}

// StoreKit sends no transaction when a guardian declines Ask to Buy.
// The user can explicitly dismiss that pending request without buying again.
export function dismissDeclinedRequest() {
  if (snapshot.pending && !snapshot.busy) updateBilling({ pending: false });
}
