export type AppPlatform = 'web' | 'desktop' | 'ios' | 'android';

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
  purchasePro(): Promise<{ unlocked: boolean; cancelled?: boolean; message?: string }>;
  restorePurchases(): Promise<{ unlocked: boolean; message?: string }>;
}

const MOBILE_PRO_STORAGE_KEY = 'opendocs:mobile-pro-unlocked';
let billingAdapter: MobileBillingAdapter | null = null;

export function detectAppPlatform(env?: { userAgent?: string; tauri?: boolean }): AppPlatform {
  const isTauri =
    env?.tauri ?? (typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window);
  if (!isTauri) return 'web';

  const ua = (
    env?.userAgent ?? (typeof navigator !== 'undefined' ? navigator.userAgent : '')
  ).toLowerCase();
  if (/android/.test(ua)) return 'android';
  if (/(iphone|ipad|ipod)/.test(ua)) return 'ios';
  return 'desktop';
}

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
  billingAdapter = adapter;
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

export async function syncMobileProEntitlement(options?: {
  editionFlag?: string;
  platform?: AppPlatform;
}): Promise<ProEntitlementState> {
  const current = resolveEntitlementState(options);
  if (current.edition === 'open-source' || !billingAdapter) return current;
  try {
    const unlocked = await billingAdapter.checkEntitlement();
    setMobileProUnlockedLocal(unlocked);
    return resolveEntitlementState({ ...options, localUnlocked: unlocked });
  } catch {
    return current;
  }
}

export async function purchaseMobilePro(options?: {
  editionFlag?: string;
  platform?: AppPlatform;
}): Promise<{ state: ProEntitlementState; cancelled?: boolean; message?: string }> {
  const current = resolveEntitlementState(options);
  if (current.edition === 'open-source') {
    return { state: current, message: '오픈소스 데스크톱/웹 빌드는 모든 기능이 기본 포함됩니다.' };
  }
  if (!billingAdapter) {
    return {
      state: current,
      message: '모바일 스토어 결제 어댑터(StoreKit 2 / Google Play Billing)가 아직 연결되지 않았습니다.',
    };
  }
  const result = await billingAdapter.purchasePro();
  if (result.unlocked) {
    setMobileProUnlockedLocal(true);
  }
  return {
    state: resolveEntitlementState({ ...options, localUnlocked: result.unlocked || current.isUnlocked }),
    cancelled: result.cancelled,
    message: result.message,
  };
}

export async function restoreMobilePro(options?: {
  editionFlag?: string;
  platform?: AppPlatform;
}): Promise<{ state: ProEntitlementState; message?: string; failed?: boolean }> {
  const current = resolveEntitlementState(options);
  if (current.edition === 'open-source') {
    return { state: current };
  }
  if (!billingAdapter) {
    return {
      state: current,
      failed: true,
      message: '복원할 스토어 결제 어댑터(StoreKit 2 / Google Play Billing)가 연결되지 않았습니다.',
    };
  }
  let result;
  try {
    result = await billingAdapter.restorePurchases();
  } catch {
    return { state: current, failed: true, message: '구매 내역을 확인하지 못했습니다. 연결을 확인한 뒤 다시 시도해 주세요.' };
  }
  setMobileProUnlockedLocal(result.unlocked);
  return {
    state: resolveEntitlementState({ ...options, localUnlocked: result.unlocked }),
    message: result.message,
  };
}
