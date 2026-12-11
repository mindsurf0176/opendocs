import { isTauriRuntime } from './fileSystem';
import {
  registerMobileBillingAdapter,
  resolveEntitlementState,
  type AppPlatform,
  type MobileBillingAdapter,
  type ProProductInfo,
} from './pro';

export const OPENDOCS_PRO_PRODUCT_ID = 'app.opendocs.editor.pro.lifetime';

const UNCONNECTED_PLUGIN_MESSAGE =
  '네이티브 모바일 스토어 결제 플러그인(StoreKit 2 / Google Play Billing)이 아직 연결되지 않았습니다.';

interface AndroidPlayBillingGlobal {
  getProductInfo(callbackId: string, productId: string): void;
  checkEntitlement(callbackId: string, productId: string): void;
  purchasePro(callbackId: string, productId: string): void;
  restorePurchases(callbackId: string, productId: string): void;
}

declare global {
  interface Window {
    OpenDocsAndroidBilling?: AndroidPlayBillingGlobal;
    __OPENDOCS_ANDROID_BILLING_RESOLVE__?: (callbackId: string, jsonPayload: string) => void;
  }
}

let androidCallbackSeq = 0;
const androidPending = new Map<string, (payload: Record<string, unknown>) => void>();

function ensureAndroidCallbackDispatcher(): void {
  if (typeof window === 'undefined') return;
  if (!window.__OPENDOCS_ANDROID_BILLING_RESOLVE__) {
    window.__OPENDOCS_ANDROID_BILLING_RESOLVE__ = (callbackId: string, jsonPayload: string) => {
      const resolve = androidPending.get(callbackId);
      if (!resolve) return;
      androidPending.delete(callbackId);
      try {
        resolve(JSON.parse(jsonPayload) as Record<string, unknown>);
      } catch {
        resolve({});
      }
    };
  }
}

function callAndroidBilling<T extends Record<string, unknown>>(
  method: keyof AndroidPlayBillingGlobal,
  productId: string,
): Promise<T> | null {
  if (typeof window === 'undefined' || !window.OpenDocsAndroidBilling) return null;
  ensureAndroidCallbackDispatcher();
  const bridge = window.OpenDocsAndroidBilling;
  return new Promise<T>((resolve) => {
    const callbackId = `pb_${++androidCallbackSeq}`;
    const timer = setTimeout(() => {
      if (androidPending.delete(callbackId)) {
        resolve({} as T);
      }
    }, 30000);
    androidPending.set(callbackId, (payload) => {
      clearTimeout(timer);
      resolve(payload as T);
    });
    bridge[method](callbackId, productId);
  });
}

/**
 * Creates a Tauri command-backed billing adapter for iOS (StoreKit 2) and Android
 * (Google Play Billing) mobile-store builds. Gracefully degrades when running outside
 * a native store shell or before native billing commands are registered.
 */
export function createTauriMobileBillingAdapter(): MobileBillingAdapter {
  const invokeSafe = async <T>(command: string, payload?: Record<string, unknown>): Promise<T> => {
    const { invoke } = await import('@tauri-apps/api/core');
    return invoke<T>(command, payload);
  };

  return {
    async getProductInfo(): Promise<ProProductInfo> {
      const androidCall = callAndroidBilling<ProProductInfo & Record<string, unknown>>(
        'getProductInfo',
        OPENDOCS_PRO_PRODUCT_ID,
      );
      if (androidCall) return androidCall;
      if (!isTauriRuntime()) {
        return { available: false, message: UNCONNECTED_PLUGIN_MESSAGE };
      }
      try {
        return await invokeSafe<ProProductInfo>('mobile_billing_product', {
          productId: OPENDOCS_PRO_PRODUCT_ID,
        });
      } catch {
        return { available: false, message: UNCONNECTED_PLUGIN_MESSAGE };
      }
    },

    async checkEntitlement(): Promise<boolean> {
      const androidCall = callAndroidBilling<{ unlocked?: boolean }>('checkEntitlement', OPENDOCS_PRO_PRODUCT_ID);
      if (androidCall) {
        const res = await androidCall;
        return Boolean(res?.unlocked);
      }
      if (!isTauriRuntime()) return false;
      try {
        const res = await invokeSafe<{ unlocked?: boolean }>('mobile_billing_check', {
          productId: OPENDOCS_PRO_PRODUCT_ID,
        });
        return Boolean(res?.unlocked);
      } catch {
        return false;
      }
    },

    async purchasePro(): Promise<{ unlocked: boolean; cancelled?: boolean; message?: string }> {
      const androidCall = callAndroidBilling<{
        unlocked?: boolean;
        cancelled?: boolean;
        message?: string;
      }>('purchasePro', OPENDOCS_PRO_PRODUCT_ID);
      if (androidCall) {
        const res = await androidCall;
        return {
          unlocked: Boolean(res?.unlocked),
          cancelled: res?.cancelled,
          message: res?.message,
        };
      }
      if (!isTauriRuntime()) {
        return { unlocked: false, message: UNCONNECTED_PLUGIN_MESSAGE };
      }
      try {
        const res = await invokeSafe<{
          unlocked?: boolean;
          cancelled?: boolean;
          message?: string;
        }>('mobile_billing_purchase', { productId: OPENDOCS_PRO_PRODUCT_ID });
        return {
          unlocked: Boolean(res?.unlocked),
          cancelled: res?.cancelled,
          message: res?.message,
        };
      } catch {
        return { unlocked: false, message: UNCONNECTED_PLUGIN_MESSAGE };
      }
    },

    async restorePurchases(): Promise<{ unlocked: boolean; message?: string }> {
      const androidCall = callAndroidBilling<{ unlocked?: boolean; message?: string }>(
        'restorePurchases',
        OPENDOCS_PRO_PRODUCT_ID,
      );
      if (androidCall) {
        const res = await androidCall;
        return {
          unlocked: Boolean(res?.unlocked),
          message: res?.message,
        };
      }
      if (!isTauriRuntime()) {
        return { unlocked: false, message: UNCONNECTED_PLUGIN_MESSAGE };
      }
      try {
        const res = await invokeSafe<{ unlocked?: boolean; message?: string }>(
          'mobile_billing_restore',
          { productId: OPENDOCS_PRO_PRODUCT_ID },
        );
        return {
          unlocked: Boolean(res?.unlocked),
          message: res?.message,
        };
      } catch {
        return { unlocked: false, message: UNCONNECTED_PLUGIN_MESSAGE };
      }
    },
  };
}

/**
 * Registers the native mobile billing bridge only on mobile-store builds.
 * Open-source desktop/web builds leave billing adapters detached permanently.
 */
export function initMobileBillingBridge(options?: {
  editionFlag?: string;
  platform?: AppPlatform;
}): boolean {
  const state = resolveEntitlementState(options);
  if (state.edition === 'open-source') return false;
  registerMobileBillingAdapter(createTauriMobileBillingAdapter());
  return true;
}
