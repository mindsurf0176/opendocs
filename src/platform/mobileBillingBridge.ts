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
