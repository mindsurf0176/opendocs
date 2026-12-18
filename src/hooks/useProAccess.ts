import { useCallback, useEffect, useRef, useState, useSyncExternalStore } from 'react';
import { initMobileBillingBridge } from '../platform/mobileBillingBridge';
import {
  billingSnapshot, isProFeatureAllowed, resolveEntitlementState, subscribeBilling,
  syncMobileProEntitlement, type ProFeatureId,
} from '../platform/pro';
import type { OpenDocument } from '../types/document';

export function useProAccess(doc: OpenDocument | null) {
  const billing = useSyncExternalStore(subscribeBilling, billingSnapshot);
  const [initial] = useState(() => resolveEntitlementState());
  const entitlement = billing.state ?? initial;
  const [proModalOpen, setProModalOpen] = useState(false);
  const intent = useRef<{ doc: OpenDocument; run: () => void } | null>(null);

  const closePro = useCallback(() => {
    intent.current = null;
    setProModalOpen(false);
  }, []);
  const openPro = useCallback(() => {
    intent.current = null;
    setProModalOpen(true);
  }, []);
  const requestFeature = useCallback((feature: ProFeatureId, resume?: () => void) => {
    if (isProFeatureAllowed(billingSnapshot().state ?? initial, feature)) return true;
    intent.current = doc && resume ? { doc, run: resume } : null;
    setProModalOpen(true);
    return false;
  }, [doc, initial]);

  useEffect(() => {
    const job = intent.current;
    if (!job) return;
    // Do not replay an export on a different tab, revision, or dismissed sheet.
    if (doc !== job.doc || !proModalOpen) { closePro(); return; }
    if (entitlement.isUnlocked && !billing.busy) {
      closePro();
      job.run();
    }
  }, [doc, proModalOpen, entitlement.isUnlocked, billing.busy, closePro]);

  useEffect(() => {
    if (!initMobileBillingBridge()) return;
    let disposed = false;
    let unlisten: (() => void) | undefined;
    const refresh = () => {
      if (!disposed && document.visibilityState !== 'hidden') void syncMobileProEntitlement();
    };
    const nativeChanged = () => {
      if (!disposed) void syncMobileProEntitlement(undefined, true);
    };
    const events = ['online', 'focus', 'pageshow'];
    events.forEach(name => window.addEventListener(name, refresh));
    document.addEventListener('visibilitychange', refresh);
    if (initial.platform === 'ios') {
      void import('@tauri-apps/api/event').then(async ({ listen }) => {
        if (disposed) return;
        const off = await listen('opendocs://store-changed', nativeChanged);
        if (disposed) off();
        else unlisten = off;
      }).catch(() => { /* Foreground and manual refresh remain available. */ });
    }
    void syncMobileProEntitlement();
    return () => {
      disposed = true;
      unlisten?.();
      events.forEach(name => window.removeEventListener(name, refresh));
      document.removeEventListener('visibilitychange', refresh);
    };
  }, [initial.platform]);

  return { entitlement, billing, proModalOpen, openPro, closePro, requestFeature };
}
