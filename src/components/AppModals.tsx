import { t } from '../i18n';
import { useEffect, useState } from 'react';
import { Sparkles, X } from 'lucide-react';
import {
  billingSnapshot,
  dismissDeclinedRequest,
  fetchMobileProProduct,
  syncMobileProEntitlement,
  purchaseMobilePro,
  restoreMobilePro,
  type ProEntitlementState,
  type ProProductInfo,
} from '../platform/pro';

export function LicenseModal({ onClose }: { onClose: () => void }) {
  return (
    <div
      role="dialog"
      aria-label={t("오픈소스 라이선스 고지", "Open source licenses")}
      className="fixed inset-0 z-50 bg-black/35 flex items-center justify-center p-4"
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-lg rounded-lg border border-[var(--border)] bg-[var(--surface)] shadow-xl p-5 space-y-3"
      >
        <div className="flex items-center justify-between">
          <h2 className="text-sm font-semibold">{t("오픈소스 라이선스 고지", "Open source licenses")}</h2>
          <button
            type="button"
            onClick={onClose}
            className="toolbar-icon-btn"
            aria-label={t("닫기", "Close")}
          >
            <X className="w-4 h-4" />
          </button>
        </div>
        <p className="text-xs text-[var(--text-secondary)] leading-relaxed">
          {t("OpenDocs는 허용적 오픈소스 라이선스(MIT, Apache-2.0, ISC, Zlib) 패키지들로 구성되어\n          있으며 강한 카피레프트(GPL/AGPL) 의존성을 포함하지 않습니다. 전체 목록은 저장소 루트의", "OpenDocs uses libraries under MIT, Apache-2.0, ISC and Zlib licenses. See the full list in")}{' '}
          <code className="font-mono">THIRD-PARTY-LICENSES.md</code>{t("에서 확인할 수 있습니다.", " in the project repository.")}
        </p>
        <ul className="text-xs text-[var(--text-primary)] space-y-1 font-mono bg-[var(--surface-muted)] p-3 rounded-md border border-[var(--border)] max-h-56 overflow-y-auto">
          <li>React, TipTap, CodeMirror 6, marked — MIT</li>
          <li>{t("@rhwp/core — MIT (HWP/HWPX 원본 양식)", "@rhwp/core — MIT (HWP/HWPX layout)")}</li>
          <li>{t("@silurus/ooxml — MIT (DOCX/XLSX/PPTX 원본 양식)", "@silurus/ooxml — MIT (DOCX/XLSX/PPTX layout)")}</li>
          <li>docx, exceljs, pptxgenjs, pdf-lib, @pdf-lib/fontkit — MIT</li>
          <li>pdfjs-dist, cfb — Apache-2.0</li>
          <li>jszip — MIT (dual MIT / GPL-3.0)</li>
          <li>pako — MIT / Zlib</li>
          <li>lucide-react — ISC</li>
          <li>Tauri v2 & plugins — MIT / Apache-2.0</li>
        </ul>
      </div>
    </div>
  );
}

interface ProModalProps {
  entitlement: ProEntitlementState;
  billing: ReturnType<typeof billingSnapshot>;
  onNotify: (type: 'ok' | 'error', message: string) => void;
  onClose: () => void;
}

export function ProModal({ entitlement, billing, onNotify, onClose }: ProModalProps) {
  const [product, setProduct] = useState<ProProductInfo | null>(null);
  const [attempt, setAttempt] = useState(0);
  const [checking, setChecking] = useState(false);
  const [error, setError] = useState('');
  const active = entitlement.isUnlocked;
  const busy = Boolean(billing.busy) || checking;
  useEffect(() => {
    if (active || billing.pending) return;
    let cancelled = false;
    const timer = setTimeout(() => {
      if (!cancelled) setProduct({ available: false });
    }, 15000);
    void fetchMobileProProduct().then((info) => {
      clearTimeout(timer);
      if (!cancelled) setProduct(info);
    });
    return () => { cancelled = true; clearTimeout(timer); };
  }, [attempt, active, billing.pending]);

  const perform = async (kind: 'purchase' | 'restore') => {
    setError('');
    const result = kind === 'purchase' ? await purchaseMobilePro() : await restoreMobilePro();
    if (result.pending || result.cancelled) return;
    if (result.failed) {
      setError(kind === 'purchase'
        ? t('결제가 완료되지 않았습니다. 스토어 연결을 확인해 주세요.', 'Purchase did not complete. Check your store connection.')
        : t('구매 내역을 확인하지 못했습니다. 연결 후 다시 시도해 주세요.', 'Could not verify purchases. Reconnect and try again.'));
    } else if (!result.state.isUnlocked) {
      setError(t('복원할 구매 내역이 없습니다.', 'No previous purchase found.'));
    } else {
      onNotify('ok', kind === 'purchase'
        ? t('OpenDocs Pro가 활성화되었습니다.', 'OpenDocs Pro is active.')
        : t('OpenDocs Pro를 복원했습니다.', 'OpenDocs Pro restored.'));
    }
  };
  const price = product?.displayPrice;
  const button = active ? t('Pro 활성화됨', 'Pro active')
    : billing.busy === 'purchase' ? t('결제 확인 중…', 'Confirming…')
    : !product ? t('가격 확인 중…', 'Loading price…')
    : t('Pro 잠금 해제', 'Unlock Pro') + (price ? ' (' + price + ')' : '');
  return (
    <div role="dialog" aria-modal="true" data-testid="mobile-pro-modal" aria-label="OpenDocs Pro"
      className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4" onClick={onClose}>
      <div onClick={e => e.stopPropagation()}
        className="w-full max-w-sm max-h-full overflow-y-auto rounded-lg border border-[var(--border)] bg-[var(--surface)] shadow-xl p-5 space-y-4">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-2">
            <Sparkles className="w-4 h-4 text-[var(--accent)]" aria-hidden="true" />
            <h2 className="text-base font-semibold">{t('OpenDocs Pro · 1회 구매', 'OpenDocs Pro · One-time purchase')}</h2>
          </div>
          <button type="button" onClick={onClose} className="toolbar-icon-btn min-h-11 min-w-11" aria-label={t('닫기', 'Close')}>
            <X className="w-4 h-4" />
          </button>
        </div>
        <p className="text-sm text-[var(--text-secondary)] leading-relaxed">
          {t('한 번 구매하면 문서를 다른 형식으로 변환하고 PDF에 서명이나 도장을 넣거나 원하는 페이지만 추출할 수 있습니다.',
            'Convert documents, sign or stamp PDFs, and extract selected pages. Pay once, with no subscription.')}
        </p>
        {billing.pending && !active ? (
          <div role="status" className="text-sm">
            <p>{t('결제 승인 대기 중입니다. 승인되면 Pro가 자동으로 활성화됩니다.', 'Awaiting approval. Pro will activate once approved.')}</p>
            <button type="button" className="min-h-11 text-[var(--accent)]" disabled={busy}
              onClick={async () => {
                setChecking(true);
                try { await syncMobileProEntitlement(); } finally { setChecking(false); }
              }}>{t('승인 상태 확인', 'Check approval')}</button>
            <button type="button" disabled={busy} className="block min-h-11 text-xs underline" onClick={dismissDeclinedRequest}>
              {t('요청이 거절되었거나 취소되었습니다', 'My request was declined or cancelled')}
            </button>
          </div>
        ) : !active && product && (!product.available || !price) && (
          <div role="status" className="text-sm text-[var(--text-secondary)]">
            <p>{t('스토어에서 가격을 불러오지 못했습니다.', 'The store price is unavailable.')}</p>
            <button type="button" disabled={busy} className="min-h-11 font-medium text-[var(--accent)]"
              onClick={() => { setProduct(null); setAttempt(value => value + 1); }}>
              {t('가격 다시 확인', 'Retry price')}
            </button>
          </div>
        )}
        {error && <p className="text-sm" role="alert">{error}</p>}
        <div className="flex flex-wrap items-center justify-end gap-2">
          <button type="button" disabled={busy} onClick={() => void perform('restore')} className="toolbar-btn min-h-11 disabled:opacity-50">
            {billing.busy === 'restore' ? t('복원 중…', 'Restoring…') : t('구매 복원', 'Restore purchases')}
          </button>
          {(!billing.pending || active) && <button type="button"
            disabled={busy || active || !product?.available || !price} onClick={() => void perform('purchase')}
            className="min-h-11 px-3 py-2 rounded-md text-sm font-medium bg-[var(--accent)] text-white disabled:opacity-50">
            {button}
          </button>}
        </div>
      </div>
    </div>
  );
}
