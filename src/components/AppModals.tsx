import { useEffect, useState } from 'react';
import { Sparkles, X } from 'lucide-react';
import {
  fetchMobileProProduct,
  purchaseMobilePro,
  restoreMobilePro,
  type ProEntitlementState,
  type ProProductInfo,
} from '../platform/pro';

export function LicenseModal({ onClose }: { onClose: () => void }) {
  return (
    <div
      role="dialog"
      aria-label="오픈소스 라이선스 고지"
      className="fixed inset-0 z-50 bg-black/35 flex items-center justify-center p-4"
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-lg rounded-lg border border-[var(--border)] bg-[var(--surface)] shadow-xl p-5 space-y-3"
      >
        <div className="flex items-center justify-between">
          <h2 className="text-sm font-semibold">오픈소스 라이선스 고지</h2>
          <button
            type="button"
            onClick={onClose}
            className="toolbar-icon-btn"
            aria-label="닫기"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
        <p className="text-xs text-[var(--text-secondary)] leading-relaxed">
          OpenDocs는 허용적 오픈소스 라이선스(MIT, Apache-2.0, ISC, Zlib) 패키지들로 구성되어
          있으며 강한 카피레프트(GPL/AGPL) 의존성을 포함하지 않습니다. 전체 목록은 저장소 루트의{' '}
          <code className="font-mono">THIRD-PARTY-LICENSES.md</code>에서 확인할 수 있습니다.
        </p>
        <ul className="text-xs text-[var(--text-primary)] space-y-1 font-mono bg-[var(--surface-muted)] p-3 rounded-md border border-[var(--border)] max-h-56 overflow-y-auto">
          <li>React, TipTap, CodeMirror 6, marked — MIT</li>
          <li>@rhwp/core — MIT (HWP/HWPX 원본 양식)</li>
          <li>@silurus/ooxml — MIT (DOCX/XLSX/PPTX 원본 양식)</li>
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
  onUpdateEntitlement: (next: ProEntitlementState) => void;
  onNotify: (type: 'ok' | 'error', message: string) => void;
  onClose: () => void;
}

export function ProModal({
  entitlement,
  onUpdateEntitlement,
  onNotify,
  onClose,
}: ProModalProps) {
  const [product, setProduct] = useState<ProProductInfo | null>(null);
  const [pending, setPending] = useState(false);

  useEffect(() => {
    let cancelled = false;
    void fetchMobileProProduct().then((info) => {
      if (!cancelled) setProduct(info);
    });
    return () => {
      cancelled = true;
    };
  }, []);

  const priceSuffix = product?.available && product.displayPrice ? ` (${product.displayPrice})` : '';

  return (
    <div
      role="dialog"
      data-testid="mobile-pro-modal"
      aria-label="OpenDocs Pro 무광고 업그레이드"
      className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4"
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-sm rounded-lg border border-[var(--border)] bg-[var(--surface)] shadow-xl p-5 space-y-4"
      >
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-2">
            <Sparkles className="w-4 h-4 text-[var(--accent)]" />
            <h2 className="text-sm font-semibold">OpenDocs Pro (무광고 · 1회 구매)</h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="toolbar-icon-btn"
            aria-label="닫기"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
        <p className="text-xs text-[var(--text-secondary)] leading-relaxed">
          문서는 기기에서 편집합니다. Pro를 한 번 구매하면 다른 형식으로 변환하거나 PDF에 서명·도장을 넣고 원하는 페이지를 추출할 수 있습니다.
        </p>
        {product && !product.available && product.message && (
          <p className="text-[11px] text-[var(--text-secondary)] bg-[var(--surface-muted)] px-2.5 py-2 rounded border border-[var(--border)]">
            {product.message}
          </p>
        )}
        <div className="flex items-center justify-end gap-2">
          <button
            type="button"
            disabled={pending}
            onClick={async () => {
              setPending(true);
              try {
                const res = await restoreMobilePro();
                if (!res.failed) onUpdateEntitlement(res.state);
                if (res.message) onNotify(!res.failed && res.state.isUnlocked ? 'ok' : 'error', res.message);
              } finally {
                setPending(false);
              }
            }}
            className="toolbar-btn disabled:opacity-50"
          >
            구매 복원
          </button>
          <button
            type="button"
            disabled={pending || entitlement.isUnlocked}
            onClick={async () => {
              setPending(true);
              try {
                const res = await purchaseMobilePro();
                onUpdateEntitlement(res.state);
                if (res.message) onNotify(res.state.isUnlocked ? 'ok' : 'error', res.message);
                if (res.state.isUnlocked) onClose();
              } finally {
                setPending(false);
              }
            }}
            className="px-3 py-1.5 rounded-md text-xs font-medium bg-[var(--accent)] text-white disabled:opacity-50"
          >
            {entitlement.isUnlocked ? 'Pro 활성화됨' : `Pro 잠금 해제${priceSuffix}`}
          </button>
        </div>
      </div>
    </div>
  );
}
