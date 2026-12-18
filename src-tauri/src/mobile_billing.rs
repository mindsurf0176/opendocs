use serde::Serialize;

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct BillingProductResponse {
    pub available: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub display_price: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub message: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct BillingCheckResponse {
    pub unlocked: bool,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct BillingActionResponse {
    pub unlocked: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cancelled: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pending: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub message: Option<String>,
}

#[cfg(any(target_os = "ios", target_os = "macos"))]
mod apple {
    use std::ffi::{c_char, c_void, CStr, CString};
    use tokio::sync::oneshot;

    type BillingCallback = unsafe extern "C" fn(*mut c_void, *const c_char);

    extern "C" {
        fn opendocs_storekit_product(
            product_id: *const c_char,
            ctx: *mut c_void,
            callback: BillingCallback,
        );
        fn opendocs_storekit_check(
            product_id: *const c_char,
            ctx: *mut c_void,
            callback: BillingCallback,
        );
        fn opendocs_storekit_purchase(
            product_id: *const c_char,
            ctx: *mut c_void,
            callback: BillingCallback,
        );
        fn opendocs_storekit_restore(
            product_id: *const c_char,
            ctx: *mut c_void,
            callback: BillingCallback,
        );
    }

    unsafe extern "C" fn on_storekit_result(ctx: *mut c_void, json_ptr: *const c_char) {
        if ctx.is_null() {
            return;
        }
        let sender = unsafe { Box::from_raw(ctx as *mut oneshot::Sender<String>) };
        let text = if json_ptr.is_null() {
            "{}".to_string()
        } else {
            unsafe { CStr::from_ptr(json_ptr) }
                .to_string_lossy()
                .into_owned()
        };
        let _ = sender.send(text);
    }

    pub async fn call(
        func: unsafe extern "C" fn(*const c_char, *mut c_void, BillingCallback),
        product_id: &str,
    ) -> Result<serde_json::Value, String> {
        let c_product = CString::new(product_id).map_err(|e| e.to_string())?;
        let (tx, rx) = oneshot::channel::<String>();
        let ctx = Box::into_raw(Box::new(tx)) as *mut c_void;
        unsafe {
            func(c_product.as_ptr(), ctx, on_storekit_result);
        }
        let raw = rx
            .await
            .map_err(|_| "StoreKit 응답 채널이 예기치 않게 닫혔습니다.".to_string())?;
        serde_json::from_str(&raw).map_err(|e| format!("StoreKit 응답 파싱 실패: {e}"))
    }

    pub async fn product(product_id: &str) -> Result<serde_json::Value, String> {
        call(opendocs_storekit_product, product_id).await
    }

    pub async fn check(product_id: &str) -> Result<serde_json::Value, String> {
        call(opendocs_storekit_check, product_id).await
    }

    pub async fn purchase(product_id: &str) -> Result<serde_json::Value, String> {
        call(opendocs_storekit_purchase, product_id).await
    }

    pub async fn restore(product_id: &str) -> Result<serde_json::Value, String> {
        call(opendocs_storekit_restore, product_id).await
    }
}

#[tauri::command]
pub async fn mobile_billing_product(product_id: String) -> Result<BillingProductResponse, String> {
    #[cfg(any(target_os = "ios", target_os = "macos"))]
    {
        let v = apple::product(&product_id).await?;
        Ok(BillingProductResponse {
            available: v
                .get("available")
                .and_then(|b| b.as_bool())
                .unwrap_or(false),
            display_price: v
                .get("displayPrice")
                .and_then(|s| s.as_str())
                .map(ToOwned::to_owned),
            title: v
                .get("title")
                .and_then(|s| s.as_str())
                .map(ToOwned::to_owned),
            message: v
                .get("message")
                .and_then(|s| s.as_str())
                .map(ToOwned::to_owned),
        })
    }
    #[cfg(not(any(target_os = "ios", target_os = "macos")))]
    {
        let _ = product_id;
        Ok(BillingProductResponse {
            available: false,
            display_price: None,
            title: None,
            message: Some(
                "현재 플랫폼의 네이티브 스토어 결제 플러그인이 아직 연결되지 않았습니다."
                    .to_string(),
            ),
        })
    }
}

#[tauri::command]
pub async fn mobile_billing_check(product_id: String) -> Result<BillingCheckResponse, String> {
    #[cfg(any(target_os = "ios", target_os = "macos"))]
    {
        let v = apple::check(&product_id).await?;
        Ok(BillingCheckResponse {
            unlocked: v
                .get("unlocked")
                .and_then(|b| b.as_bool())
                .ok_or("구매 상태 확인 실패")?,
        })
    }
    #[cfg(not(any(target_os = "ios", target_os = "macos")))]
    {
        let _ = product_id;
        Ok(BillingCheckResponse { unlocked: false })
    }
}

#[tauri::command]
pub async fn mobile_billing_purchase(product_id: String) -> Result<BillingActionResponse, String> {
    #[cfg(any(target_os = "ios", target_os = "macos"))]
    {
        let v = apple::purchase(&product_id).await?;
        Ok(BillingActionResponse {
            unlocked: v.get("unlocked").and_then(|b| b.as_bool()).unwrap_or(false),
            pending: v.get("pending").and_then(|b| b.as_bool()),
            cancelled: v.get("cancelled").and_then(|b| b.as_bool()),
            message: v
                .get("message")
                .and_then(|s| s.as_str())
                .map(ToOwned::to_owned),
        })
    }
    #[cfg(not(any(target_os = "ios", target_os = "macos")))]
    {
        let _ = product_id;
        Ok(BillingActionResponse {
            unlocked: false,
            cancelled: None,
            pending: None,
            message: Some(
                "현재 플랫폼의 네이티브 스토어 결제 플러그인이 아직 연결되지 않았습니다."
                    .to_string(),
            ),
        })
    }
}

#[tauri::command]
pub async fn mobile_billing_restore(product_id: String) -> Result<BillingActionResponse, String> {
    #[cfg(any(target_os = "ios", target_os = "macos"))]
    {
        let v = apple::restore(&product_id).await?;
        Ok(BillingActionResponse {
            unlocked: v
                .get("unlocked")
                .and_then(|b| b.as_bool())
                .ok_or("구매 내역 확인 실패")?,
            cancelled: None,
            pending: None,
            message: v
                .get("message")
                .and_then(|s| s.as_str())
                .map(ToOwned::to_owned),
        })
    }
    #[cfg(not(any(target_os = "ios", target_os = "macos")))]
    {
        let _ = product_id;
        Ok(BillingActionResponse {
            unlocked: false,
            cancelled: None,
            pending: None,
            message: Some(
                "현재 플랫폼의 네이티브 스토어 결제 플러그인이 아직 연결되지 않았습니다."
                    .to_string(),
            ),
        })
    }
}

#[cfg(target_os = "ios")]
pub fn observe_storekit(handle: tauri::AppHandle) {
    use std::sync::OnceLock;
    use tauri::Emitter;
    static HANDLE: OnceLock<tauri::AppHandle> = OnceLock::new();
    unsafe extern "C" {
        fn opendocs_storekit_observe(callback: extern "C" fn());
    }
    extern "C" fn changed() {
        if let Some(app) = HANDLE.get() {
            let _ = app.emit("opendocs://store-changed", ());
        }
    }
    if HANDLE.set(handle).is_ok() {
        // The callback has static lifetime and carries no borrowed context.
        unsafe { opendocs_storekit_observe(changed) };
    }
}
