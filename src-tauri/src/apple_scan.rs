use serde_json::Value;

#[cfg(any(target_os = "macos", target_os = "ios"))]
fn call(action: String, key: String, payload: String) -> Result<Value, String> {
    use std::ffi::{c_char, CStr, CString};
    extern "C" {
        fn opendocs_scan(
            action: *const c_char,
            key: *const c_char,
            payload: *const c_char,
        ) -> *mut c_char;
        fn opendocs_scan_free(ptr: *mut c_char);
    }
    let input = |s| CString::new(s).map_err(|_| "invalid");
    let (action, key, payload) = (input(action)?, input(key)?, input(payload)?);
    // Swift borrows all three inputs synchronously and returns a strdup buffer.
    unsafe {
        let ptr = opendocs_scan(action.as_ptr(), key.as_ptr(), payload.as_ptr());
        if ptr.is_null() {
            return Err("unavailable".into());
        }
        let reply = serde_json::from_slice::<Value>(CStr::from_ptr(ptr).to_bytes());
        opendocs_scan_free(ptr);
        let mut reply = reply.map_err(|_| "unavailable")?;
        if let Some(code) = reply["error"].as_str() {
            return Err(code.into());
        }
        Ok(reply["value"].take())
    }
}

#[tauri::command]
pub async fn apple_scan(action: String, key: String, payload: String) -> Result<Value, String> {
    if action.len() > 12 || key.len() > 160 || payload.len() > 16 * 1024 * 1024 {
        return Err("limit".into());
    }
    #[cfg(any(target_os = "macos", target_os = "ios"))]
    return tauri::async_runtime::spawn_blocking(move || call(action, key, payload))
        .await
        .map_err(|_| "unavailable")?;
    #[cfg(not(any(target_os = "macos", target_os = "ios")))]
    Err("unavailable".into())
}

// Refuse every existing destination, including aliases and hard links to the input.
#[tauri::command]
pub async fn save_scan_copy(path: String, bytes: Vec<u8>) -> Result<(), String> {
    #[cfg(target_os = "macos")]
    return tauri::async_runtime::spawn_blocking(move || {
        use std::io::Write;
        let path = std::path::Path::new(&path);
        if !path.to_string_lossy().to_lowercase().ends_with(".pdf") || !bytes.starts_with(b"%PDF") {
            return Err("invalid".to_string());
        }
        let mut tmp = tempfile::NamedTempFile::new_in(path.parent().ok_or("invalid")?)
            .map_err(|_| "write")?;
        tmp.write_all(&bytes)
            .and_then(|_| tmp.as_file().sync_all())
            .map_err(|_| "write")?;
        tmp.persist_noclobber(path).map_err(|_| "destination")?;
        Ok(())
    })
    .await
    .map_err(|_| "write")?;
    #[cfg(not(target_os = "macos"))]
    {
        let _ = (path, bytes);
        Err("unavailable".into())
    }
}
