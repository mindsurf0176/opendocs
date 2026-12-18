use serde::{Deserialize, Serialize};
use std::sync::Mutex;
use tauri::{AppHandle, State};
#[cfg(target_os = "macos")]
use tauri::Emitter;

#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ServiceAction {
    pub action: String,
    pub paths: Vec<String>,
}

#[derive(Default)]
pub struct PendingServiceActions(pub Mutex<Vec<ServiceAction>>);

#[cfg(target_os = "macos")]
mod darwin {
    use super::*;
    use std::ffi::{c_char, CStr, CString};
    use std::fs;
    use std::path::PathBuf;
    use std::sync::OnceLock;
    use std::time::{SystemTime, UNIX_EPOCH};
    use tauri::Manager;

    static APP_HANDLE: OnceLock<AppHandle> = OnceLock::new();

    extern "C" {
        fn opendocs_mac_free_cstr(ptr: *mut c_char);
        fn opendocs_mac_note_recent_url(path: *const c_char);
        fn opendocs_mac_list_recent_urls() -> *mut c_char;
        fn opendocs_mac_clear_recent_urls();
        fn opendocs_mac_create_bookmark(path: *const c_char) -> *mut c_char;
        fn opendocs_mac_resolve_bookmark(b64: *const c_char) -> *mut c_char;
        fn opendocs_mac_quicklook_preview(path: *const c_char) -> i32;
        fn opendocs_mac_register_services(cb: extern "C" fn(*const c_char));
        fn opendocs_mac_print_pdfs(paths_json: *const c_char) -> i32;
    }

    extern "C" fn on_service_action(json_ptr: *const c_char) {
        if json_ptr.is_null() {
            return;
        }
        let Ok(raw) = unsafe { CStr::from_ptr(json_ptr) }.to_str() else {
            return;
        };
        let Ok(parsed) = serde_json::from_str::<ServiceAction>(raw) else {
            return;
        };
        if parsed.paths.is_empty() {
            return;
        }
        if let Some(app) = APP_HANDLE.get() {
            push_service_action(app, parsed);
        }
    }

    pub fn push_service_action(app: &AppHandle, action: ServiceAction) {
        if let Some(state) = app.try_state::<PendingServiceActions>() {
            let mut guard = state.0.lock().unwrap_or_else(|e| e.into_inner());
            if guard.len() < 32 {
                guard.push(action.clone());
            }
        }
        let _ = app.emit("opendocs://service-action", action);
    }

    pub fn register_services(app: AppHandle) {
        let _ = APP_HANDLE.set(app);
        unsafe { opendocs_mac_register_services(on_service_action) };
    }

    fn take_cstring(ptr: *mut c_char) -> Option<String> {
        if ptr.is_null() {
            return None;
        }
        let out = unsafe { CStr::from_ptr(ptr) }.to_string_lossy().into_owned();
        unsafe { opendocs_mac_free_cstr(ptr) };
        Some(out)
    }

    pub fn note_recent_url(path: &str) {
        if let Ok(c) = CString::new(path) {
            unsafe { opendocs_mac_note_recent_url(c.as_ptr()) };
        }
    }

    pub fn list_recent_urls() -> Vec<String> {
        let ptr = unsafe { opendocs_mac_list_recent_urls() };
        let Some(json) = take_cstring(ptr) else {
            return Vec::new();
        };
        serde_json::from_str::<Vec<String>>(&json).unwrap_or_default()
    }

    pub fn clear_recent_urls() {
        unsafe { opendocs_mac_clear_recent_urls() };
    }

    pub fn create_bookmark(path: &str) -> Option<String> {
        let c = CString::new(path).ok()?;
        take_cstring(unsafe { opendocs_mac_create_bookmark(c.as_ptr()) })
    }

    pub fn resolve_bookmark(b64: &str) -> Option<String> {
        let c = CString::new(b64).ok()?;
        take_cstring(unsafe { opendocs_mac_resolve_bookmark(c.as_ptr()) })
    }

    pub fn quicklook_preview(path: &str) -> Result<(), String> {
        let c = CString::new(path).map_err(|_| "잘못된 파일 경로입니다.".to_string())?;
        let ok = unsafe { opendocs_mac_quicklook_preview(c.as_ptr()) };
        if ok == 1 {
            Ok(())
        } else {
            Err("Quick Look 미리보기를 열 수 없습니다.".to_string())
        }
    }

    fn sanitize_filename(name: &str) -> String {
        let base = std::path::Path::new(name)
            .file_name()
            .and_then(|s| s.to_str())
            .unwrap_or("preview.bin");
        let clean: String = base
            .chars()
            .map(|ch| {
                if ch.is_ascii_alphanumeric() || matches!(ch, '.' | '-' | '_') {
                    ch
                } else {
                    '_'
                }
            })
            .collect();
        if clean.is_empty() {
            "preview.bin".to_string()
        } else {
            clean
        }
    }

    fn temp_work_dir(subdir: &str) -> Result<PathBuf, String> {
        let stamp = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map(|d| d.as_millis())
            .unwrap_or(0);
        let dir = std::env::temp_dir().join(format!("opendocs-{subdir}-{stamp}"));
        fs::create_dir_all(&dir).map_err(|e| e.to_string())?;
        Ok(dir)
    }

    pub fn quicklook_preview_bytes(name: &str, bytes: &[u8]) -> Result<(), String> {
        if bytes.len() > 64 * 1024 * 1024 {
            return Err("Quick Look 미리보기 파일 크기 제한(64 MiB)을 초과했습니다.".to_string());
        }
        let dir = temp_work_dir("ql")?;
        let path = dir.join(sanitize_filename(name));
        fs::write(&path, bytes).map_err(|e| e.to_string())?;
        let path_str = path.to_string_lossy().into_owned();
        quicklook_preview(&path_str)
    }

    pub fn batch_print_pdfs(blobs: Vec<(String, Vec<u8>)>) -> Result<(), String> {
        if blobs.is_empty() {
            return Err("인쇄할 PDF가 없습니다.".to_string());
        }
        let dir = temp_work_dir("batch-print")?;
        let mut paths = Vec::with_capacity(blobs.len());
        for (idx, (name, bytes)) in blobs.into_iter().enumerate() {
            let file_path = dir.join(format!("{idx:03}_{}", sanitize_filename(&name)));
            fs::write(&file_path, bytes).map_err(|e| e.to_string())?;
            paths.push(file_path.to_string_lossy().into_owned());
        }
        let json = serde_json::to_string(&paths).map_err(|e| e.to_string())?;
        let c = CString::new(json).map_err(|_| "인쇄 경로 인코딩 오류".to_string())?;
        let ok = unsafe { opendocs_mac_print_pdfs(c.as_ptr()) };
        if ok == 1 {
            Ok(())
        } else {
            Err("macOS 일괄 인쇄를 시작할 수 없습니다.".to_string())
        }
    }
}

#[cfg(target_os = "macos")]
pub use darwin::{push_service_action, register_services};

#[tauri::command]
pub fn mac_note_recent_document(app: AppHandle, path: String) -> Result<(), String> {
    #[cfg(target_os = "macos")]
    {
        darwin::note_recent_url(&path);
        let list = darwin::list_recent_urls();
        let _ = crate::mac_menu::update_recent_submenu(&app, &list);
        Ok(())
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = (app, path);
        Ok(())
    }
}

#[tauri::command]
pub fn mac_list_recent_documents() -> Vec<String> {
    #[cfg(target_os = "macos")]
    {
        darwin::list_recent_urls()
    }
    #[cfg(not(target_os = "macos"))]
    {
        Vec::new()
    }
}

#[tauri::command]
pub fn mac_clear_recent_documents(app: AppHandle) -> Result<(), String> {
    #[cfg(target_os = "macos")]
    {
        darwin::clear_recent_urls();
        let _ = crate::mac_menu::update_recent_submenu(&app, &[]);
        Ok(())
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = app;
        Ok(())
    }
}

#[tauri::command]
pub fn mac_create_bookmark(path: String) -> Option<String> {
    #[cfg(target_os = "macos")]
    {
        darwin::create_bookmark(&path)
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = path;
        None
    }
}

#[tauri::command]
pub fn mac_resolve_bookmark(bookmark: String) -> Option<String> {
    #[cfg(target_os = "macos")]
    {
        darwin::resolve_bookmark(&bookmark)
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = bookmark;
        None
    }
}

#[tauri::command]
pub fn mac_quicklook_preview(path: String) -> Result<(), String> {
    #[cfg(target_os = "macos")]
    {
        darwin::quicklook_preview(&path)
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = path;
        Err("macOS 전용 기능입니다.".to_string())
    }
}

#[tauri::command]
pub fn mac_quicklook_preview_bytes(name: String, bytes: Vec<u8>) -> Result<(), String> {
    #[cfg(target_os = "macos")]
    {
        darwin::quicklook_preview_bytes(&name, &bytes)
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = (name, bytes);
        Err("macOS 전용 기능입니다.".to_string())
    }
}

#[tauri::command]
pub fn mac_batch_print_pdfs(blobs: Vec<(String, Vec<u8>)>) -> Result<(), String> {
    #[cfg(target_os = "macos")]
    {
        darwin::batch_print_pdfs(blobs)
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = blobs;
        Err("macOS 전용 기능입니다.".to_string())
    }
}

#[tauri::command]
pub fn mac_sync_recent_menu(app: AppHandle, paths: Vec<String>) -> Result<(), String> {
    #[cfg(target_os = "macos")]
    {
        crate::mac_menu::update_recent_submenu(&app, &paths)
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = (app, paths);
        Ok(())
    }
}

#[tauri::command]
pub fn mac_take_pending_service_actions(state: State<'_, PendingServiceActions>) -> Vec<ServiceAction> {
    let mut guard = state.0.lock().unwrap_or_else(|e| e.into_inner());
    std::mem::take(&mut *guard)
}
