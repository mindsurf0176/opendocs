use serde::Serialize;
use std::path::PathBuf;
use std::sync::Mutex;
use std::time::UNIX_EPOCH;
#[cfg(any(target_os = "macos", target_os = "ios"))]
use tauri::{Emitter, Manager};
use tauri::State;

struct PendingOpenFiles(Mutex<Vec<String>>);

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct FileStatInfo {
    mtime_ms: u64,
    size: u64,
}

#[tauri::command]
fn read_local_file(path: String) -> Result<Vec<u8>, String> {
    std::fs::read(&path).map_err(|e| format!("파일을 읽지 못했습니다 ({path}): {e}"))
}

#[tauri::command]
fn write_local_file(path: String, bytes: Vec<u8>) -> Result<(), String> {
    std::fs::write(&path, bytes).map_err(|e| format!("파일을 저장하지 못했습니다 ({path}): {e}"))
}

#[tauri::command]
fn stat_local_file(path: String) -> Result<FileStatInfo, String> {
    let meta = std::fs::metadata(&path).map_err(|e| format!("파일 정보를 읽지 못했습니다: {e}"))?;
    let mtime_ms = meta
        .modified()
        .ok()
        .and_then(|t| t.duration_since(UNIX_EPOCH).ok())
        .map(|d| d.as_millis() as u64)
        .unwrap_or(0);
    Ok(FileStatInfo {
        mtime_ms,
        size: meta.len(),
    })
}

#[tauri::command]
fn take_pending_open_files(state: State<'_, PendingOpenFiles>) -> Vec<String> {
    let mut guard = state.0.lock().unwrap_or_else(|e| e.into_inner());
    std::mem::take(&mut *guard)
}

fn collect_cli_file_args() -> Vec<String> {
    std::env::args()
        .skip(1)
        .filter(|arg| !arg.starts_with('-'))
        .filter_map(|arg| {
            let p = PathBuf::from(&arg);
            if p.is_file() {
                Some(p.to_string_lossy().into_owned())
            } else {
                None
            }
        })
        .collect()
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let initial_files = collect_cli_file_args();

    let app = tauri::Builder::default()
        .manage(PendingOpenFiles(Mutex::new(initial_files)))
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init())
        .invoke_handler(tauri::generate_handler![
            read_local_file,
            write_local_file,
            stat_local_file,
            take_pending_open_files
        ])
        .build(tauri::generate_context!())
        .expect("error while building OpenDocs Tauri application");

    app.run(|app_handle, event| {
        #[cfg(any(target_os = "macos", target_os = "ios"))]
        if let tauri::RunEvent::Opened { urls } = event {
            let paths: Vec<String> = urls
                .into_iter()
                .filter_map(|u| u.to_file_path().ok())
                .map(|p| p.to_string_lossy().into_owned())
                .collect();
            if !paths.is_empty() {
                if let Some(state) = app_handle.try_state::<PendingOpenFiles>() {
                    let mut guard = state.0.lock().unwrap_or_else(|e| e.into_inner());
                    guard.extend(paths.clone());
                }
                let _ = app_handle.emit("opendocs://open-files", paths);
            }
        }
        #[cfg(not(any(target_os = "macos", target_os = "ios")))]
        let _ = (app_handle, event);
    });
}
