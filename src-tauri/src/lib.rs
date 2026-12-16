use serde::Serialize;
use std::path::PathBuf;
use std::sync::Mutex;
use std::time::UNIX_EPOCH;
use tauri::State;
#[cfg(any(target_os = "macos", target_os = "ios"))]
use tauri::{Emitter, Manager};

mod atomic_save;
#[cfg(target_os = "ios")]
mod ios_export;
mod mobile_billing;
mod original_renderer;
#[cfg(target_os = "macos")]
mod print_html;

struct PendingOpenFiles(Mutex<Vec<String>>);

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct FileStatInfo {
    mtime_ms: u64,
    size: u64,
}

fn read_local_bytes(path: &str, max_bytes: Option<u64>) -> std::io::Result<Vec<u8>> {
    let read = |local: &std::path::Path| {
        use std::io::{Error, ErrorKind, Read};
        let Some(limit) = max_bytes else {
            return std::fs::read(local);
        };
        let file = std::fs::File::open(local)?;
        let meta = file.metadata()?;
        if !meta.is_file() || meta.len() > limit {
            return Err(Error::from(ErrorKind::InvalidData));
        }
        let mut bytes = Vec::new();
        file.take(limit.saturating_add(1)).read_to_end(&mut bytes)?;
        if bytes.len() as u64 > limit {
            return Err(Error::from(ErrorKind::InvalidData));
        }
        Ok(bytes)
    };
    #[cfg(target_os = "ios")]
    if path.starts_with("file://") {
        use objc2_foundation::{NSString, NSURL};
        use std::io::{Error, ErrorKind};

        let url = tauri::Url::parse(path)
            .map_err(|_| Error::new(ErrorKind::InvalidInput, "invalid file URL"))?;
        let local = url
            .to_file_path()
            .map_err(|_| Error::new(ErrorKind::InvalidInput, "invalid local file URL"))?;
        let resource = NSURL::URLWithString(&NSString::from_str(path))
            .ok_or_else(|| Error::new(ErrorKind::InvalidInput, "invalid file resource"))?;
        // Files may hand off a security-scoped URL. Imported copies already inside
        // the sandbox can still be read when starting access returns false.
        let scoped = unsafe { resource.startAccessingSecurityScopedResource() };
        let bytes = read(&local);
        if scoped {
            unsafe { resource.stopAccessingSecurityScopedResource() };
        }
        return bytes;
    }
    read(std::path::Path::new(path))
}

#[tauri::command]
async fn read_local_file(
    path: String,
    max_bytes: Option<u64>,
) -> Result<tauri::ipc::Response, String> {
    tauri::async_runtime::spawn_blocking(move || read_local_bytes(&path, max_bytes))
        .await
        .map_err(|_| "파일을 읽지 못했습니다.")?
        .map(tauri::ipc::Response::new)
        .map_err(|e| format!("파일을 읽지 못했습니다: {}", e.kind()))
}

#[tauri::command]
async fn write_local_file(path: String, bytes: Vec<u8>) -> Result<(), String> {
    tauri::async_runtime::spawn_blocking(move || {
        atomic_save::replace(std::path::Path::new(&path), &bytes)
    })
    .await
    .map_err(|_| "저장 작업이 중단되었습니다.")?
    .map_err(|e| format!("파일을 교체하지 못했습니다. 다른 이름으로 저장해 주세요. ({e})"))
}

#[tauri::command]
async fn export_ios_file(
    webview: tauri::Webview,
    name: String,
    bytes: Vec<u8>,
) -> Result<Option<String>, String> {
    #[cfg(target_os = "ios")]
    return ios_export::save(webview, name, bytes).await;
    #[cfg(not(target_os = "ios"))]
    {
        let _ = (webview, name, bytes);
        Err("이 기능은 iOS에서만 사용할 수 있습니다.".into())
    }
}

#[tauri::command]
async fn update_ios_original(
    webview: tauri::Webview,
    request: tauri::ipc::Request<'_>,
) -> Result<bool, String> {
    #[cfg(target_os = "ios")]
    return ios_export::update_original(webview, request).await;
    #[cfg(not(target_os = "ios"))]
    {
        let _ = (webview, request);
        Err("이 기능은 iOS에서만 사용할 수 있습니다.".into())
    }
}

#[tauri::command]
fn open_print_pdf(path: String) -> Result<(), String> {
    #[cfg(target_os = "macos")]
    {
        use std::io::Read;

        let file = PathBuf::from(path);
        if !file.is_absolute()
            || file.extension().and_then(|ext| ext.to_str()) != Some("pdf")
            || !file.is_file()
        {
            return Err("유효한 PDF 파일 경로가 아닙니다.".into());
        }
        let mut signature = [0; 5];
        let mut input =
            std::fs::File::open(&file).map_err(|_| "저장한 PDF를 확인하지 못했습니다.")?;
        input
            .read_exact(&mut signature)
            .map_err(|_| "저장한 PDF를 확인하지 못했습니다.")?;
        if &signature != b"%PDF-" {
            return Err("저장한 파일이 PDF가 아닙니다.".into());
        }
        let status = std::process::Command::new("/usr/bin/open")
            .args(["-b", "com.apple.Preview"])
            .arg(file)
            .status()
            .map_err(|_| "미리보기 앱을 열지 못했습니다.")?;
        if !status.success() {
            return Err("미리보기 앱을 열지 못했습니다.".into());
        }
        Ok(())
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = path;
        Err("이 기능은 macOS에서만 사용할 수 있습니다.".into())
    }
}

#[tauri::command]
async fn render_print_html_pdf(
    app: tauri::AppHandle,
    html: String,
    width_pt: f64,
    height_pt: f64,
    margin_pt: f64,
) -> Result<tauri::ipc::Response, String> {
    #[cfg(target_os = "macos")]
    {
        print_html::render(app, html, width_pt, height_pt, margin_pt)
            .await
            .map(tauri::ipc::Response::new)
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = (app, html, width_pt, height_pt, margin_pt);
        Err("이 기능은 macOS에서만 사용할 수 있습니다.".into())
    }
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
            export_ios_file,
            update_ios_original,
            open_print_pdf,
            render_print_html_pdf,
            original_renderer::original_renderer_available,
            original_renderer::libreoffice_renderer_available,
            original_renderer::render_sha256,
            original_renderer::render_original_pdf,
            stat_local_file,
            take_pending_open_files,
            mobile_billing::mobile_billing_product,
            mobile_billing::mobile_billing_check,
            mobile_billing::mobile_billing_purchase,
            mobile_billing::mobile_billing_restore
        ])
        .build(tauri::generate_context!())
        .expect("error while building OpenDocs Tauri application");

    app.run(|app_handle, event| {
        #[cfg(any(target_os = "macos", target_os = "ios"))]
        if let tauri::RunEvent::Opened { urls } = event {
            let paths: Vec<String> = urls
                .into_iter()
                .filter_map(|url| {
                    #[cfg(target_os = "ios")]
                    return (url.scheme() == "file").then(|| url.to_string());
                    #[cfg(target_os = "macos")]
                    url.to_file_path()
                        .ok()
                        .map(|path| path.to_string_lossy().into_owned())
                })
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
