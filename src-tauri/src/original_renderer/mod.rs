//! Local, opt-in print preview. The WebView supplies document bytes, never a
//! filesystem path, script, program name or command-line argument.
use tauri::ipc::{InvokeBody, Request, Response};

#[cfg(target_os = "macos")]
mod libreoffice;
#[cfg(target_os = "macos")]
mod macos;
#[cfg(target_os = "macos")]
use macos as host;
#[cfg(target_os = "windows")]
mod windows;
#[cfg(target_os = "windows")]
use windows as host;

const MAX_BYTES: usize = 64 * 1024 * 1024;
const UNAVAILABLE: &str = "이 환경에서는 원본 앱을 직접 실행할 수 없습니다.";
#[cfg(target_os = "macos")]
const FAILED: &str =
    "원본 앱에서 PDF를 만들지 못했습니다. 앱의 대화상자와 자동화 권한을 확인하세요.";
#[cfg(target_os = "windows")]
const FAILED: &str = "원본 앱에서 PDF를 만들지 못했습니다. 열려 있는 원본 앱을 종료하고 파일 접근 권한과 PowerShell 실행 설정을 확인하세요.";

fn supported(format: &str) -> bool {
    matches!(format, "docx" | "xlsx" | "pptx" | "hwp" | "hwpx")
}

// Some WebViews do not expose Web Crypto for custom protocol origins.
#[tauri::command]
pub(crate) fn render_sha256(request: Request<'_>) -> Result<String, String> {
    use sha2::{Digest, Sha256};
    match request.body() {
        InvokeBody::Raw(bytes) if bytes.len() <= MAX_BYTES => {
            Ok(format!("{:x}", Sha256::digest(bytes)))
        }
        _ => Err("파일의 해시를 확인할 수 없습니다.".into()),
    }
}

fn check_source(format: &str, bytes: &[u8]) -> Result<(), String> {
    if bytes.len() > MAX_BYTES {
        return Err("64 MB 이하의 문서만 원본 앱으로 열 수 있습니다.".into());
    }
    let signature: &[u8] = if format == "hwp" {
        &[0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
    } else {
        b"PK\x03\x04"
    };
    if !supported(format) || !bytes.starts_with(signature) {
        return Err("원본 앱에서 열 수 없는 파일 형식입니다.".into());
    }
    Ok(())
}

fn enabled(app: &tauri::AppHandle) -> bool {
    match std::env::consts::OS {
        "windows" => true,
        "macos" => {
            app.config().identifier != "app.opendocs.editor.mac"
                && std::env::var_os("APP_SANDBOX_CONTAINER_ID").is_none()
        }
        _ => false,
    }
}

#[tauri::command]
pub(crate) async fn original_renderer_available(app: tauri::AppHandle, format: String) -> bool {
    if !enabled(&app) || !supported(&format) {
        return false;
    }
    #[cfg(any(target_os = "macos", target_os = "windows"))]
    return tauri::async_runtime::spawn_blocking(move || host::available(&format))
        .await
        .unwrap_or(false);
    #[cfg(not(any(target_os = "macos", target_os = "windows")))]
    false
}

#[tauri::command]
pub(crate) async fn libreoffice_renderer_available(app: tauri::AppHandle, format: String) -> bool {
    if !enabled(&app) || !supported(&format) {
        return false;
    }
    #[cfg(target_os = "macos")]
    return tauri::async_runtime::spawn_blocking(move || {
        libreoffice::supports(&format) && libreoffice::executable().is_some()
    })
    .await
    .unwrap_or(false);
    #[cfg(not(target_os = "macos"))]
    false
}

#[tauri::command]
pub(crate) async fn render_original_pdf(
    app: tauri::AppHandle,
    request: Request<'_>,
) -> Result<Response, String> {
    if !enabled(&app) {
        return Err(UNAVAILABLE.into());
    }
    let format = request
        .headers()
        .get("x-opendocs-format")
        .and_then(|s| s.to_str().ok())
        .unwrap_or("");
    let InvokeBody::Raw(bytes) = request.body() else {
        return Err("문서 데이터가 필요합니다.".into());
    };
    check_source(format, bytes)?;
    #[cfg(any(target_os = "macos", target_os = "windows"))]
    {
        let libre = match request
            .headers()
            .get("x-opendocs-engine")
            .map(|s| s.to_str())
        {
            None | Some(Ok("office")) => false,
            #[cfg(target_os = "macos")]
            Some(Ok("libreoffice")) if libreoffice::supports(format) => true,
            _ => return Err(UNAVAILABLE.into()),
        };
        let (format, bytes) = (format.to_owned(), bytes.clone());
        tauri::async_runtime::spawn_blocking(move || render(&format, &bytes, libre))
            .await
            .map_err(|_| FAILED.to_owned())?
            .map(Response::new)
    }
    #[cfg(not(any(target_os = "macos", target_os = "windows")))]
    Err(UNAVAILABLE.into())
}

#[cfg(any(target_os = "macos", target_os = "windows"))]
fn render(format: &str, bytes: &[u8], libre: bool) -> Result<Vec<u8>, String> {
    use std::sync::Mutex;
    static JOB: Mutex<()> = Mutex::new(());
    let _guard = JOB
        .try_lock()
        .map_err(|_| "앞서 요청한 원본 앱 출력이 끝난 뒤 다시 시도하세요.")?;
    if libre {
        #[cfg(target_os = "macos")]
        if libreoffice::supports(format) {
            let bin =
                libreoffice::executable().ok_or("서명된 LibreOffice 앱을 찾지 못했습니다.")?;
            return with_copy(format, bytes, |input, output| {
                libreoffice::export(&bin, input, output)
            });
        }
        return Err(UNAVAILABLE.into());
    }
    if !host::available(format) {
        return Err(UNAVAILABLE.into());
    }
    with_copy(format, bytes, |input, output| {
        let mut command = host::command(format, input, output)?;
        run(&mut command, std::time::Duration::from_secs(120))
    })
}

#[cfg(any(target_os = "macos", target_os = "windows"))]
fn with_copy(
    format: &str,
    bytes: &[u8],
    export: impl FnOnce(&std::path::Path, &std::path::Path) -> Result<(), String>,
) -> Result<Vec<u8>, String> {
    use std::io::{Read, Write};
    let io_error = |_| "임시 사본을 만들 수 없습니다.".to_owned();
    let mut builder = tempfile::Builder::new();
    #[cfg(target_os = "macos")]
    {
        use std::os::unix::fs::PermissionsExt;
        builder.permissions(std::fs::Permissions::from_mode(0o700));
    }
    let dir = builder.prefix("OpenDocs-").tempdir().map_err(io_error)?;
    let mut file = tempfile::Builder::new()
        .prefix("OpenDocs-")
        .suffix(&format!(".{format}"))
        .tempfile_in(dir.path())
        .map_err(io_error)?;
    file.write_all(bytes).map_err(io_error)?;
    #[cfg(target_os = "macos")]
    {
        use std::os::unix::fs::PermissionsExt;
        file.as_file()
            .set_permissions(std::fs::Permissions::from_mode(0o400))
            .map_err(io_error)?;
    }
    let input = file.into_temp_path();
    let output = dir.path().join("output.pdf");
    export(&input, &output)?;
    let source = input.symlink_metadata().map_err(|_| FAILED)?;
    if !source.is_file()
        || source.len() != bytes.len() as u64
        || std::fs::read(&input).map_err(|_| FAILED)? != bytes
    {
        return Err("출력 중에 문서 사본이 변경되었습니다.".into());
    }
    let meta = output.symlink_metadata().map_err(|_| FAILED)?;
    if !meta.is_file() || meta.len() > MAX_BYTES as u64 {
        return Err("64 MB 이하의 일반 PDF 파일만 열 수 있습니다.".into());
    }
    let mut pdf = Vec::new();
    std::fs::File::open(output)
        .map_err(|_| FAILED)?
        .take(MAX_BYTES as u64 + 1)
        .read_to_end(&mut pdf)
        .map_err(|_| FAILED)?;
    if pdf.len() > MAX_BYTES || !pdf.starts_with(b"%PDF-") {
        return Err(FAILED.into());
    }
    Ok(pdf)
}

#[cfg(any(target_os = "macos", target_os = "windows"))]
fn run(command: &mut std::process::Command, timeout: std::time::Duration) -> Result<(), String> {
    use std::{
        process::Stdio,
        time::{Duration, Instant},
    };
    let mut child = command
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .map_err(|_| FAILED)?;
    let start = Instant::now();
    loop {
        match child.try_wait() {
            Ok(Some(status)) if status.success() => return Ok(()),
            Ok(Some(_)) => return Err(FAILED.into()),
            Ok(None) if start.elapsed() < timeout => std::thread::sleep(Duration::from_millis(100)),
            _ => {
                // Only terminate our helper, never the user's Office/Hangul process.
                let _ = child.kill();
                let _ = child.wait();
                return Err("출력 대기 시간이 지났습니다. 원본 앱을 확인하세요.".into());
            }
        }
    }
}

#[cfg(all(test, any(target_os = "macos", target_os = "windows")))]
mod tests {
    use super::*;
    #[test]
    fn rejects_wrong_format_or_payload() {
        let zip = b"PK\x03\x04";
        for bad in ["../docx", "docm", "hwp", "PDF", ""] {
            assert!(check_source(bad, zip).is_err());
        }
        assert!(check_source("docx", b"").is_err());
        assert!(check_source("hwpx", zip).is_ok());
        assert!(check_source("hwp", &[0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).is_ok());
    }

    #[test]
    fn rejects_modified_document_and_limits_imports() {
        let result = with_copy("docx", b"before", |input, output| {
            let path = input.to_str().unwrap();
            assert!(crate::read_local_bytes(path, Some(5)).is_err());
            assert_eq!(crate::read_local_bytes(path, Some(6)).unwrap(), b"before");
            assert_eq!(crate::read_local_bytes(path, None).unwrap(), b"before");
            std::fs::remove_file(input).unwrap();
            std::fs::write(input, b"after!").unwrap();
            std::fs::write(output, b"%PDF-1.7").unwrap();
            Ok(())
        });
        assert!(result.unwrap_err().contains("변경"));
    }

    #[test]
    fn isolates_copy_checks_output_and_cleans_up() {
        let mut temp = std::path::PathBuf::new();
        for data in [None, Some(b"bad".as_slice()), Some(b"%PDF-1.7".as_slice())] {
            let result = with_copy("xlsx", b"input", |input, output| {
                temp = input.parent().unwrap().to_owned();
                assert_eq!(std::fs::read(input).unwrap(), b"input");
                assert_eq!(input.extension().unwrap(), "xlsx");
                assert_eq!(output.parent(), Some(temp.as_path()));
                if let Some(bytes) = data {
                    std::fs::write(output, bytes).unwrap();
                }
                Ok(())
            });
            assert_eq!(result.is_ok(), data == Some(b"%PDF-1.7"));
            assert!(!temp.exists());
        }
    }
}
