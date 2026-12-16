//! User-initiated, local LibreOffice PDF export on non-store macOS.
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::time::Duration;

const ERROR: &str = "LibreOffice에서 PDF를 만들지 못했습니다. 문서 형식과 암호 설정을 확인하세요.";
const IDENTITY: &str = r#"anchor apple generic and identifier "org.libreoffice.script" and certificate leaf[subject.OU] = "7P5S3ZLCN7""#;

pub(super) fn supports(format: &str) -> bool {
    matches!(format, "docx" | "xlsx" | "pptx")
}

// Only native, absolute application paths. No executable, shell fragment or
// profile path can be supplied by a webview or an imported document.
pub(super) fn executable() -> Option<PathBuf> {
    let custom = std::env::var_os("OPENDOCS_LIBREOFFICE_APP").map(PathBuf::from);
    let user =
        std::env::var_os("HOME").map(|p| PathBuf::from(p).join("Applications/LibreOffice.app"));
    let global = PathBuf::from("/Applications/LibreOffice.app");
    [custom, Some(global), user]
        .into_iter()
        .flatten()
        .find_map(|dir| {
            if !dir.is_absolute() {
                return None;
            }
            let app = dir.canonicalize().ok()?;
            let bin = app.join("Contents/MacOS/soffice");
            if !bin.is_file() || bin.canonicalize().ok()? != bin {
                return None;
            }
            let verified = Command::new("/usr/bin/codesign")
                .args(["--verify", "--strict"])
                .arg(format!("-R={IDENTITY}"))
                .arg(&app)
                .stdout(Stdio::null())
                .stderr(Stdio::null())
                .status()
                .is_ok_and(|s| s.success());
            verified.then_some(bin)
        })
}

pub(super) fn export(bin: &Path, input: &Path, output: &Path) -> Result<(), String> {
    let dir = input.parent().ok_or(ERROR)?;
    let profile = dir.join("profile");
    std::fs::create_dir(&profile).map_err(|_| ERROR)?;
    let url = tauri::Url::from_directory_path(&profile).map_err(|_| ERROR)?;
    // Never join an existing LibreOffice session. A fresh profile prevents
    // another instance accepting the job or writing a PDF after cleanup.
    let mut cmd = Command::new(bin);
    // The generic headless backend on macOS can skip system fonts. Its PDF
    // may extract Korean text correctly but paint nothing for those glyphs.
    // Use the Mac font and layout backend, still without a document window.
    cmd.env("SAL_USE_VCLPLUGIN", "osx")
        .arg(format!("-env:UserInstallation={url}"))
        .args([
            "--headless",
            "--nologo",
            "--norestore",
            "--nodefault",
            "--convert-to",
            "pdf",
            "--outdir",
        ])
        .arg(dir)
        .arg(input)
        .current_dir(dir);
    super::run(&mut cmd, Duration::from_secs(120)).map_err(|_| ERROR)?;
    std::fs::rename(input.with_extension("pdf"), output).map_err(|_| ERROR.to_owned())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn restricts_libreoffice_to_ooxml() {
        for bad in ["docm", "../xlsx", "hwpx", "hwp", "pdf", "xls"] {
            assert!(!supports(bad));
        }
    }

    #[test]
    #[ignore = "requires signed LibreOffice and trusted sample.docx, sample.xlsx, sample.pptx fixtures"]
    fn exports_local_office_fixtures() {
        let dir = PathBuf::from(std::env::var_os("OPENDOCS_TEST_FIXTURES").unwrap());
        for format in ["docx", "xlsx", "pptx"] {
            let input = dir.join(format!("sample.{format}"));
            let source = std::fs::read(&input).unwrap();
            super::super::check_source(format, &source).unwrap();
            let output = super::super::render(format, &source, true).unwrap();
            assert_eq!(source, std::fs::read(input).unwrap());
            assert!(output.starts_with(b"%PDF-"));
            let path = dir.join(format!("{format}.pdf"));
            use std::io::Write;
            std::fs::File::create_new(path)
                .unwrap()
                .write_all(&output)
                .unwrap();
        }
    }
}
