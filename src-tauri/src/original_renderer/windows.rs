use std::os::windows::process::CommandExt;
use std::path::Path;
use std::process::{Command, Stdio};

fn system_command(program: &str) -> Command {
    let system = std::env::var_os("SystemRoot").unwrap_or_else(|| r"C:\Windows".into());
    let mut command = Command::new(Path::new(&system).join("System32").join(program));
    command.creation_flags(0x08000000); // CREATE_NO_WINDOW
    command
}

pub(super) fn available(format: &str) -> bool {
    let provider = match format {
        "docx" => "Word.Application",
        "xlsx" => "Excel.Application",
        "pptx" => "PowerPoint.Application",
        "hwp" | "hwpx" => "HWPFrame.HwpObject",
        _ => return false,
    };
    system_command("reg.exe")
        .args(["query", &format!(r"HKCR\{}\CLSID", provider)])
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .status()
        .is_ok_and(|status| status.success())
}

pub(super) fn command(_format: &str, input: &Path, output: &Path) -> Result<Command, String> {
    let script = output.with_file_name("render-original.ps1");
    std::fs::write(
        &script,
        include_bytes!("../../../scripts/render-original.ps1"),
    )
    .map_err(|_| "원본 앱 출력 도구를 준비할 수 없습니다.")?;
    let mut cmd = system_command(r"WindowsPowerShell\v1.0\powershell.exe");
    cmd.args(["-NoLogo", "-NoProfile", "-NonInteractive", "-File"])
        .arg(script)
        .arg("-Source")
        .arg(input)
        .arg("-Destination")
        .arg(output);
    Ok(cmd)
}
