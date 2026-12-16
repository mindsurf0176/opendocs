use std::path::Path;
use std::process::Command;

const OSASCRIPT: &str = "/usr/bin/osascript";

// Looking up an application through Launch Services neither launches it nor
// sends Apple events. The actual export may require Automation permission.
const PROBE: &str = r#"
ObjC.import('AppKit');
function run(argv) {
    const url = $.NSWorkspace.sharedWorkspace.URLForApplicationWithBundleIdentifier(argv[0]);
    return !url.isNil() && $.NSFileManager.defaultManager.fileExistsAtPath(url.path);
}
"#;

// Only compile-time literals go into the program. Office reports full name as
// either an HFS or a POSIX path. Resolve the unique name on every event, never
// an index or the active window, and recheck the path before closing the copy.
macro_rules! office {
    ($id:literal, $kind:literal, $open:literal, $save:literal) => {
        (
            $id,
            concat!(
                r#"
on run argv
    set inputAlias to (POSIX file (item 1 of argv)) as alias
    set inputHFS to inputAlias as text
    set inputPaths to {inputHFS, POSIX path of inputAlias, item 1 of argv}
    set outputHFS to (POSIX file (item 2 of argv)) as text
    set copyName to item 3 of argv
    set exportError to 0
    tell application id ""#,
                $id,
                r#""
        with timeout of 45 seconds
            set workCopy to a reference to "#,
                $kind,
                r#" copyName
            if exists workCopy then error "Document already open"
            try
                "#,
                $open,
                r#"
                if (full name of workCopy) is not in inputPaths then error "Unexpected document"
                "#,
                $save,
                r#"
            on error number failureCode
                set exportError to failureCode
            end try
        end timeout
        with timeout of 5 seconds
            if exists workCopy then
                if (full name of workCopy) is in inputPaths then close workCopy saving no
            end if
        end timeout
        if exportError is not 0 then error "PDF export failed" number exportError
    end tell
end run
"#
            ),
        )
    };
}

fn renderer(format: &str) -> Option<(&'static str, &'static str)> {
    match format {
        "docx" => Some(office!(
            "com.microsoft.Word",
            "document",
            "open inputAlias confirm conversions false read only true add to recent files false",
            "save as workCopy file name outputHFS file format format PDF add to recent files false"
        )),
        "xlsx" => Some(office!(
            "com.microsoft.Excel",
            "workbook",
            "open workbook workbook file name inputHFS update links do not update links read only true add to mru false",
            "save workbook as workCopy filename outputHFS file format PDF file format"
        )),
        "pptx" => Some(office!(
            "com.microsoft.Powerpoint",
            "presentation",
            "open inputAlias",
            "save workCopy in outputHFS as save as PDF"
        )),
        _ => None,
    }
}

pub(super) fn available(format: &str) -> bool {
    let Some((bundle_id, _)) = renderer(format) else {
        return false;
    };
    Command::new(OSASCRIPT)
        .args(["-l", "JavaScript", "-e", PROBE, bundle_id])
        .output()
        .is_ok_and(|output| output.status.success() && output.stdout.trim_ascii() == b"true")
}

pub(super) fn command(format: &str, input: &Path, output: &Path) -> Result<Command, String> {
    let (_, script) = renderer(format).ok_or("해당 형식의 원본 렌더러가 없습니다.")?;
    let name = input.file_name().ok_or("임시 문서 이름이 없습니다.")?;
    let mut cmd = Command::new(OSASCRIPT);
    cmd.args(["-e", script]).arg(input).arg(output).arg(name);
    Ok(cmd)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_office_formats_get_a_script() {
        for format in ["hwp", "hwpx", "docm", "pdf", "../docx"] {
            assert!(!available(format));
            assert!(command(format, Path::new("input"), Path::new("output")).is_err());
        }
    }

    #[test]
    fn file_names_are_passed_as_arguments() {
        for format in ["docx", "xlsx", "pptx"] {
            let input = Path::new("/tmp/공백 ' \" /파일").with_extension(format);
            let output = Path::new("/tmp/공백 ' \" /output.pdf");
            let cmd = command(format, &input, output).unwrap();
            let args: Vec<_> = cmd.get_args().collect();
            assert_eq!(cmd.get_program(), OSASCRIPT);
            assert_eq!(args[0], "-e");
            assert_eq!(args[1], renderer(format).unwrap().1);
            assert_eq!(
                &args[2..],
                [
                    input.as_os_str(),
                    output.as_os_str(),
                    input.file_name().unwrap()
                ]
            );
        }
    }
}
