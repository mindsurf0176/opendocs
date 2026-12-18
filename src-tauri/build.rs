use std::env;
use std::path::PathBuf;
use std::process::Command;

fn main() {
    // NDK r27 still defaults to 4 KiB. Apply the alignment to the final
    // Android shared library without changing desktop or iOS linking.
    if env::var("CARGO_CFG_TARGET_OS").as_deref() == Ok("android") {
        println!("cargo:rustc-link-arg-cdylib=-Wl,-z,max-page-size=16384");
        println!("cargo:rustc-link-arg-cdylib=-Wl,-z,common-page-size=16384");
    }
    println!("cargo:rerun-if-changed=apple/StoreKitBridge.swift");
    println!("cargo:rerun-if-changed=apple/OriginalFile.swift");
    println!("cargo:rerun-if-changed=apple/Scan.swift");
    println!("cargo:rerun-if-changed=apple/MacNative.swift");
    compile_apple_storekit_bridge();
    tauri_build::build();
}

fn compile_apple_storekit_bridge() {
    let target_os = env::var("CARGO_CFG_TARGET_OS").unwrap_or_default();
    if target_os != "ios" && target_os != "macos" {
        return;
    }

    let target_arch = env::var("CARGO_CFG_TARGET_ARCH").unwrap_or_else(|_| "aarch64".to_string());
    let target_env = env::var("CARGO_CFG_TARGET_ENV").unwrap_or_default();

    let (sdk_name, swift_target, swift_lib_subdir) = match (
        target_os.as_str(),
        target_arch.as_str(),
        target_env.as_str(),
    ) {
        ("ios", "aarch64", "sim") => (
            "iphonesimulator",
            "arm64-apple-ios15.0-simulator",
            "iphonesimulator",
        ),
        ("ios", "x86_64", "sim") => (
            "iphonesimulator",
            "x86_64-apple-ios15.0-simulator",
            "iphonesimulator",
        ),
        ("ios", "aarch64", _) => ("iphoneos", "arm64-apple-ios15.0", "iphoneos"),
        ("macos", "aarch64", _) => ("macosx", "arm64-apple-macosx12.0", "macosx"),
        ("macos", "x86_64", _) => ("macosx", "x86_64-apple-macosx12.0", "macosx"),
        _ => return,
    };

    let out_dir = PathBuf::from(env::var("OUT_DIR").expect("OUT_DIR not set"));
    let obj_path = out_dir.join("StoreKitBridge.o");
    let lib_path = out_dir.join("libopendocs_storekit.a");

    let sdk_output = Command::new("xcrun")
        .args(["--sdk", sdk_name, "--show-sdk-path"])
        .output()
        .expect("failed to invoke xcrun --show-sdk-path");
    assert!(
        sdk_output.status.success(),
        "xcrun --sdk {sdk_name} --show-sdk-path failed: {}",
        String::from_utf8_lossy(&sdk_output.stderr)
    );
    let sdk_path = String::from_utf8_lossy(&sdk_output.stdout)
        .trim()
        .to_string();

    let mut compiler = Command::new("xcrun");
    if target_os == "ios" {
        compiler.args(["--sdk", sdk_name, "swiftc", "apple/OriginalFile.swift"]);
    } else {
        compiler.args(["--sdk", sdk_name, "swiftc", "apple/MacNative.swift"]);
    }
    let swiftc_status = compiler
        .args([
            "-whole-module-optimization",
            "apple/Scan.swift",
            "-parse-as-library",
            "-O",
            "-target",
            swift_target,
            "-sdk",
            &sdk_path,
            "-c",
            "apple/StoreKitBridge.swift",
            "-o",
            obj_path.to_str().unwrap(),
        ])
        .status()
        .expect("failed to invoke swiftc");
    assert!(
        swiftc_status.success(),
        "swiftc compilation of StoreKitBridge.swift failed"
    );

    let ar_status = Command::new("ar")
        .args([
            "rcs",
            lib_path.to_str().unwrap(),
            obj_path.to_str().unwrap(),
        ])
        .status()
        .expect("failed to invoke ar");
    assert!(ar_status.success(), "ar failed for libopendocs_storekit.a");

    println!("cargo:rustc-link-search=native={}", out_dir.display());
    println!("cargo:rustc-link-lib=static=opendocs_storekit");
    println!("cargo:rustc-link-lib=framework=StoreKit");
    println!("cargo:rustc-link-lib=framework=Foundation");

    for framework in [
        "Vision",
        "ImageIO",
        "CoreGraphics",
        "Security",
        "UniformTypeIdentifiers",
    ] {
        println!("cargo:rustc-link-lib=framework={framework}");
    }

    if let Ok(swiftc_path_out) = Command::new("xcrun").args(["-f", "swiftc"]).output() {
        if swiftc_path_out.status.success() {
            let swiftc_path =
                PathBuf::from(String::from_utf8_lossy(&swiftc_path_out.stdout).trim());
            if let Some(toolchain_usr) = swiftc_path.parent().and_then(|p| p.parent()) {
                let swift_lib = toolchain_usr.join("lib/swift").join(swift_lib_subdir);
                if swift_lib.exists() {
                    println!("cargo:rustc-link-search=native={}", swift_lib.display());
                }
            }
        }
    }
    if target_os == "macos" {
        for framework in ["AppKit", "Quartz", "PDFKit"] {
            println!("cargo:rustc-link-lib=framework={framework}");
        }
        println!("cargo:rustc-link-arg=-Wl,-rpath,/usr/lib/swift");
    }
}
