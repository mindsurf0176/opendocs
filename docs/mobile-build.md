# Mobile Builds & Open Core Architecture (Tauri v2)

OpenDocs separates its **open-source MIT core** from **mobile store packaging**:

- **Desktop (macOS / Windows / Linux), Web/PWA, CLI, and MCP**: Always built under the MIT License (`edition: 'open-source'`) with all format, conversion, signature, and batch tools permanently unlocked, zero ads, zero telemetry, and strict offline execution.
- **Mobile Store Builds (iOS / Android)**: Configured via build-time `VITE_OPENDOCS_EDITION=mobile-store` (`src/platform/pro.ts`). Keeps zero ads and zero third-party tracking SDKs while isolating optional StoreKit 2 / Google Play Billing one-time Pro entitlement adapters behind `MobileBillingAdapter`.

## Prerequisites

1. **Rust Mobile Targets**:
   ```bash
   rustup target add aarch64-apple-ios aarch64-apple-ios-sim aarch64-linux-android
   ```
2. **iOS (macOS host)**:
   - Xcode with iOS SDK & Simulator runtime installed (`xcodebuild -version`, `xcodebuild -showsdks`).
   - Optionally point `DEVELOPER_DIR` to a verified Xcode installation without changing system-wide defaults.
3. **Android**:
   - JDK 21 (`JAVA_HOME`)
   - Android SDK (`ANDROID_HOME`) with platform & build-tools, plus NDK (`NDK_HOME` / `ANDROID_NDK_HOME`).

## Initializing Tauri v2 Mobile Projects

Generated Xcode and Gradle projects live under `src-tauri/gen/apple` and `src-tauri/gen/android` (gitignored so local signing/SDK configuration stays clean):

```bash
pnpm tauri ios init --ci
pnpm tauri android init --ci
```

## File & Touch Integrations

- **Android Storage Access Framework (`content://`)**: `src/platform/fileSystem.ts` routes `content://` URIs returned by Android's document picker through `@tauri-apps/plugin-fs` (`readFile` / `writeFile`) and decodes percent-encoded document names while keeping standard filesystem paths on Rust `read_local_file` / `write_local_file` commands.
- **iOS Files & Share Sheet**: `src-tauri/src/lib.rs` handles `tauri::RunEvent::Opened` URL events and queues paths for `take_pending_open_files` / `opendocs://open-files`.
- **Touch Ergonomics**: `src/styles/app.css`, `src/App.tsx`, and `src/editors/PdfEditor.tsx` provide `100dvh` sizing, `env(safe-area-inset-*)` padding, a 44px-target mobile bottom quick-action bar (`mobile-bottom-bar`), and two-finger pinch-to-zoom on PDF canvases.

## Open Core Store Billing Contract (`mobile-store` only)

- **Product ID**: `app.opendocs.editor.pro.lifetime` (`OPENDOCS_PRO_PRODUCT_ID` in `src/platform/mobileBillingBridge.ts`).
- **Native Tauri Commands**: `initMobileBillingBridge()` invokes `mobile_billing_check`, `mobile_billing_purchase`, and `mobile_billing_restore` only when `VITE_OPENDOCS_EDITION=mobile-store` runs inside a mobile Tauri runtime (`ios` or `android`). If the native store plugin is absent, the bridge degrades gracefully without throwing or blocking offline editing.

## Build & Device Verification Commands

```bash
# Optional: enable mobile-store Open Core Pro module instead of default open-source mode
export VITE_OPENDOCS_EDITION=mobile-store

# iOS unsigned device archive (when using a relocated Xcode or rustup home, forward toolchain settings to xcodebuild)
pnpm tauri ios build --target aarch64 --debug --no-sign --archive-only --ci -- \
  CODE_SIGNING_ALLOWED=NO \
  RUSTUP_HOME="${RUSTUP_HOME:-$HOME/.rustup}" \
  RUSTUP_TOOLCHAIN="<installed-rust-toolchain>" \
  CARGO_HOME="${CARGO_HOME:-$HOME/.cargo}" \
  CARGO_TARGET_DIR="${CARGO_TARGET_DIR:-src-tauri/target}"

# Android debug APK (arm64)
pnpm tauri android build --apk --debug --target aarch64 --ci

# Verify on a USB-connected Android device
adb install -r src-tauri/gen/android/app/build/outputs/apk/universal/debug/app-universal-debug.apk
```
