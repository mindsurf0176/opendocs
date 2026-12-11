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

- **Android document chooser**: Android imports the selected WebView `File` with its provider-supplied name rather than guessing an extension from an opaque `content://` identifier. A separate Android-only capability writes copies through the system save picker; imported files are not overwrite targets.
- **iOS Files**: The system picker imports a copy. The native reader accepts `file://` URLs, retains security-scoped access only while reading, and returns bytes without exposing the temporary file as a save target. Files handed off by the OS follow the same reader and are consumed from one queue. Saving first stages real bytes in a private temporary file; Files exports a copy via `UIDocumentPickerViewController`.
- **Mobile workspace**: The home screen puts file opening and recent documents before a collapsed sample chooser. File selection shows progress and keeps readable files open even if another file fails. The editor keeps main actions within reach, moves secondary actions to the document drawer, and uses safe-area padding and a 44px-target bottom bar.

## Open Core Store Billing Contract (`mobile-store` only)

- **Product ID**: `app.opendocs.editor.pro.lifetime` (`OPENDOCS_PRO_PRODUCT_ID` in `src/platform/mobileBillingBridge.ts`).
- **Native Tauri Commands**: `initMobileBillingBridge()` invokes `mobile_billing_product`, `mobile_billing_check`, `mobile_billing_purchase`, and `mobile_billing_restore` only when `VITE_OPENDOCS_EDITION=mobile-store` runs inside a mobile Tauri runtime (`ios` or `android`).
  - **iOS / macOS**: `src-tauri/apple/StoreKitBridge.swift` is compiled by `src-tauri/build.rs` and linked directly into `opendocs_lib` using Apple's native StoreKit 2 (`Product.products`, `product.purchase()`, `Transaction.currentEntitlements`, `AppStore.sync()`).
  - **Android**: `mobile_billing_*` commands return a safe fallback until a Google Play Billing plugin is attached.
- **Mac App Store Paid Upfront Packaging**:
  - `src-tauri/Entitlements.mas.plist` enables App Sandbox, user-selected file read/write, and printing.
  - `src-tauri/tauri.mas.conf.json` configures the Mac App Store bundle (`pnpm build:mas`), keeping all features unlocked (`edition: 'open-source'`) for upfront store buyers.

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
