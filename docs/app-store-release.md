# App Store Release Guide (iOS & Mac App Store)

## 1. App Store Connect Prerequisites (One-Time Portal Setup)
1. **Bundle ID**: `app.opendocs.editor` (Team ID `74Q37UBA68`)
   - Enable **In-App Purchase** capability on `app.opendocs.editor` in Apple Developer Portal.
2. **In-App Purchase (iOS)**:
   - Type: **Non-Consumable**
   - Product ID: `app.opendocs.editor.pro.lifetime`
   - Local testing file: `src-tauri/apple/OpenDocs.storekit`
3. **App Privacy & Compliance**:
   - Privacy Policy URL: `https://github.com/mindsurf0176/opendocs/blob/main/PRIVACY.md`
   - App Privacy Nutrition Label: **Data Not Collected**
   - Export Compliance: `ITSAppUsesNonExemptEncryption = false` (already set in `src-tauri/Info.plist` and `opendocs_iOS/Info.plist`)

---

## 2. iOS App Store Build & `.ipa` Export
```bash
export DEVELOPER_DIR='/Volumes/ProjectsSSD/SDKs/Shotmate-Xcode-27.2/Expanded/Xcode.pkg/Payload/Applications/Xcode.app/Contents/Developer'
export RUSTUP_HOME='/Volumes/ProjectsSSD/DevelopmentCaches/rustup'
export CARGO_HOME='/Volumes/ProjectsSSD/DevelopmentCaches/cargo'
export CARGO_TARGET_DIR='/Volumes/ProjectsSSD/Work/opendocs/tauri-target'
export PATH="$CARGO_HOME/bin:$PATH"

# 1) Build mobile-store frontend (enables StoreKit 2 Pro gate)
pnpm build:mobile-store

# 2) Archive iOS arm64 Release
pnpm tauri ios build --target aarch64 --archive-only --ci

# 3) Export App Store Connect .ipa (requires Xcode logged in to Team 74Q37UBA68)
xcodebuild -exportArchive \
  -archivePath /path/to/OpenDocs.xcarchive \
  -exportPath /Volumes/ProjectsSSD/Work/opendocs/appstore-ios \
  -exportOptionsPlist src-tauri/apple/ExportOptions.appstore.plist \
  -allowProvisioningUpdates
```

Upload the resulting `.ipa` using **Transporter** or `xcrun altool --upload-app`.

---

## 3. Mac App Store Build & `.pkg` Packaging
```bash
export CARGO_TARGET_DIR='/Volumes/ProjectsSSD/Work/opendocs/tauri-target'

# 1) Build sandboxed Mac App Store .app (paid upfront: all features unlocked)
pnpm build:mas

# 2) Sign & package for Mac App Store (requires "3rd Party Mac Developer Application" & "3rd Party Mac Developer Installer" certs)
productbuild \
  --component "$CARGO_TARGET_DIR/release/bundle/macos/OpenDocs.app" /Applications \
  --sign "3rd Party Mac Developer Installer: MINSEO LEE (74Q37UBA68)" \
  /Volumes/ProjectsSSD/Work/opendocs/OpenDocs-MAS.pkg
```

---

## 4. App Review Notes Template
> OpenDocs is a 100% offline-first document reader and editor supporting DOCX, HWPX, HWP, XLSX, ODS, PPTX, PDF, Markdown, and source code.
> - **No account or login required**: All features work immediately offline.
> - **Local file access**: Uses the native system file picker (`UIDocumentPickerViewController` / `NSOpenPanel`) only for files selected by the user.
> - **In-App Purchase (iOS)**: Optional one-time Non-Consumable upgrade (`app.opendocs.editor.pro.lifetime`) unlocks cross-format conversion, PDF signature/page extraction, and batch tools.


---

## 5. Windows Microsoft Store (`OpenDocs Desktop`, `$5.99`)
- **CI Packaging**: Run **GitHub Actions → `Store Builds (Windows MSIX & Android AAB)`** (`workflow_dispatch`) with your Partner Center `Identity Name`, `Publisher` (`CN=...`), and 4-part `version` (`0.1.0.0`).
- **Output**: Downloads `OpenDocs-Desktop.msix` packaged from `src-tauri/msix/AppxManifest.xml` via `MakeAppx.exe` (no local Windows machine or separate EV/OV code-signing certificate needed for Store submission; Microsoft signs on ingestion).
- **Partner Center**: Create app `OpenDocs Desktop`, price `$5.99`, upload `OpenDocs-Desktop.msix`, link `PRIVACY.md`, and submit.

---

## 6. Android Google Play (`OpenDocs`, Free + `$5.99` Pro)
- **Native Billing Bridge**: `src-tauri/gen/android/app/src/main/java/app/opendocs/editor/PlayBillingBridge.kt` (`billing-ktx:7.1.1`) connects `window.OpenDocsAndroidBilling` to `src/platform/mobileBillingBridge.ts`.
- **In-App Product ID**: Create one-time Managed / In-App Product `app.opendocs.editor.pro.lifetime` (`$5.99`) in Google Play Console.
- **Build `.aab`**:
  ```bash
  VITE_OPENDOCS_EDITION=mobile-store pnpm tauri android build --aab
  ```
  (Also available via **GitHub Actions → `Store Builds (Windows MSIX & Android AAB)`**.)
