#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
APP_PATH="${1:-$ROOT_DIR/src-tauri/target/release/bundle/macos/OpenDocs.app}"

if [ ! -d "$APP_PATH" ]; then
  echo "App bundle not found: $APP_PATH" >&2
  exit 1
fi

SDK_PATH="$(xcrun --sdk macosx --show-sdk-path)"
PLUGIN_DIR="$APP_PATH/Contents/PlugIns/OpenDocsQuickLook.appex"
rm -rf "$PLUGIN_DIR"
mkdir -p "$PLUGIN_DIR/Contents/MacOS"

OUT_BIN="$PLUGIN_DIR/Contents/MacOS/OpenDocsQuickLook"
MAIN_BIN="$APP_PATH/Contents/MacOS/$(/usr/libexec/PlistBuddy -c 'Print :CFBundleExecutable' "$APP_PATH/Contents/Info.plist" 2>/dev/null || echo opendocs)"
APP_ARCHS="$(lipo -archs "$MAIN_BIN" 2>/dev/null || uname -m)"

build_ql_slice() {
  local arch="$1"
  local out_slice="$2"
  xcrun --sdk macosx swiftc \
    -module-name OpenDocsQuickLook \
    -parse-as-library \
    -O \
    -target "${arch}-apple-macos12.0" \
    -sdk "$SDK_PATH" \
    -application-extension \
    -Xlinker -e -Xlinker _NSExtensionMain \
    -framework Foundation \
    -framework Quartz \
    -framework UniformTypeIdentifiers \
    -lcompression \
    "$ROOT_DIR/src-tauri/macos-quicklook/PreviewProvider.swift" \
    -o "$out_slice"
}

if [[ "$APP_ARCHS" == *arm64* && "$APP_ARCHS" == *x86_64* ]]; then
  TMP_DIR="$(mktemp -d)"
  trap 'rm -rf "$TMP_DIR"' EXIT
  build_ql_slice arm64 "$TMP_DIR/OpenDocsQuickLook-arm64"
  build_ql_slice x86_64 "$TMP_DIR/OpenDocsQuickLook-x86_64"
  lipo -create "$TMP_DIR/OpenDocsQuickLook-arm64" "$TMP_DIR/OpenDocsQuickLook-x86_64" -output "$OUT_BIN"
else
  ARCH="$(uname -m)"
  build_ql_slice "$ARCH" "$OUT_BIN"
fi

cp "$ROOT_DIR/src-tauri/macos-quicklook/Info.plist" "$PLUGIN_DIR/Contents/Info.plist"
chmod -R a+rX "$PLUGIN_DIR"

SIGN_ID="${2:-${APPLE_SIGNING_IDENTITY:-}}"
if [ -z "$SIGN_ID" ]; then
  SIGN_ID="$(codesign -dvv "$APP_PATH" 2>&1 | sed -n 's/^Authority=//p' | head -n 1 || true)"
fi
if [ -z "$SIGN_ID" ]; then
  SIGN_ID="-"
fi

IS_DEV_ID=0
if [[ "$SIGN_ID" == Developer\ ID\ Application:* ]]; then
  IS_DEV_ID=1
elif [[ "$SIGN_ID" =~ ^[0-9A-Fa-f]{40}$ ]] && security find-identity -v -p codesigning 2>/dev/null | grep -iF "$SIGN_ID" | grep -q 'Developer ID Application:'; then
  IS_DEV_ID=1
fi

SIGN_OPTS=()
if [ "$IS_DEV_ID" = "1" ]; then
  SIGN_OPTS=(--options runtime --timestamp)
fi

codesign --force "${SIGN_OPTS[@]}" \
  --entitlements "$ROOT_DIR/src-tauri/macos-quicklook/OpenDocsQuickLook.entitlements" \
  --sign "$SIGN_ID" \
  "$PLUGIN_DIR"

codesign --force "${SIGN_OPTS[@]}" \
  --entitlements "$ROOT_DIR/src-tauri/Entitlements.desktop.plist" \
  --sign "$SIGN_ID" \
  "$APP_PATH"

codesign --verify --deep --strict "$APP_PATH"
echo "Embedded and signed OpenDocsQuickLook.appex into $APP_PATH (identity: $SIGN_ID, archs: $(lipo -archs "$OUT_BIN"))"
