#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "$0")/../.." && pwd)"
MAC_DIR="$ROOT_DIR/desktop/macos"
DIST_DIR="$ROOT_DIR/dist"
APP_BUNDLE="$DIST_DIR/Excel 3D.app"
BUILD_TMP="$DIST_DIR/.build-tmp"

rm -rf "$APP_BUNDLE" "$BUILD_TMP"
mkdir -p "$APP_BUNDLE/Contents/MacOS" "$APP_BUNDLE/Contents/Resources/web" "$BUILD_TMP/AppIcon.iconset"

echo "1/4 Generating native macOS app icon..."
swift "$MAC_DIR/generate_icon.swift" "$BUILD_TMP/icon_1024.png"

for sz in 16 32 128 256 512; do
  sips -z "$sz" "$sz" "$BUILD_TMP/icon_1024.png" --out "$BUILD_TMP/AppIcon.iconset/icon_${sz}x${sz}.png" >/dev/null
  sz2=$((sz * 2))
  sips -z "$sz2" "$sz2" "$BUILD_TMP/icon_1024.png" --out "$BUILD_TMP/AppIcon.iconset/icon_${sz}x${sz}@2x.png" >/dev/null
done
iconutil -c icns "$BUILD_TMP/AppIcon.iconset" -o "$APP_BUNDLE/Contents/Resources/AppIcon.icns"

echo "2/4 Compiling native Swift macOS app..."
swiftc -O \
  -framework Cocoa \
  -framework WebKit \
  -framework UniformTypeIdentifiers \
  "$MAC_DIR/Excel3DApp.swift" \
  -o "$APP_BUNDLE/Contents/MacOS/Excel3D"

echo "3/4 Bundling Excel 3D offline resources..."
cp "$MAC_DIR/Info.plist" "$APP_BUNDLE/Contents/Info.plist"
for f in index.html styles.css formulaEngine.js presets.js renderer3d.js app.js; do
  cp "$ROOT_DIR/$f" "$APP_BUNDLE/Contents/Resources/web/$f"
done

echo "4/4 Ad-hoc codesigning bundle..."
codesign --force --deep --sign - "$APP_BUNDLE" >/dev/null 2>&1 || true

rm -rf "$BUILD_TMP"
echo "Built native macOS app: $APP_BUNDLE"
du -sh "$APP_BUNDLE"
