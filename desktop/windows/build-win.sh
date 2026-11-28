#!/usr/bin/env bash
set -euo pipefail

export PATH="/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:$PATH"

ROOT_DIR="$(cd "$(dirname "$0")/../.." && pwd)"
WIN_DIR="$ROOT_DIR/desktop/windows"
MAC_DIR="$ROOT_DIR/desktop/macos"
DIST_DIR="$ROOT_DIR/dist"
WIN_OUT="$DIST_DIR/windows"
APP_DIR="$WIN_OUT/Excel 3D-win32-x64"
ZIP_OUT="$DIST_DIR/Excel-3D-Windows-x64.zip"
ELECTRON_VER="33.2.0"
CACHE_ZIP="$(find "$HOME/Library/Caches/electron" -name "electron-v${ELECTRON_VER}-win32-x64.zip" 2>/dev/null | head -n 1 || true)"

mkdir -p "$WIN_DIR/web" "$WIN_OUT"

echo "1/4 Syncing Excel 3D app files & icon..."
for f in index.html styles.css formulaEngine.js presets.js renderer3d.js app.js; do
  cp "$ROOT_DIR/$f" "$WIN_DIR/web/$f"
done

swift "$MAC_DIR/generate_icon.swift" "$WIN_DIR/icon_1024.png"
sips -z 256 256 "$WIN_DIR/icon_1024.png" --out "$WIN_DIR/icon.png" >/dev/null
rm -f "$WIN_DIR/icon_1024.png"

echo "2/4 Assembling standalone Windows x64 desktop app (Excel 3D.exe)..."
if [ -z "$CACHE_ZIP" ] || [ ! -f "$CACHE_ZIP" ]; then
  mkdir -p "$HOME/Library/Caches/electron"
  CACHE_ZIP="$HOME/Library/Caches/electron/electron-v${ELECTRON_VER}-win32-x64.zip"
  curl -fSL "https://github.com/electron/electron/releases/download/v${ELECTRON_VER}/electron-v${ELECTRON_VER}-win32-x64.zip" -o "$CACHE_ZIP"
fi

rm -rf "$APP_DIR"
mkdir -p "$APP_DIR"
unzip -q "$CACHE_ZIP" -d "$APP_DIR"

mv "$APP_DIR/electron.exe" "$APP_DIR/Excel 3D.exe"
rm -f "$APP_DIR/resources/default_app.asar"
mkdir -p "$APP_DIR/resources/app/web"
cp "$WIN_DIR/package.json" "$WIN_DIR/main.js" "$WIN_DIR/preload.js" "$WIN_DIR/icon.png" "$APP_DIR/resources/app/"
cp "$WIN_DIR/web/"* "$APP_DIR/resources/app/web/"

echo "3/4 Creating portable Windows ZIP archive..."
rm -f "$ZIP_OUT"
(cd "$WIN_OUT" && zip -rq "$ZIP_OUT" "Excel 3D-win32-x64")

echo "4/4 Done!"
ls -lh "$APP_DIR/Excel 3D.exe" "$ZIP_OUT"
