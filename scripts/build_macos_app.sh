#!/usr/bin/env bash
set -euo pipefail

# 在 macOS 上编译并打包原生应用：dist/Excel 拆表工具.app 与 zip 归档
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
ROOT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
APP_NAME="Excel 拆表工具"
BIN_NAME="excel-splitter"
BUNDLE_ID="local.tools.excel-splitter"
VERSION="$(sed -n 's/^version = "\([^"]*\)"/\1/p' "$ROOT_DIR/Cargo.toml" | head -n 1)"
: "${VERSION:?无法从 Cargo.toml 读取版本号}"
DIST_DIR="${EXCEL_SPLITTER_DIST_DIR:-$ROOT_DIR/dist}"
APP_DIR="$DIST_DIR/${APP_NAME}.app"
ZIP_PATH="$DIST_DIR/${BIN_NAME}-v${VERSION}-macOS-app.zip"

export PATH="$HOME/.cargo/bin:/opt/homebrew/bin:/usr/local/bin:$PATH"

if ! command -v cargo >/dev/null 2>&1; then
  echo "[错误] 未找到 cargo，请先安装 Rust 工具链：https://rustup.rs" >&2
  exit 1
fi

echo "==> 编译 Release 版本 ($BIN_NAME)..."
cd "$ROOT_DIR"
cargo build --release --locked

BIN_PATH="$ROOT_DIR/target/release/$BIN_NAME"
if [ ! -f "$BIN_PATH" ]; then
  echo "[错误] 未找到编译产物：$BIN_PATH" >&2
  exit 1
fi

echo "==> 组装 macOS 应用包：$APP_DIR"
mkdir -p "$DIST_DIR"
rm -rf "$APP_DIR"
mkdir -p "$APP_DIR/Contents/MacOS" "$APP_DIR/Contents/Resources"
cp "$BIN_PATH" "$APP_DIR/Contents/MacOS/$BIN_NAME"
chmod +x "$APP_DIR/Contents/MacOS/$BIN_NAME"

# 从 assets/AppIcon.ico 生成原生 AppIcon.icns
ICON_KEY=""
ICO_SRC="$ROOT_DIR/assets/AppIcon.ico"
if [ -f "$ICO_SRC" ] && command -v iconutil >/dev/null 2>&1; then
  TMP_ICON_DIR="$(mktemp -d)"
  ICONSET_DIR="$TMP_ICON_DIR/AppIcon.iconset"
  mkdir -p "$ICONSET_DIR"
  if python3 -c "import PIL" >/dev/null 2>&1; then
    python3 - "$ICO_SRC" "$ICONSET_DIR" <<'PY'
import sys
from pathlib import Path
from PIL import Image

src = Path(sys.argv[1])
iconset = Path(sys.argv[2])
im = Image.open(src)
# 选择 .ico 中分辨率最高的一帧作为底图
sizes = getattr(im, "info", {}).get("sizes") or [im.size]
best_size = max(sizes, key=lambda s: s[0] * s[1])
im.size = best_size
im = im.convert("RGBA")
for sz in [16, 32, 128, 256, 512]:
    im.resize((sz, sz), Image.LANCZOS).save(iconset / f"icon_{sz}x{sz}.png")
    im.resize((sz * 2, sz * 2), Image.LANCZOS).save(iconset / f"icon_{sz}x{sz}@2x.png")
PY
  elif command -v sips >/dev/null 2>&1; then
    BASE_PNG="$TMP_ICON_DIR/base.png"
    sips -s format png "$ICO_SRC" --out "$BASE_PNG" >/dev/null 2>&1 || true
    if [ -f "$BASE_PNG" ]; then
      for sz in 16 32 128 256 512; do
        sips -z "$sz" "$sz" "$BASE_PNG" --out "$ICONSET_DIR/icon_${sz}x${sz}.png" >/dev/null 2>&1 || true
        sz2=$((sz * 2))
        sips -z "$sz2" "$sz2" "$BASE_PNG" --out "$ICONSET_DIR/icon_${sz}x${sz}@2x.png" >/dev/null 2>&1 || true
      done
    fi
  fi
  if iconutil -c icns "$ICONSET_DIR" -o "$APP_DIR/Contents/Resources/AppIcon.icns" 2>/dev/null; then
    ICON_KEY="    <key>CFBundleIconFile</key>
    <string>AppIcon</string>"
  fi
  rm -rf "$TMP_ICON_DIR"
fi

cat > "$APP_DIR/Contents/Info.plist" <<PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleDevelopmentRegion</key>
    <string>zh_CN</string>
    <key>CFBundleDisplayName</key>
    <string>${APP_NAME}</string>
    <key>CFBundleExecutable</key>
    <string>${BIN_NAME}</string>
    <key>CFBundleIdentifier</key>
    <string>${BUNDLE_ID}</string>
    <key>CFBundleInfoDictionaryVersion</key>
    <string>6.0</string>
    <key>CFBundleName</key>
    <string>${APP_NAME}</string>
    <key>CFBundlePackageType</key>
    <string>APPL</string>
    <key>CFBundleShortVersionString</key>
    <string>${VERSION}</string>
    <key>CFBundleVersion</key>
    <string>${VERSION}</string>
${ICON_KEY}
    <key>NSHighResolutionCapable</key>
    <true/>
    <key>NSPrincipalClass</key>
    <string>NSApplication</string>
</dict>
</plist>
PLIST

if command -v codesign >/dev/null 2>&1; then
  echo "==> 执行本地 Ad-Hoc 签名..."
  codesign --force --deep --sign - "$APP_DIR"
fi

echo "==> 打包 zip：$ZIP_PATH"
rm -f "$ZIP_PATH"
ditto -c -k --sequesterRsrc --keepParent "$APP_DIR" "$ZIP_PATH"

echo "[完成] 应用包：$APP_DIR"
echo "[完成] 压缩包：$ZIP_PATH"
