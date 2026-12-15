#!/bin/bash
set -euo pipefail

PROJECT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
PYTHON_ENV="/opt/anaconda3/envs/video-review"
APP_NAME="视频审核助手"
APP_BUNDLE="$PROJECT_DIR/dist/$APP_NAME.app"
CONTENTS="$APP_BUNDLE/Contents"
MACOS_DIR="$CONTENTS/MacOS"
RESOURCES_DIR="$CONTENTS/Resources"

if [[ ! -x "$PYTHON_ENV/bin/python" ]]; then
    echo "Python environment not found: $PYTHON_ENV" >&2
    exit 1
fi

mkdir -p "$MACOS_DIR" "$RESOURCES_DIR/assets"
cp "$PROJECT_DIR/review_excel_gui.py" "$RESOURCES_DIR/"
cp "$PROJECT_DIR/assets/video_review_icon.png" "$RESOURCES_DIR/assets/"
cp -R "$PROJECT_DIR/assets/video_review.iconset" "$RESOURCES_DIR/assets/"
python3 "$PROJECT_DIR/macos/create_icns.py"
cp "$PROJECT_DIR/assets/VideoReviewAssistant.icns" "$RESOURCES_DIR/FilmRibbon.icns"
rm -f "$RESOURCES_DIR/VideoReviewAssistant.icns"

cat > "$CONTENTS/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleDevelopmentRegion</key><string>zh_CN</string>
    <key>CFBundleDisplayName</key><string>视频审核助手</string>
    <key>CFBundleExecutable</key><string>VideoReviewAssistant</string>
    <key>CFBundleIconFile</key><string>FilmRibbon.icns</string>
    <key>CFBundleIdentifier</key><string>com.borenpang.videoreviewassistant</string>
    <key>CFBundleInfoDictionaryVersion</key><string>6.0</string>
    <key>CFBundleName</key><string>视频审核助手</string>
    <key>CFBundlePackageType</key><string>APPL</string>
    <key>CFBundleShortVersionString</key><string>1.0.3</string>
    <key>CFBundleVersion</key><string>4</string>
    <key>LSApplicationCategoryType</key><string>public.app-category.productivity</string>
    <key>LSMinimumSystemVersion</key><string>12.0</string>
    <key>NSHighResolutionCapable</key><true/>
    <key>NSPrincipalClass</key><string>NSApplication</string>
</dict>
</plist>
PLIST

clang -fobjc-arc "$PROJECT_DIR/macos/launcher.m" \
    -o "$MACOS_DIR/VideoReviewAssistant" \
    -I"$PYTHON_ENV/include/python3.11" \
    -L"$PYTHON_ENV/lib" \
    -Wl,-rpath,"$PYTHON_ENV/lib" \
    -lpython3.11 \
    -framework AppKit

chmod +x "$MACOS_DIR/VideoReviewAssistant"
printf 'APPL????' > "$CONTENTS/PkgInfo"
/usr/bin/plutil -lint "$CONTENTS/Info.plist"
/usr/bin/codesign --force --deep --sign - --timestamp=none "$APP_BUNDLE"
echo "Built: $APP_BUNDLE"
