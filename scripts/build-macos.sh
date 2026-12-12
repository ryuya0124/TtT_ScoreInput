#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")/.."
contents=dist/TtT_ScoreInput.app/Contents
version=${1:-0.0.0}
[[ $version =~ ^[0-9]+(\.[0-9]+){1,2}$ ]] || { echo "Invalid version: $version" >&2; exit 1; }
mkdir -p "$contents/MacOS"
go build -trimpath -ldflags="-s -w" -o "$contents/MacOS/TtT_ScoreInput" .
cat > "$contents/Info.plist" <<PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleIdentifier</key><string>net.ryuya-dev.TtT-ScoreInput</string>
    <key>CFBundleExecutable</key><string>TtT_ScoreInput</string>
    <key>CFBundleName</key><string>TtT_ScoreInput</string>
    <key>CFBundlePackageType</key><string>APPL</string>
    <key>CFBundleShortVersionString</key><string>$version</string>
    <key>CFBundleVersion</key><string>$version</string>
    <key>NSHighResolutionCapable</key><true/>
</dict>
</plist>
PLIST
plutil -lint "$contents/Info.plist"
codesign --force --sign - dist/TtT_ScoreInput.app
codesign --verify --deep --strict dist/TtT_ScoreInput.app
