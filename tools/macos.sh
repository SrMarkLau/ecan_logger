#!/bin/bash
set -euo pipefail
app="package/ECAN Logger.app"
bin="$app/Contents/MacOS/ecan_logger"
mkdir -p "$app/Contents/MacOS" "$app/Contents/Resources"
cp assets/ecan-logger.icns "$app/Contents/Resources/ecan.icns"
version=$(awk -F'"' '/^version = / {print $2; exit}' Cargo.toml)
lipo -create target/{aarch64,x86_64}-apple-darwin/release/ecan_logger -output "$bin"
chmod +x "$bin"
lipo "$bin" -verify_arch arm64 x86_64
cat > "$app/Contents/Info.plist" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<plist version="1.0"><dict>
<key>CFBundleName</key><string>ECAN Logger</string>
<key>CFBundleExecutable</key><string>ecan_logger</string>
<key>CFBundleIdentifier</key><string>com.github.srmarklau.ecan-logger</string>
<key>CFBundleIconFile</key><string>ecan.icns</string>
<key>CFBundlePackageType</key><string>APPL</string>
<key>CFBundleShortVersionString</key><string>$version</string>
<key>CFBundleVersion</key><string>$version</string>
<key>NSHighResolutionCapable</key><true/>
</dict></plist>
EOF
plutil -lint "$app/Contents/Info.plist"
codesign --force --sign - "$app"
codesign --verify --strict "$app"
