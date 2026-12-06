#!/bin/bash
set -euo pipefail
stf_source="$(cd "$(dirname "$0")" && pwd)"
stf_output="${1:?Pass output app path}"
mkdir -p "$stf_output/Contents/MacOS"
stf_temp=$(mktemp -d /private/tmp/licensebuilder-swift.XXXXXX)
trap 'rm -rf "$stf_temp"' EXIT
for stf_arch in arm64 x86_64; do
  xcrun swiftc -target "$stf_arch-apple-macosx13.0" -module-cache-path /private/tmp/stf-native-module-cache -framework AppKit "$stf_source/TagManager.swift" "$stf_source/Protocol.swift" "$stf_source/main.swift" -o "$stf_temp/$stf_arch"
done
xcrun lipo -create "$stf_temp/arm64" "$stf_temp/x86_64" -output "$stf_output/Contents/MacOS/LicenseBuilderUI"
cat > "$stf_output/Contents/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd"><plist version="1.0"><dict><key>CFBundleExecutable</key><string>LicenseBuilderUI</string><key>CFBundleIdentifier</key><string>com.serebracode.licensebuilder.nativeui</string><key>CFBundleName</key><string>License Builder</string><key>CFBundleVersion</key><string>2.7.0</string><key>CFBundleShortVersionString</key><string>2.7.0</string><key>NSAppleEventsUsageDescription</key><string>License Builder обращается к Word для назначения меток выбранному вами тексту.</string><key>CFBundlePackageType</key><string>APPL</string><key>LSMinimumSystemVersion</key><string>13.0</string><key>LSUIElement</key><true/><key>NSHighResolutionCapable</key><true/></dict></plist>
PLIST
codesign --force --sign - "$stf_output"
