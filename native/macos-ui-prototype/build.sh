#!/bin/bash
set -euo pipefail
stf_source="$(cd "$(dirname "$0")" && pwd)"
stf_output="${1:-/private/tmp/License-Builder-Native-Prototype.app}"
mkdir -p "$stf_output/Contents/MacOS"
xcrun swiftc -module-cache-path /private/tmp/stf-native-module-cache -framework AppKit "$stf_source/main.swift" -o "$stf_output/Contents/MacOS/LicenseBuilderNative"
cat > "$stf_output/Contents/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd"><plist version="1.0"><dict><key>CFBundleExecutable</key><string>LicenseBuilderNative</string><key>CFBundleIdentifier</key><string>com.serebracode.licensebuilder.native-prototype</string><key>CFBundleName</key><string>License Builder Native Prototype</string><key>CFBundlePackageType</key><string>APPL</string><key>LSUIElement</key><true/><key>NSHighResolutionCapable</key><true/></dict></plist>
PLIST
codesign --force --sign - "$stf_output"
