#!/bin/bash
set -euo pipefail
probe_source="$(cd "$(dirname "$0")" && pwd)"
probe_repo="$(cd "$probe_source/../.." && pwd)"
probe_output="${1:-$probe_repo/release/local-panel}"
probe_app="$probe_output/License Builder Local Panel.app"
mkdir -p "$probe_app/Contents/MacOS" "$probe_app/Contents/Resources/web"
"${STF_PYTHON:-python3}" "$probe_source/fetch-sdk.py" "$probe_app/Contents/Resources/web/vendor"
cp "$probe_source"/web/* "$probe_app/Contents/Resources/web/"
cp "$probe_source/manifest.xml" "$probe_app/Contents/Resources/manifest.xml"
cp "$probe_repo/native/customUI/images/template.png" "$probe_app/Contents/Resources/web/icon.png"
probe_temp=$(mktemp -d /private/tmp/lb-panel-build.XXXXXX)
trap 'rm -rf "$probe_temp"' EXIT
for probe_arch in arm64 x86_64; do
 xcrun swiftc -target "$probe_arch-apple-macosx15.0" -module-cache-path /private/tmp/lb-panel-modules -framework AppKit -framework Network -framework Security "$probe_source/macos/main.swift" -o "$probe_temp/$probe_arch"
done
xcrun lipo -create "$probe_temp/arm64" "$probe_temp/x86_64" -output "$probe_app/Contents/MacOS/LocalPanel"
cat > "$probe_app/Contents/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd"><plist version="1.0"><dict><key>CFBundleExecutable</key><string>LocalPanel</string><key>CFBundleIdentifier</key><string>com.serebracode.licensebuilder.localprobe</string><key>CFBundleName</key><string>License Builder Local Panel</string><key>CFBundleVersion</key><string>0.1.0</string><key>CFBundlePackageType</key><string>APPL</string><key>LSMinimumSystemVersion</key><string>15.0</string><key>NSHighResolutionCapable</key><true/></dict></plist>
PLIST
codesign --force --sign - "$probe_app"
echo "Built private local-panel probe: $probe_app"
