#!/bin/bash
# Builds License Builder Helper: the app that serves the pane of License Builder inside Word
# from this computer. Everything is built here; nothing is published anywhere.
#
#   word-panel/build.sh [folder for the app]        → <folder>/License Builder Helper.app
#
# Needs Xcode's command line tools and Python 3. The Office library the page loads is the
# original Microsoft one, pinned by SHA-256 in sdk-lock.json: it is downloaded once and after
# that taken from the local cache. LB_SDK_OFFLINE=1 forbids any download.
set -euo pipefail

source="$(cd "$(dirname "$0")" && pwd)"
output="${1:-"$(cd "$source/.." && pwd)/release/word-panel"}"
app="$output/License Builder Helper.app"
identifier="com.serebracode.licensebuilder.helper"
executable="LicenseBuilderHelper"
minimum="15.0"

version="$(sed -n 's/^let helperVersion = "\(.*\)"$/\1/p' "$source/macos/Support.swift")"
[ -n "$version" ] || { echo "helperVersion is not found in macos/Support.swift" >&2; exit 1; }

# A build begins with nothing of the one before.
rm -rf "$app"
mkdir -p "$app/Contents/MacOS" "$app/Contents/Resources/web" "$app/Contents/Resources/seed"
work="$(mktemp -d /private/tmp/lb-helper-build.XXXXXX)"
trap 'rm -rf "$work"' EXIT

# ---- what the app carries: the pane, the Office library, the starter library, the manifest ----
python="${STF_PYTHON:-python3}"
offline=()
[ "${LB_SDK_OFFLINE:-0}" = 1 ] && offline=(--offline)
"$python" "$source/fetch-sdk.py" "$app/Contents/Resources/web/vendor" "${offline[@]}"
cp -R "$source/web/." "$app/Contents/Resources/web/"
cp -R "$source/seed/." "$app/Contents/Resources/seed/"
cp "$source/manifest.xml" "$app/Contents/Resources/manifest.xml"
mkdir -p "$app/Contents/Library/LaunchAgents"
cp "$source/installer/com.serebracode.licensebuilder.background.plist" "$app/Contents/Library/LaunchAgents/"
find "$app" -name .DS_Store -delete

# ---- the icon of the app, from the icons the pane and the manifest use ----
iconset="$work/icon.iconset"
mkdir "$iconset"
for pair in 16:icon_16x16 32:icon_16x16@2x 32:icon_32x32 64:icon_32x32@2x 128:icon_128x128; do
  cp "$app/Contents/Resources/web/icons/icon-${pair%%:*}.png" "$iconset/${pair#*:}.png"
done
iconutil -c icns "$iconset" -o "$app/Contents/Resources/icon.icns"

cat > "$app/Contents/Info.plist" <<PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict>
  <key>CFBundleDevelopmentRegion</key><string>ru</string>
  <key>CFBundleExecutable</key><string>$executable</string>
  <key>CFBundleIconFile</key><string>icon</string>
  <key>CFBundleIdentifier</key><string>$identifier</string>
  <key>CFBundleInfoDictionaryVersion</key><string>6.0</string>
  <key>CFBundleName</key><string>License Builder Helper</string>
  <key>CFBundleDisplayName</key><string>License Builder Helper</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleShortVersionString</key><string>$version</string>
  <key>CFBundleVersion</key><string>$version</string>
  <key>LSApplicationCategoryType</key><string>public.app-category.productivity</string>
  <key>NSHumanReadableCopyright</key><string>© 2026 Denis Serebryakov · SerebroCode · serebryakov.com</string>
  <key>LSMinimumSystemVersion</key><string>$minimum</string>
  <key>LSUIElement</key><true/>
  <key>NSHighResolutionCapable</key><true/>
</dict></plist>
PLIST
printf APPL > "$app/Contents/PkgInfo"

# ---- the helper itself, for Apple silicon and for Intel ----
for arch in arm64 x86_64; do
  xcrun swiftc -O -target "$arch-apple-macosx$minimum" -module-cache-path "$work/modules-$arch" \
    -framework AppKit -framework Network -framework Security -framework ServiceManagement \
    "$source"/macos/*.swift -o "$work/helper-$arch"
done
xcrun lipo -create "$work/helper-arm64" "$work/helper-x86_64" -output "$app/Contents/MacOS/$executable"

# ---- signed on this computer ----
# Signed with its own name as the requirement it answers to, so that the token it keeps in the
# keychain stays its own after the next build.
codesign --force --sign - --identifier "$identifier" --requirements "=designated => identifier \"$identifier\"" "$app"
codesign --verify --deep --strict "$app"

built="$("$app/Contents/MacOS/$executable" --version)"
[ "$built" = "$version" ] || { echo "The built helper says it is $built; the sources say $version." >&2; exit 1; }
echo "Built License Builder Helper $version: $app"
echo "  $(xcrun lipo -archs "$app/Contents/MacOS/$executable") · $(codesign -d -r- "$app" 2>&1 | sed -n 's/^designated => //p')"
echo "To install: copy the app to «Программы», open it, press «Подключить Word»."
