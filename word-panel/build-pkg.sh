#!/bin/bash
# Build an installer; this script never installs the package.
set -euo pipefail
source="$(cd "$(dirname "$0")" && pwd)"
output="${1:-"$source/../release/word-panel"}"
mkdir -p "$output"
output="$(cd "$output" && pwd)"
work="$(mktemp -d /private/tmp/lb-pkg.XXXXXX)"
trap 'rm -rf "$work"' EXIT
mkdir -p "$work/payload" "$work/scripts"
"$source/build.sh" "$work/payload"
app="$work/payload/EULAa Helper.app"
version="$("$app/Contents/MacOS/LicenseBuilderHelper" --version)"
/bin/cp "$source/uninstall-eulaa.command" "$work/payload/EULAa Uninstall.command"
/bin/chmod 755 "$work/payload/EULAa Uninstall.command"
/usr/bin/install -m 755 "$source/installer/postinstall" "$work/scripts/postinstall"
/usr/bin/pkgbuild --analyze --root "$work/payload" "$work/components.plist"
/usr/libexec/PlistBuddy -c 'Set :0:BundleIsRelocatable false' "$work/components.plist"
/usr/libexec/PlistBuddy -c 'Set :0:BundleOverwriteAction upgrade' "$work/components.plist"
/usr/bin/pkgbuild --root "$work/payload" --component-plist "$work/components.plist" \
  --install-location /Applications --scripts "$work/scripts" \
  --identifier com.serebracode.licensebuilder.pkg --version "$version" \
  "$output/EULAa.pkg"
