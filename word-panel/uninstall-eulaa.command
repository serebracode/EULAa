#!/bin/bash
# EULAa cleanup for macOS. This removes the add-in installation only.
# It deliberately keeps the local library, generated DOCX files and Keychain tokens.
set -u

if [[ "${1:-}" != "--yes" ]]; then
  echo "EULAa: удаление установочных файлов Word"
  echo "Будут удалены приложение, фоновый агент, манифест Word и локальный сертификат."
  echo "Библиотека документов и токены GitHub останутся."
  read -r -p "Продолжить? [y/N] " answer
  [[ "$answer" == "y" || "$answer" == "Y" ]] || { echo "Отменено."; exit 0; }
fi

uid="$(/usr/bin/id -u)"
home="${HOME}"

# Stop both the current agent and the name used by older builds. Failure is harmless
# when the agent was never registered or is already stopped.
/bin/launchctl bootout "gui/$uid/com.serebracode.eulaa.agent" 2>/dev/null || true
/bin/launchctl bootout "gui/$uid/com.serebracode.licensebuilder.background" 2>/dev/null || true

# Remove only exact EULAa bundles and the old helper bundle name.
/bin/rm -rf \
  "/Applications/EULAa Helper.app" \
  "/Applications/License Builder Helper.app"

# Remove the manifests written by EULAa's current and legacy local probes.
/bin/rm -f \
  "$home/Library/Containers/com.microsoft.Word/Data/Documents/wef/LicenseBuilderLocalProbe.xml" \
  "$home/Library/Containers/com.microsoft.Word/Data/Documents/wef/LicenseBuilder.xml"

# Remove only EULAa's local HTTPS identity and the earlier probe identity.
/bin/rm -rf \
  "$home/Library/Application Support/LicenseBuilderHelper" \
  "$home/Library/Application Support/LicenseBuilderPanelProbe"

# Remove only the localhost certificates created by EULAa and its earlier probe.
# GitHub tokens and every unrelated Keychain item are left untouched.
keychain="$home/Library/Keychains/login.keychain-db"
for certificate_name in "EULAa Local" "License Builder Local" "License Builder Local Panel Probe"; do
  /usr/bin/security find-certificate -a -c "$certificate_name" -Z "$keychain" 2>/dev/null \
    | /usr/bin/awk '/SHA-1 hash:/{print $3}' \
    | while read -r hash; do
        [ -n "$hash" ] && /usr/bin/security delete-certificate -Z "$hash" "$keychain" >/dev/null 2>&1 || true
      done
done

# Remove the helper's preference domain, never the document library.
/usr/bin/defaults delete com.serebracode.licensebuilder.helper >/dev/null 2>&1 || true

echo "EULAa удалён. Перезапустите Word перед новой установкой."
echo "Библиотека и токены сохранены."
