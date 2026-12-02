#!/bin/bash
set -euo pipefail
stf_repo="$(cd "$(dirname "$0")/.." && pwd)"
stf_dotnet="${STF_DOTNET:-dotnet}"
stf_python="${STF_PYTHON:-python3}"
stf_output="${STF_OUTPUT:-$stf_repo/release/native}"
mkdir -p "$stf_output"
"$stf_dotnet" build "$stf_repo/native/compiler/vbamc/vbamc.csproj" -c Release -o "$stf_output/compiler"
stf_modules=()
for stf_file in "$stf_repo"/native/vba/*.bas; do stf_modules+=(-m "$stf_file"); done
(cd "$stf_repo/native" && "$stf_dotnet" "$stf_output/compiler/vbamc.dll" "${stf_modules[@]}" -d "$stf_repo/native/vba/ThisDocument.cls" -c "$stf_repo/native/vba/CSTFEvents.cls" -n STFLicenseBuilder --company SerebroCode -f STFLicenseBuilder.docm -o "$stf_output")
"$stf_python" "$stf_repo/scripts/package-native.py" "$stf_output/STFLicenseBuilder.docm" "$stf_output/STFLicenseBuilder.dotm"
osacompile -o "$stf_output/STFSync.scpt" "$stf_repo/native/macos/STFSync.applescript"
osacompile -o "$stf_output/Удалить STF.app" "$stf_repo/native/macos/Uninstall.applescript"
stf_stage="$stf_output/pkg-root"
stf_installer="$stf_output/pkg-scripts"
# pkg-root contains generated staging only; never retain files removed from the product.
"$stf_python" - "$stf_stage" <<'PY_STAGE'
from pathlib import Path
import shutil,sys
stage=Path(sys.argv[1])
if stage.exists():shutil.rmtree(stage)
PY_STAGE
mkdir -p "$stf_stage/Original legal documents" "$stf_installer"
cp "$stf_output/STFLicenseBuilder.dotm" "$stf_output/STFSync.scpt" "$stf_stage/"
cp "$stf_repo"/docs/STF*.docx "$stf_stage/Original legal documents/"
mkdir -p "$stf_stage/Working BYN"
cp "$stf_repo"/docs/working-byn/*.docx "$stf_stage/Working BYN/"
cp "$stf_repo/docs/working-byn/README.txt" "$stf_stage/Working BYN/README.txt"
cp "$stf_repo/native/macos/postinstall" "$stf_installer/postinstall"
chmod +x "$stf_installer/postinstall"
pkgbuild --root "$stf_stage" --scripts "$stf_installer" --identifier com.serebracode.stflicensebuilder.word --version 2.2.0 --install-location '/Library/Application Support/STFLicenseBuilder' "$stf_output/STF-License-Builder-Word.pkg"
echo "Built native Word template and macOS installer in $stf_output"
