#!/bin/bash
# Everything checked on this computer before License Builder is let out, in one run:
#
#   tests/run_all.sh            builds the helper app if it is not built, then runs every suite
#   LB_HELPER_BIN=<helper> tests/run_all.sh        tries a helper that was built elsewhere
#
# What is checked here is the pane with Word imitated and the helper without Word. Word itself
# is tried by tests/word_smoke.py, and only on a Mac where Word is installed.
set -euo pipefail

repo="$(cd "$(dirname "$0")/.." && pwd)"
logs="$repo/release/word-panel/test-logs"
mkdir -p "$logs"
python="${STF_PYTHON:-python3}"

if [ -z "${LB_HELPER_BIN:-}" ]; then
  app="$repo/release/word-panel/License Builder Helper.app"
  [ -x "$app/Contents/MacOS/LicenseBuilderHelper" ] || "$repo/word-panel/build.sh" > /dev/null
  LB_HELPER_BIN="$app/Contents/MacOS/LicenseBuilderHelper"
fi
export LB_HELPER_BIN
# The starter library is compared with the retained originals when they are on this computer.
[ -d "${LB_CONTRACT_RU:-$HOME/_STF/Contract-Ru}" ] && export LB_CONTRACT_RU="${LB_CONTRACT_RU:-$HOME/_STF/Contract-Ru}"

# The tests keep tokens in the real keychain under names of their own and delete them when they
# end. A run cut short may leave records behind; they are removed only when asked to, because it
# is the user's keychain:
#   LB_TEST_CLEAN_KEYCHAIN=1 tests/run_all.sh
if [ "${LB_TEST_CLEAN_KEYCHAIN:-0}" = 1 ] && [ -x /usr/bin/security ] && [ -f "$HOME/Library/Keychains/login.keychain-db" ]; then
  for account in $(/usr/bin/security dump-keychain -a "$HOME/Library/Keychains/login.keychain-db" 2>/dev/null | awk 'BEGIN{RS="keychain:"} /svce"<blob>="com.serebracode.licensebuilder.helper"/ { if (match($0, /"acct"<blob>="[^"]+"/)) { s=substr($0, RSTART, RLENGTH); sub(/^"acct"<blob>="/, "", s); sub(/"$/, "", s); if (s ~ /^github:(example\/(lib|panel)-|test-)/) print s } }'); do
    /usr/bin/security delete-generic-password -s com.serebracode.licensebuilder.helper -a "$account" > /dev/null 2>&1 && echo "Removed a token record left by an interrupted test: $account"
  done
fi

failed=0
run() {
  local name="$1"; shift
  local log="$logs/$name.log"
  if "$@" > "$log" 2>&1; then echo "✔ $name — $(tail -n 4 "$log" | tr '\n' ' ')"
  else echo "✖ $name"; grep -v "^#   \|^    at \|          " "$log" | head -40; failed=1; fi
}

echo "Helper: $LB_HELPER_BIN ($("$LB_HELPER_BIN" --version))"
run engine        node --test "$repo/tests/js/"*.test.js
run helper        "$python" -I "$repo/tests/test_word_panel_helper.py"
run starter       "$python" -I "$repo/tests/test_word_panel_seed.py"
run smoke-bridge  "$python" -I -B "$repo/tests/test_word_smoke_bridge.py"
run pane          node --test --test-timeout=240000 "$repo/tests/panel/"*.test.js
echo "Logs: $logs"
exit $failed
