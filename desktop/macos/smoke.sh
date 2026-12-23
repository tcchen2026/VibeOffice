#!/bin/bash
# Optional Release checks on the Mac runner. Capture the DMG and the windows opened through Finder.
set -euo pipefail
cd "$(dirname "$0")/../.."
app="$PWD/desktop/target/dist/VibeOffice.app"
test -n "$(/usr/libexec/PlistBuddy -c 'Print :NSLocalNetworkUsageDescription' "$app/Contents/Info.plist")"
entitlements="$RUNNER_TEMP/cast-entitlements.plist"
codesign --display --entitlements - --xml "$app" > "$entitlements"
for access in client server; do
  test "$(/usr/libexec/PlistBuddy -c "Print :com.apple.security.network.$access" "$entitlements")" = true
done
frame="$RUNNER_TEMP/cast-keyframe.h264"
xcrun swift -swift-version 5 tests/desktop/macos-cast.swift "$frame"
DLNANYTHING_TEST_KEYFRAME="$frame" cargo test --locked --manifest-path DLNAnything/Cargo.toml

out="$RUNNER_TEMP/smoke"
mkdir -p "$out/files"
cp tests/quire/lines/linecases.docx "$out/files/"
printf 'Item,Cost\nRent,900\nFood,250\n' > "$out/files/Budget.csv"
printf '# Notes\n\nHello from the smoke run.\n' > "$out/files/Notes.md"
dmg=desktop/target/dist/VibeOffice-macOS.dmg
vol=$(mktemp -d "$RUNNER_TEMP/vibeoffice-volume.XXXXXXXX")
hdiutil attach -readonly -nobrowse -noautoopen -mountpoint "$vol" "$dmg" >/dev/null
detach() {
  hdiutil detach "$vol" || hdiutil detach -force "$vol"
}
trap detach EXIT
open "$vol"
sleep 8
screencapture -x "$out/0-dmg.png"
detach
trap - EXIT

# VO_NET_PROBE: before the Start Center, its window tries other sites and prints what it reached (net.rs)
open --env VO_NET_PROBE=1 --stderr "$out/stderr.log" -a "$app"
sleep 20
screencapture -x "$out/1-start-center.png"
n=2
for f in linecases.docx Budget.csv Notes.md; do
  open -a "$app" "$out/files/$f"
  sleep 12
  screencapture -x "$out/$n-$f.png"
  n=$((n + 1))
done
osascript -e 'quit app "VibeOffice"' || pkill -x vibeoffice || true
log show --last 5m --predicate 'process == "vibeoffice"' --style compact > "$out/app.log" 2>&1 || true
cat "$out/stderr.log"
grep -q '^network probe: blocked$' "$out/stderr.log" || { echo "::error::the network rules did not block the probe (stderr.log)"; exit 1; }
