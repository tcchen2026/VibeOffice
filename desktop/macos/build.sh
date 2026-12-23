#!/bin/sh
# The macOS release, built on a Mac (Xcode's command line tools; Rust with aarch64-apple-darwin and
# x86_64-apple-darwin): one universal binary, bundled as VibeOffice.app for one of the two editions
# (docs/desktop.md, macOS):
#   build.sh [dmg]     the direct edition (.github/workflows/release.yml), as the identities in the keychain allow:
#                      - none: the app signed ad hoc, for trying it on this Mac and the smoke run in CI;
#                      - Developer ID Application: VibeOffice-macOS.dmg, signed, notarized and stapled; its window
#                        laid out by dmgbuild (python3, 3.9 or later; macos/dmg-requirements.txt, fetched into
#                        target/dmgbuild); needs ASC_KEY_ID, ASC_ISSUER_ID and ASC_KEY_PATH, an App Store Connect
#                        API key, for notarytool
#   build.sh appstore  the Mac App Store edition (Release, appstore mode): VibeOffice-macOS-AppStore.pkg for
#                      App Store Connect, signed with Apple Distribution and Mac Installer Distribution; needs
#                      MACOS_PROVISION_PROFILE, the profile's path, and APPLE_TEAM_ID if the identity's name doesn't
#                      carry it; fails without them
# The identities are found by name; MACOS_DEVELOPER_ID, MACOS_APPSTORE_ID and MACOS_INSTALLER_ID choose others.
# Output: desktop/target/dist/ (VibeOffice.app is the direct edition: ad hoc, or Developer ID once signed)
# CI separates compilation and packaging so it can save caches before importing any keys.
set -eu
cd "$(dirname "$0")/.."
EDITION=${1:-dmg}
STAGE=${2:-}
case $STAGE in ''|--compile-only|--package-only) ;; *) echo "Unknown build stage: $STAGE" >&2; exit 2 ;; esac
case $EDITION in dmg | appstore) ;; *) echo "usage: macos/build.sh [dmg|appstore]" >&2; exit 2 ;; esac

# v2026.10.11-02d794 (tools/current-tree-version.sh) for the pages; the bundle's version is 2026.10.11, its build
# number the commit's UTC time (2026.1011.1530: numbers without leading zeros, rising with every commit)
VERSION=$(../tools/current-tree-version.sh)
SHORT=$(echo "$VERSION" | cut -c2-11 | awk -F. '{ printf "%d.%d.%d", $1, $2, $3 }')
BUILD=$(TZ=UTC git log -1 --format=%cd --date=format-local:'%Y %m%d %H%M' | awk '{ printf "%d.%d.%d", $1, $2, $3 }')
DIST=target/dist

prepare_dmgbuild() {
  python3 -m venv --clear target/dmgbuild
  target/dmgbuild/bin/python -m pip install --quiet --disable-pip-version-check --require-hashes \
    --no-deps --only-binary=:all: -r macos/dmg-requirements.txt
}

if [ "$STAGE" != --package-only ]; then
  for target in aarch64-apple-darwin x86_64-apple-darwin; do
    VO_VERSION=$VERSION TAURI_CONFIG="{\"version\":\"$SHORT\"}" cargo build --release --locked --target "$target"
  done
  lipo -create -output target/vibeoffice-universal \
    target/aarch64-apple-darwin/release/vibeoffice target/x86_64-apple-darwin/release/vibeoffice
fi
lipo target/vibeoffice-universal -verify_arch arm64 x86_64
if [ "$STAGE" = --compile-only ]; then
  if [ "$EDITION" = dmg ]; then prepare_dmgbuild; fi
  exit 0
fi
mkdir -p "$DIST"

# bundle <folder> <appstore|direct>: VibeOffice.app in it
bundle() {
  app="$1/VibeOffice.app"
  rm -rf "$app"
  mkdir -p "$app/Contents/MacOS" "$app/Contents/Resources"
  cp target/vibeoffice-universal "$app/Contents/MacOS/vibeoffice"
  cp icons/icon.icns "$app/Contents/Resources/icon.icns"
  sed -e "s/@VERSION@/$SHORT/" -e "s/@BUILD@/$BUILD/" -e "s/@DISTRIBUTION@/$2/" macos/Info.plist > "$app/Contents/Info.plist"
  plutil -lint "$app/Contents/Info.plist" > /dev/null
  printf 'APPL????' > "$app/Contents/PkgInfo"
}

# the first identity in the keychains whose name starts with one of the given prefixes
identity() {
  security find-identity -v | sed -n 's/^ *[0-9]*) [0-9A-F]* "\(.*\)"$/\1/p' | while read -r name; do
    for prefix in "$@"; do
      case $name in "$prefix"*) echo "$name"; exit 0 ;; esac
    done
  done | head -1
}
DEVELOPER_ID=${MACOS_DEVELOPER_ID:-$(identity 'Developer ID Application: ')}
APPSTORE_ID=${MACOS_APPSTORE_ID:-$(identity 'Apple Distribution: ' '3rd Party Mac Developer Application: ')}
INSTALLER_ID=${MACOS_INSTALLER_ID:-$(identity 'Mac Installer Distribution: ' '3rd Party Mac Developer Installer: ')}

if [ "$EDITION" = dmg ]; then
  # The direct edition: the DMG
  bundle "$DIST" direct
  APP="$DIST/VibeOffice.app"
  DMG="$DIST/VibeOffice-macOS.dmg"
  rm -f "$DMG"
  if [ -z "$DEVELOPER_ID" ] || [ "$DEVELOPER_ID" = - ]; then
    codesign --force --sign - --entitlements macos/direct.entitlements "$APP"
  else
    codesign --force --timestamp --options runtime --entitlements macos/direct.entitlements --sign "$DEVELOPER_ID" "$APP"
  fi
  codesign --verify --strict --verbose=2 "$APP"
  if [ -z "$DEVELOPER_ID" ]; then
    echo "No Developer ID Application identity. Created an ad hoc app without a DMG." >&2
    exit 0
  fi
  if [ "$STAGE" != --package-only ]; then prepare_dmgbuild; fi
  # dmgbuild writes the Finder window layout. hdiutil occasionally reports a busy volume.
  n=0
  until target/dmgbuild/bin/dmgbuild -s macos/dmg-settings.py -D app="$APP" VibeOffice "$DMG"; do
    n=$((n + 1))
    [ $n -lt 5 ] || exit 1
    rm -f "$DMG"
    sleep 5
  done
  # Check what users will copy from the volume before sending anything to Apple.
  (
    volume=$(mktemp -d "${TMPDIR:-/tmp}/vibeoffice-check.XXXXXXXX")
    hdiutil attach -readonly -nobrowse -noautoopen -mountpoint "$volume" "$DMG" >/dev/null
    trap 'hdiutil detach "$volume" || hdiutil detach -force "$volume"' EXIT
    test "$(readlink "$volume/Applications")" = /Applications
    if ! codesign --verify --strict --verbose=2 "$volume/VibeOffice.app"; then
      /usr/bin/xattr -r "$volume/VibeOffice.app" >&2 || true
      exit 1
    fi
    cmp "$APP/Contents/MacOS/vibeoffice" "$volume/VibeOffice.app/Contents/MacOS/vibeoffice"
  )
  if [ "$DEVELOPER_ID" != - ]; then
    codesign --force --timestamp --identifier work.vibeoffice.desktop.dmg --sign "$DEVELOPER_ID" "$DMG"
    codesign --verify --strict "$DMG"
    : "${ASC_KEY_PATH:?the App Store Connect API key (.p8) to notarize with}" "${ASC_KEY_ID:?}" "${ASC_ISSUER_ID:?}"
    result=target/notarization.json
    if ! xcrun notarytool submit "$DMG" --key "$ASC_KEY_PATH" --key-id "$ASC_KEY_ID" --issuer "$ASC_ISSUER_ID" \
      --wait --timeout 45m --output-format json > "$result" ||
      [ "$(plutil -extract status raw -o - "$result")" != Accepted ]; then
      cat "$result" >&2
      if id=$(plutil -extract id raw -o - "$result" 2>/dev/null); then
        xcrun notarytool log "$id" --key "$ASC_KEY_PATH" --key-id "$ASC_KEY_ID" --issuer "$ASC_ISSUER_ID" >&2 || true
      fi
      exit 1
    fi
    cat "$result"
    xcrun stapler staple "$DMG"
    xcrun stapler validate "$DMG"
    spctl --assess --type open --context context:primary-signature --verbose=2 "$DMG"
  fi
  hdiutil verify "$DMG"

else
  # The App Store edition: the installer package App Store Connect takes
  if [ -n "$APPSTORE_ID" ] && [ -n "$INSTALLER_ID" ] && [ -n "${MACOS_PROVISION_PROFILE:-}" ]; then
    TEAM=${APPLE_TEAM_ID:-$(echo "$APPSTORE_ID" | sed -n 's/.*(\([A-Z0-9]*\))$/\1/p')}
    [ -n "$TEAM" ] || { echo "No team ID: set APPLE_TEAM_ID" >&2; exit 1; }
    bundle "$DIST/appstore" appstore
    STORE_APP="$DIST/appstore/VibeOffice.app"
    cp "$MACOS_PROVISION_PROFILE" "$STORE_APP/Contents/embedded.provisionprofile"
    sed "s/@TEAM@/$TEAM/g" macos/appstore.entitlements > target/appstore.entitlements
    codesign --force --timestamp --entitlements target/appstore.entitlements --sign "$APPSTORE_ID" "$STORE_APP"
    codesign --verify --strict --verbose=2 "$STORE_APP"
    rm -f "$DIST/VibeOffice-macOS-AppStore.pkg"
    productbuild --component "$STORE_APP" /Applications --sign "$INSTALLER_ID" "$DIST/VibeOffice-macOS-AppStore.pkg"
    pkgutil --check-signature "$DIST/VibeOffice-macOS-AppStore.pkg"
  else
    echo "No App Store package: it needs an Apple Distribution and a Mac Installer Distribution identity and" \
      "MACOS_PROVISION_PROFILE (found: '${APPSTORE_ID}', '${INSTALLER_ID}', '${MACOS_PROVISION_PROFILE:-}')" >&2
    exit 1
  fi
fi

ls -l "$DIST"
